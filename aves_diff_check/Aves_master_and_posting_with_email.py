#!/usr/bin/env python3
import os
import requests
import pandas as pd
from datetime import datetime, timedelta
import urllib3
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email.utils import formatdate
from email import encoders

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# =========================
# DATE
# =========================
yesterday = datetime.now() - timedelta(days=1)
yesterday_display = yesterday.strftime("%d-%b-%Y")
yesterday_local = yesterday.strftime("%Y-%m-%d")

# =========================
# AVES SALES API
# =========================
SALES_URL = "https://quickcheck.nandagroup.in:8086/middlewarepms/middleware/rest/billingLine/getSalesRegisterReport/"
SALES_PARAMS = {
    "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,614,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,1232,1233,1192,0",
    "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
    "reportType": "SalesRegisterReport",
    "startDate": yesterday_display,
    "endDate": yesterday_display,
}

# =========================
# LOCAL / D365 API
# =========================
LOCAL_SALES_API_URL = "http://localhost:8087/sales/data"

# =========================
# MASTER FILE
# =========================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MASTER_FILE = os.path.join(SCRIPT_DIR, "Aves_item_master.xlsx")

# =========================
# EMAIL CONFIG
# =========================
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587
SMTP_USER = "prithvi@nandus.com"
SMTP_PASSWORD = "fheZnX0UQ"   # 🔐 App password
EMAIL_FROM = SMTP_USER
EMAIL_TO = ["prithvi@nandus.com","itops@nandus.com"]
EMAIL_SUBJECT = f"Aves vs D365 Sales Report – {yesterday_display}"

# =========================
# EMAIL STYLE
# =========================
STYLE_BLOCK = """
<style>
table {
  border-collapse: collapse;
  font-family: Arial, sans-serif;
  font-size: 12px;
}
th, td {
  border: 1px solid #999;
  padding: 6px;
  text-align: center;
}
th {
  background-color: #fedfca;
  font-weight: bold;
}
.total {
  font-weight: bold;
}
</style>
"""

# =========================
# HELPERS
# =========================
def json_to_df(data):
    if isinstance(data, dict) and "response" in data:
        return pd.json_normalize(data["response"])
    if isinstance(data, list):
        return pd.json_normalize(data)
    return pd.DataFrame()

# =========================
# EMAIL HTML
# =========================
def build_email_html(df, report_date):
    rows = ""
    for _, r in df.iterrows():
        cls = "total" if str(r["D365 Warehouse Name"]).lower() == "grand total" else ""
        rows += f"""
        <tr class="{cls}">
        <td><b>{r['D365 Warehouse Name']}</b></td>
        <td>{r['Aves_Sales_NetBillAmt']:,.2f}</td>
        <td>{r['D365_LineAmount']:,.2f}</td>
        <td><b>{r['Diff_woTax_vs_LineAmount']:,.2f}</b></td>
        <td>{r['Aves_Sales_Quantity']:,.2f}</td>
        <td>{r['D365_Quantity']:,.2f}</td>
        <td><b>{r['Diff_Quantity']:,.2f}</b></td>
        </tr>

        """

    return f"""
    <html>
    <head>{STYLE_BLOCK}</head>
    <body>
      <p>Dear Team,</p>
      <p>
        Please find below the item-wise sales net amount without(tax) vs D365 line amount variance </b>
        along with the item-wise quantity vs D365 quantity report for warehouse-level comparison for <b>{report_date}</b>.
      </p>

      <table>
        <tr>
          <th>D365 Warehouse Name</th>
          <th>Aves NetBill (Wo Tax)</th>
          <th>D365 LineAmount</th>
          <th>Difference</th>
          <th>Aves Qty</th>
          <th>D365 Qty</th>
          <th>Qty Diff</th>
        </tr>
        {rows}
      </table>

      <p><i>Detailed data is available in the attached Excel file.</i></p>
      <p>Regards,<br>Prithiviraj S</p>
    </body>
    </html>
    """

# =========================
# MAIN
# =========================
def main():

    # ---- AVES SALES ----
    sales_json = requests.get(SALES_URL, params=SALES_PARAMS, verify=False, timeout=120).json()
    df_sales = json_to_df(sales_json)
    if df_sales.empty:
        raise SystemExit("Sales API returned no data")

    df_sales["quantity"] = pd.to_numeric(df_sales["quantity"], errors="coerce")
    df_sales["totalBillAmt"] = pd.to_numeric(df_sales["totalBillAmt"], errors="coerce")
    df_sales["totalDiscountAmt"] = pd.to_numeric(df_sales["totalDiscountAmt"], errors="coerce")

    df_sales["netBillAmt_without_tax"] = df_sales["totalBillAmt"] - df_sales["totalDiscountAmt"]
    df_sales["Aves_Sales_NetBillAmt"] = df_sales["netBillAmt_without_tax"]

    # ---- WAREHOUSE MAP ----
    df_wh = pd.read_excel(MASTER_FILE, sheet_name="Warehouse_name").astype(str)
    df_sales["outletCode"] = df_sales["outletCode"].astype(str)

    df_sales = df_sales.merge(
        df_wh[["Outletid", "D365 Warehouse Name"]],
        left_on="outletCode",
        right_on="Outletid",
        how="left"
    )

    # ---- LOCAL SALES ----
    local_json = requests.get(
        LOCAL_SALES_API_URL, params={"date": yesterday_local}, timeout=60
    ).json()

    df_local = json_to_df(local_json)
    df_local["lineAmount"] = pd.to_numeric(df_local["lineAmount"], errors="coerce")
    df_local["quantity"] = pd.to_numeric(df_local["quantity"], errors="coerce")
    df_local["storeCode"] = df_local["storeCode"].astype(str)

    df_local = df_local.merge(
        df_wh[["D365 Warehouse Code", "D365 Warehouse Name"]],
        left_on="storeCode",
        right_on="D365 Warehouse Code",
        how="left"
    )

    # ---- REMOVE FULLY EMPTY COLUMNS (Sales_Register) ----
    before_cols = df_sales.shape[1]
    df_sales = df_sales.dropna(axis=1, how="all")
    print(f"[INFO] Sales_Register: Dropped {before_cols - df_sales.shape[1]} empty columns")

    # ---- SUMMARY ----
    aves_grp = df_sales.groupby("D365 Warehouse Name").agg(
        Aves_Sales_NetBillAmt=("Aves_Sales_NetBillAmt", "sum"),
        Aves_Sales_Quantity=("quantity", "sum")
    ).reset_index()

    d365_grp = df_local.groupby("D365 Warehouse Name").agg(
        D365_LineAmount=("lineAmount", "sum"),
        D365_Quantity=("quantity", "sum")
    ).reset_index()

    netbill_summary = aves_grp.merge(d365_grp, on="D365 Warehouse Name", how="outer")

    netbill_summary["Diff_woTax_vs_LineAmount"] = (
        netbill_summary["Aves_Sales_NetBillAmt"] - netbill_summary["D365_LineAmount"]
    )

    netbill_summary["Diff_Quantity"] = (
        netbill_summary["Aves_Sales_Quantity"] - netbill_summary["D365_Quantity"]
    )

    total = netbill_summary.sum(numeric_only=True)
    total["D365 Warehouse Name"] = "Grand Total"
    netbill_summary = pd.concat([netbill_summary, pd.DataFrame([total])], ignore_index=True)

    warehouse_summary = netbill_summary.copy()

    # ---- EXCEL ----
    outfile = f"Aves_D365_sales_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    with pd.ExcelWriter(outfile, engine="xlsxwriter") as writer:
        df_sales.to_excel(writer, sheet_name="Sales_Register", index=False)
        df_local.to_excel(writer, sheet_name="Local_Sales", index=False)
        netbill_summary.to_excel(writer, sheet_name="NetBill_woTax_Summary", index=False)
        warehouse_summary.to_excel(writer, sheet_name="Warehouse_Summary", index=False)

    # ---- EMAIL ----
    html_body = build_email_html(netbill_summary, yesterday_display)

    msg = MIMEMultipart()
    msg["From"] = EMAIL_FROM
    msg["To"] = ", ".join(EMAIL_TO)
    msg["Subject"] = EMAIL_SUBJECT
    msg["Date"] = formatdate(localtime=True)
    msg.attach(MIMEText(html_body, "html"))

    with open(outfile, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{outfile}"')
        msg.attach(part)

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SMTP_USER, SMTP_PASSWORD)
        server.sendmail(EMAIL_FROM, EMAIL_TO, msg.as_string())

    os.remove(outfile)
    print("[INFO] Email sent and Excel file deleted")

# =========================
# ENTRY POINT
# =========================
if __name__ == "__main__":
    main()
