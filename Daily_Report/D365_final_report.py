import requests
import json
from datetime import datetime, timedelta, timezone
import pandas as pd  # pip install pandas openpyxl
import os
import shutil
import smtplib
from email.message import EmailMessage

# =========================
# CONFIG – FILL THESE
# =========================
TENANT_ID = "2abe1d88-c621-4034-be6a-59e929786544"   # your real tenant ID
CLIENT_ID = "c73125a6-fd33-4418-b07c-a4467ebe4ec2"   # app registration (client) ID
CLIENT_SECRET = "wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4"  # your client secret
RESOURCE = "https://nanda-prod.operations.dynamics.com"
BASE_URL = "https://nanda-prod.operations.dynamics.com/"

# ===================== EMAIL CONFIG =====================
SMTP_SERVER = "smtp.office365.com"      # or your SMTP server
SMTP_PORT = 587                         # typical for TLS
SENDER_EMAIL = "prithvi@nandus.com"
SENDER_PASSWORD = "fheZnX0UQ"           # <<< CHANGE THIS

TO_RECIPIENTS = [
    "prithvi@nandus.com",
    # "someone_else@nandus.com",
]

CC_RECIPIENTS = [
    "prithvi@nandus.com",
]

# Subject: D365 Yesterday Sales Report - YYYY-MM-DD
yesterday_local = datetime.now() - timedelta(days=1)
subject_date_str = yesterday_local.strftime("%Y-%m-%d")
EMAIL_SUBJECT = f"D365 Yesterday Sales Report - {subject_date_str}"
# =======================================================


# =========================
# Step 1: Generate Bearer Token
# =========================
def get_access_token():
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/token"

    payload = {
        "grant_type": "client_credentials",
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "resource": RESOURCE,
    }

    response = requests.post(url, data=payload)
    response.raise_for_status()

    token_data = response.json()
    access_token = token_data.get("access_token")

    if not access_token:
        raise RuntimeError(f"No access_token in token response: {token_data}")

    return access_token


# =========================
# Step 2: Call D365 Invoice API (PRO_CustInvoiceTransBi)
# =========================
def call_d365_invoice_api(token, date_str):
    """
    date_str example: '2025-11-18T00:00:00Z'
    Filter: InvoiceDate gt <2 days before today 00:00 UTC>
    (Later we filter to *yesterday only* before final D365 file)
    """
    odata = "data/PRO_CustInvoiceTransBi"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$filter": f"InvoiceDate gt {date_str}"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 3: Call D365 Customer API (CustTableBiEntities)
# =========================
def call_d365_customer_api(token):
    odata = "data/CustTableBiEntities"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$select": "AccountNum,Channels,StateName,ChannelsName"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 4: Call D365 Warehouses API (Warehouses)
# =========================
def call_d365_warehouse_api(token):
    odata = "data/Warehouses"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$select": "WarehouseId,WarehouseName,TransitWarehouseId,OperationalSiteId"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 5: Call D365 Item Master API (ItemMasterDatas)
# =========================
def call_d365_item_api(token):
    odata = "data/ItemMasterDatas"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$select": "ItemId,ItemGroupName,ItemName,CategoryName,CityName"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 6: Save a D365 response (value[]) to Excel
# =========================
def save_to_excel_from_odata(data, file_path):
    """
    Expects D365 OData style response:
    {
      "value": [
        {...row1...},
        {...row2...}
      ]
    }
    """
    records = data.get("value", [])

    if not records:
        print(f"ℹ️ No records found in response. Nothing to write to {file_path}.")
        return None

    df = pd.DataFrame(records)
    df.to_excel(file_path, index=False)
    print(f"✅ Data written to Excel file: {file_path}")
    return df


# =========================
# Step 7: VLOOKUP-style merge (CustAccount ↔ AccountNum)
# =========================
def merge_invoice_with_customer(df_invoice, df_customer, merged_file_path):
    if "CustAccount" not in df_invoice.columns:
        raise KeyError("Column 'CustAccount' not found in invoice data (PRO_CustInvoiceTransBi).")

    if "AccountNum" not in df_customer.columns:
        raise KeyError("Column 'AccountNum' not found in customer data (CustTableBiEntities).")

    cols_needed = ["AccountNum", "Channels", "StateName", "ChannelsName"]
    for col in cols_needed:
        if col not in df_customer.columns:
            raise KeyError(f"Column '{col}' not found in customer data (CustTableBiEntities).")

    df_customer_small = df_customer[cols_needed]

    merged = pd.merge(
        df_invoice,
        df_customer_small,
        how="left",
        left_on="CustAccount",
        right_on="AccountNum",
        suffixes=("", "_Cust"),
    )

    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Merged invoice + customer file saved as: {merged_file_path}")

    return merged


# =========================
# Step 8: VLOOKUP-style merge (InventLocationId ↔ WarehouseId)
# =========================
def merge_with_warehouse(df_in, df_warehouse, merged_file_path):
    if "InventLocationId" not in df_in.columns:
        raise KeyError("Column 'InventLocationId' not found in invoice/merged data.")

    required_wh_cols = [
        "WarehouseId",
        "WarehouseName",
        "TransitWarehouseId",
        "OperationalSiteId",
    ]

    for col in required_wh_cols:
        if col not in df_warehouse.columns:
            raise KeyError(f"Column '{col}' not found in warehouse data (Warehouses).")

    df_wh_small = df_warehouse[required_wh_cols]

    merged = pd.merge(
        df_in,
        df_wh_small,
        how="left",
        left_on="InventLocationId",
        right_on="WarehouseId",
        suffixes=("", "_Wh"),
    )

    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Merged file (with warehouse columns) saved as: {merged_file_path}")

    return merged


# =========================
# Helper: Filter to *yesterday only* by InvoiceDate
# =========================
def filter_to_yesterday_invoice(df_in, yesterday_date):
    """
    Filter dataframe rows where InvoiceDate's DATE part == yesterday_date.
    Keeps all other columns as-is.
    """
    if "InvoiceDate" not in df_in.columns:
        print("⚠️ 'InvoiceDate' column not found; skipping date filter.")
        return df_in

    df = df_in.copy()
    df["__InvoiceDate_dt"] = pd.to_datetime(df["InvoiceDate"], errors="coerce", utc=True)

    before_rows = len(df)
    mask = df["__InvoiceDate_dt"].dt.date == yesterday_date
    filtered = df[mask].drop(columns=["__InvoiceDate_dt"])

    print(
        f"ℹ️ Filtered rows by InvoiceDate = {yesterday_date}: "
        f"{before_rows} → {len(filtered)}"
    )

    return filtered


# =========================
# Step 9: Merge with Item Master & finalize columns
# =========================
def merge_with_item_master_and_finalize(df_in, df_item, final_file_path):
    if "ItemId" not in df_in.columns:
        raise KeyError("Column 'ItemId' not found in invoice/merged data.")

    required_item_cols = [
        "ItemId",
        "ItemGroupName",
        "ItemName",
        "CategoryName",
        "CityName",
    ]

    for col in required_item_cols:
        if col not in df_item.columns:
            raise KeyError(f"Column '{col}' not found in item master data (ItemMasterDatas).")

    df_item_small = df_item[required_item_cols]

    merged = pd.merge(
        df_in,
        df_item_small,
        how="left",
        on="ItemId",
        suffixes=("", "_Item"),
    )

    desired_columns = [
        "InvoiceId",
        "InvoiceDate",
        "LineCreationSequenceNumber",
        "Name",
        "InventSiteId",
        "PRO_TotalTax",
        "DiscAmount",
        "Qty",
        "QtyPhysical",
        "SalesId",
        "LineDisc",
        "DiscPercent",
        "LineAmount",
        "LineHeader",
        "InventLocationId",
        "SalesPrice",
        "SumLineDisc",
        "InventQty",
        "SalesUnit",
        "SGSTAmt",
        "LineNum",
        "TotalCharge",
        "ItemId",
        "CustAccount",
        "CGSTAmt",
        "LineAmountMST",
        "LinePercent",
        "InventTransId",
        "IGSTAmt",
        "Channels",
        "StateName",
        "ChannelsName",
        "WarehouseId",
        "WarehouseName",
        "TransitWarehouseId",
        "OperationalSiteId",
        "ItemGroupName",
        "ItemName",
        "CategoryName",
        "CityName",
    ]

    cols_present = [c for c in desired_columns if c in merged.columns]
    missing_cols = [c for c in desired_columns if c not in merged.columns]

    if missing_cols:
        print("⚠️ These expected columns are missing and will not appear in final file:")
        print(", ".join(missing_cols))

    merged_final = merged[cols_present]

    merged_final.to_excel(final_file_path, index=False)
    print(f"✅ Final D365 file saved as: {final_file_path}")

    return final_file_path


# =========================
# Step 10: Move intermediate files into a folder
# =========================
def archive_intermediate_files(folder_name, files_to_move, final_file_path):
    os.makedirs(folder_name, exist_ok=True)

    final_abs = os.path.abspath(final_file_path)

    for f in files_to_move:
        if not f:
            continue
        if not os.path.exists(f):
            continue

        src_abs = os.path.abspath(f)
        # Don't move the final file
        if src_abs == final_abs:
            continue

        dest_path = os.path.join(folder_name, os.path.basename(f))
        shutil.move(src_abs, dest_path)

    print(f"📂 Intermediate files moved to folder: {folder_name}")


# =========================
# PIVOT + EMAIL PART (from Script 2)
# =========================
def create_pivot_with_totals(df: pd.DataFrame) -> pd.DataFrame:
    """
    Create pivot:
      Rows    = WarehouseName
      Columns = ChannelsName
      Values  = SUM(LineAmount)

    Adds:
      - 'Total' column (row-wise sum)
      - 'Total' row at the bottom (column-wise sum)

    All numeric values are rounded to 2 decimals.
    """
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    required_cols = ["WarehouseName", "ChannelsName", "LineAmount"]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing columns: {missing}\n"
            f"Available columns: {list(df.columns)}"
        )

    # Base pivot without margins so we can control totals
    base_pivot = pd.pivot_table(
        df,
        index="WarehouseName",
        columns="ChannelsName",
        values="LineAmount",
        aggfunc="sum",
        fill_value=0,
    )

    # Row-wise total column
    base_pivot["Total"] = base_pivot.sum(axis=1)

    # Grand total row (column-wise sum across all rows, including Total column)
    total_row = base_pivot.sum(axis=0)
    total_row.name = "Total"

    # Append grand total row at the bottom
    full_pivot = pd.concat([base_pivot, total_row.to_frame().T])

    # Reset index so WarehouseName becomes first column
    full_pivot = full_pivot.reset_index()

    # Round all numeric columns to 2 decimals
    numeric_cols = full_pivot.select_dtypes(include=["number"]).columns
    full_pivot[numeric_cols] = full_pivot[numeric_cols].round(2)

    return full_pivot


def save_pivot_to_excel(excel_path: str, pivot: pd.DataFrame, sheet_name: str) -> None:
    """
    Save pivot table to a new/replace sheet in the same Excel file.
    """
    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:
        pivot.to_excel(writer, sheet_name=sheet_name, index=False)


def build_html_table_from_df(df: pd.DataFrame) -> str:
    """
    Convert DataFrame to a styled HTML table string suitable for email body.

    Requirements:
      - Table centered
      - Header bold, background #fedfca
      - Alternate row colors
      - Last column 'Total' bold
      - Last row (grand total) entirely bold
    """
    style = """
    <style>
      table.sales-report {
        border-collapse: collapse;
        margin-left: auto;
        margin-right: auto;
        font-family: Arial, sans-serif;
        font-size: 12px;
        text-align: center;
      }
      table.sales-report th, table.sales-report td {
        border: 1px solid #999999;
        padding: 4px 8px;
        text-align: center;
      }
      table.sales-report th {
        font-weight: bold;
        background-color: #fedfca;
      }
      /* Alternate row colors (skip header) */
      table.sales-report tbody tr:nth-child(odd) td {
        background-color: #ffffff;
      }
      table.sales-report tbody tr:nth-child(even) td {
        background-color: #f9f9f9;
      }
      /* Grand total row */
      table.sales-report tr.total-row td {
        font-weight: bold;
      }
      /* Total column */
      table.sales-report td.total-col {
        font-weight: bold;
      }
    </style>
    """

    cols = df.columns.tolist()
    n_rows = len(df)
    n_cols = len(cols)

    html = []
    html.append(style)
    html.append('<table class="sales-report">')

    # Header
    html.append("<thead><tr>")
    for col in cols:
        html.append(f"<th>{col}</th>")
    html.append("</tr></thead>")

    # Body
    html.append("<tbody>")
    for i, (_, row) in enumerate(df.iterrows()):
        # Assume the last row is the grand total row
        is_last_row = (i == n_rows - 1)
        tr_class = ' class="total-row"' if is_last_row else ""
        html.append(f"<tr{tr_class}>")

        for j, val in enumerate(row):
            # Format numbers to 2 decimals with comma separator
            if isinstance(val, (int, float)):
                cell_text = f"{val:,.2f}"
            else:
                cell_text = str(val)

            # Last column = Total column => bold
            if j == n_cols - 1:
                html.append(f'<td class="total-col">{cell_text}</td>')
            else:
                html.append(f"<td>{cell_text}</td>")

        html.append("</tr>")
    html.append("</tbody></table>")

    return "".join(html)


def send_email_with_pivot(html_table: str, excel_path: str) -> None:
    """
    Send an email:
      - HTML body with the pivot table
      - Excel file attached
    """
    msg = EmailMessage()
    msg["Subject"] = EMAIL_SUBJECT
    msg["From"] = SENDER_EMAIL
    msg["To"] = ", ".join(TO_RECIPIENTS)
    if CC_RECIPIENTS:
        msg["Cc"] = ", ".join(CC_RECIPIENTS)

    # Plain-text fallback
    msg.set_content(
        "Please find Yesterday's D365 sales report attached and in the email body."
    )

    # HTML body with table
    global subject_date_str
    html_body = f"""
    <html>
      <body>
        <p>Hi Team,</p>
        <p>Please find Yesterday's D365 sales report ({subject_date_str}):</p>
        {html_table}
        <p>Regards,<br>Prithiviraj S</p>
      </body>
    </html>
    """
    msg.add_alternative(html_body, subtype="html")

    # Attach the Excel file
    with open(excel_path, "rb") as f:
        file_data = f.read()
        file_name = os.path.basename(excel_path)

    msg.add_attachment(
        file_data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=file_name,
    )

    # Combine TO + CC for sending
    all_recipients = TO_RECIPIENTS + CC_RECIPIENTS

    # Send via SMTP
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, all_recipients, msg.as_string())


# =========================
# Main
# =========================
if __name__ == "__main__":
    try:
        # ========== 1) DATE HANDLING ==========
        today_utc_midnight = datetime.now(timezone.utc).replace(
            hour=0, minute=0, second=0, microsecond=0
        )

        # 2 days before today (for API)
        two_days_before_start = today_utc_midnight - timedelta(days=2)
        date_str = two_days_before_start.strftime("%Y-%m-%dT%H:%M:%SZ")

        # Yesterday date (for final file filter)
        yesterday_start = today_utc_midnight - timedelta(days=1)
        yesterday_date_only = yesterday_start.date()

        print(f"📅 Using InvoiceDate API filter (2 days before today, 00:00 UTC): {date_str}")
        print(f"📅 Final D365 will keep only rows where InvoiceDate date = {yesterday_date_only}")

        # Today date + time (local) for file names & folder
        now_for_files = datetime.now()
        file_timestamp = now_for_files.strftime("%Y%m%d_%H%M%S")
        print(f"🗂 File timestamp (today date & time): {file_timestamp}")

        # Final D365 file name
        final_d365_filename = f"D365_{file_timestamp}.xlsx"
        archive_folder_name = f"d365_{file_timestamp}"

        # ========== 2) GET TOKEN ==========
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # ========== 3) CALL INVOICE API ==========
        invoice_data = call_d365_invoice_api(access_token, date_str)
        print("✅ Invoice API response received.")

        # Intermediate file names
        invoice_file_name = f"PRO_CustInvoiceTransBi_{file_timestamp}.xlsx"
        merged_cust_file_name = f"PRO_CustInvoiceTransBi_with_CustTable_{file_timestamp}.xlsx"
        merged_wh_file_name = (
            f"PRO_CustInvoiceTransBi_with_CustTable_Warehouses_{file_timestamp}.xlsx"
        )

        # 4) Save invoice data to Excel (file 1)
        df_invoice = save_to_excel_from_odata(invoice_data, invoice_file_name)

        if df_invoice is None:
            print("ℹ️ No invoice data. Skipping customer, warehouse, item API, pivot & email.")
        else:
            # ========== 5) CALL CUSTOMER API ==========
            customer_data = call_d365_customer_api(access_token)
            print("✅ Customer API response received.")
            df_customer = pd.DataFrame(customer_data.get("value", []))

            # 6) Merge invoice + customer (CustAccount ↔ AccountNum)
            df_invoice_customer = merge_invoice_with_customer(
                df_invoice,
                df_customer,
                merged_cust_file_name,
            )

            # ========== 6) CALL WAREHOUSES API ==========
            warehouse_data = call_d365_warehouse_api(access_token)
            print("✅ Warehouses API response received.")
            df_warehouse = pd.DataFrame(warehouse_data.get("value", []))

            # 7) Merge with warehouse data (InventLocationId ↔ WarehouseId)
            df_inv_cust_wh = merge_with_warehouse(
                df_invoice_customer,
                df_warehouse,
                merged_wh_file_name,
            )

            # 7.5) Filter merged data to *yesterday only* by InvoiceDate
            df_inv_cust_wh_yesterday = filter_to_yesterday_invoice(
                df_inv_cust_wh,
                yesterday_date_only,
            )

            # ========== 7) CALL ITEM MASTER API ==========
            item_data = call_d365_item_api(access_token)
            print("✅ Item master API response received.")
            df_item = pd.DataFrame(item_data.get("value", []))

            # 8) Merge with item master data and create final D365 file
            final_path = merge_with_item_master_and_finalize(
                df_inv_cust_wh_yesterday,
                df_item,
                final_d365_filename,
            )

            # 9) Move all intermediate files into archive folder
            intermediate_files = [
                invoice_file_name,
                merged_cust_file_name,
                merged_wh_file_name,
            ]
            archive_intermediate_files(archive_folder_name, intermediate_files, final_path)

            # ========== 10) PIVOT + EMAIL ON FINAL FILE ==========
            print(f"📊 Reading final D365 file for pivot: {final_path}")
            df_final = pd.read_excel(final_path)

            pivot = create_pivot_with_totals(df_final)
            print("✅ Pivot created successfully.")

            pivot_sheet_name = "Pivot_Warehouse_Channel"
            save_pivot_to_excel(final_path, pivot, pivot_sheet_name)
            print(f"✅ Pivot table saved to sheet: {pivot_sheet_name}")

            html_table = build_html_table_from_df(pivot)
            send_email_with_pivot(html_table, final_path)
            print("✅ Email sent successfully with pivot table and Excel attachment.")

        print("🎉 Completed successfully.")

    except requests.exceptions.HTTPError as e:
        print("❌ HTTP error:", e)
        if e.response is not None:
            print("Status code:", e.response.status_code)
            try:
                print("Response body:", e.response.text)
            except Exception:
                pass
    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
    except Exception as e:
        print("❌ Unexpected error:", e)
