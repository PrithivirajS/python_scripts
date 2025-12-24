import os
import glob
import pandas as pd
import smtplib
from email.message import EmailMessage
from datetime import datetime, timedelta

# ===================== CONFIG: UPDATE THESE =====================
SMTP_SERVER = "smtp.office365.com"      # or your SMTP server
SMTP_PORT = 587                         # typical for TLS
SENDER_EMAIL = "prithvi@nandus.com"
SENDER_PASSWORD = "fheZnX0UQ"  # <<< CHANGE THIS

TO_RECIPIENTS = [
    "prithvi@nandus.com",
    # "someone_else@nandus.com",
]

CC_RECIPIENTS = [
     "prithvi@nandus.com",
]

# Subject: D365 Yesterday Sales Report - YYYY-MM-DD
yesterday = datetime.now() - timedelta(days=1)
subject_date_str = yesterday.strftime("%Y-%m-%d")
EMAIL_SUBJECT = f"D365 Yesterday Sales Report - {subject_date_str}"
# ===============================================================


def find_single_excel_file(folder: str) -> str:
    """
    Find exactly one real .xlsx file in the given folder.
    Ignore temporary Excel files that start with '~$'.
    """
    pattern = os.path.join(folder, "*.xlsx")
    files = glob.glob(pattern)

    # Ignore Excel temporary lock files
    real_files = [f for f in files if not os.path.basename(f).startswith("~$")]

    if not real_files:
        raise FileNotFoundError(f"No valid .xlsx files found in folder: {folder}")
    if len(real_files) > 1:
        raise RuntimeError(
            f"More than one .xlsx file found in folder: {folder}\nFiles: {real_files}"
        )

    return real_files[0]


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

    # Grand total row (column-wise sum across all rows)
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
    # Basic CSS for styling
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

    # Combine TO + CC for sending (Bcc can be added similarly)
    all_recipients = TO_RECIPIENTS + CC_RECIPIENTS

    # Send via SMTP
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, all_recipients, msg.as_string())


def main():
    # Script folder (where .py is located)
    script_folder = os.path.dirname(os.path.abspath(__file__))

    # 1. Find the Excel file in the same folder (ignoring ~$.xlsx)
    excel_path = find_single_excel_file(script_folder)
    print(f"Using Excel file: {excel_path}")

    # 2. Read the first sheet with data
    df = pd.read_excel(excel_path)

    # 3. Create pivot table with Total column + Total row
    pivot = create_pivot_with_totals(df)
    print("Pivot created successfully.")

    # 4. Save pivot to same Excel file in a new/replace sheet
    pivot_sheet_name = "Pivot_Warehouse_Channel"
    save_pivot_to_excel(excel_path, pivot, pivot_sheet_name)
    print(f"Pivot table saved to sheet: {pivot_sheet_name}")

    # 5. Convert pivot to HTML table and send email
    html_table = build_html_table_from_df(pivot)
    send_email_with_pivot(html_table, excel_path)
    print("Email sent successfully with pivot table and Excel attachment.")

    print("Completed successfully.")


if __name__ == "__main__":
    main()
