import os
import glob
import pandas as pd
import smtplib
from email.message import EmailMessage
from datetime import date, timedelta
from html import escape

# ===================== CONFIG: UPDATE THESE =====================
SMTP_SERVER = "smtp.office365.com"      # or your SMTP server
SMTP_PORT = 587                         # typical for TLS
SENDER_EMAIL = "prithvi@nandus.com"
SENDER_PASSWORD = "fheZnX0UQ"  # <--- PUT YOUR PASSWORD / APP PASSWORD

# Main recipients (To)
RECIPIENTS = [
    "prithvi@nandus.com",
    # "someone@domain.com",
]

# CC recipients
CC_RECIPIENTS = [
    "prithvi@nandus.com",
]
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


def create_pivot(df: pd.DataFrame) -> pd.DataFrame:
    """
    Create pivot:
      Rows    = WarehouseName
      Columns = ChannelsName
      Values  = SUM(LineAmount)
      Includes TOTAL row & column.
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

    # Pivot with totals
    pivot = pd.pivot_table(
        df,
        index="WarehouseName",
        columns="ChannelsName",
        values="LineAmount",
        aggfunc="sum",
        margins=True,
        margins_name="Total",
        fill_value=0,
    )

    # Reset index
    pivot = pivot.reset_index()

    # ⭐ Fix: Round all numeric values to 2 decimals
    pivot = pivot.applymap(lambda x: round(x, 2) if isinstance(x, (int, float)) else x)

    return pivot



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


# def build_html_table_from_df(df: pd.DataFrame) -> str:
#     """
#     Convert DataFrame to a styled HTML table string for email body.
#     - Table centered
#     - Header bold with background #fedfca
#     - Alternate row colors
#     """
#     cols = list(df.columns)

#     html_lines = []
#     html_lines.append(
#         "<table style='border-collapse:collapse; "
#         "margin-left:auto; margin-right:auto; "
#         "font-family:Arial, sans-serif; font-size:12px;'>"
#     )

#     # Header
#     html_lines.append("<thead><tr>")
#     for col in cols:
#         html_lines.append(
#             "<th style='border:1px solid #000000; padding:4px 8px; "
#             "background-color:#fedfca; font-weight:bold; text-align:center;'>"
#             f"{escape(str(col))}</th>"
#         )
#     html_lines.append("</tr></thead>")

#     # Body with alternate row colors
#     html_lines.append("<tbody>")
#     for i, (_, row) in enumerate(df.iterrows()):
#         bg_color = "#ffffff" if i % 2 == 0 else "#fff7ef"
#         html_lines.append(f"<tr style='background-color:{bg_color};'>")
#         for col in cols:
#             value = row[col]
#             # Convert NaN to empty string
#             text = "" if pd.isna(value) else str(value)
#             html_lines.append(
#                 "<td style='border:1px solid #000000; padding:4px 8px; "
#                 "text-align:center;'>"
#                 f"{escape(text)}</td>"
#             )
#         html_lines.append("</tr>")
#     html_lines.append("</tbody>")

#     html_lines.append("</table>")

#     return "\n".join(html_lines)

def build_html_table_from_df(df: pd.DataFrame) -> str:
    """
    Convert DataFrame to a styled HTML table string for email body.
    - Center aligned
    - Header bold with background #fedfca
    - Alternate row colors
    - Last column 'Total' is bold
    """
    cols = list(df.columns)
    last_col = cols[-1]   # Total column (last column)

    html_lines = []
    html_lines.append(
        "<table style='border-collapse:collapse; "
        "margin-left:auto; margin-right:auto; "
        "font-family:Arial, sans-serif; font-size:12px;'>"
    )

    # ---------------- HEADER ----------------
    html_lines.append("<thead><tr>")
    for col in cols:
        html_lines.append(
            "<th style='border:1px solid #000000; padding:4px 8px; "
            "background-color:#fedfca; font-weight:bold; text-align:center;'>"
            f"{escape(str(col))}</th>"
        )
    html_lines.append("</tr></thead>")

    # ---------------- BODY ----------------
    html_lines.append("<tbody>")
    for i, (_, row) in enumerate(df.iterrows()):
        bg_color = "#ffffff" if i % 2 == 0 else "#fff7ef"
        html_lines.append(f"<tr style='background-color:{bg_color};'>")

        for col in cols:
            value = row[col]
            text = "" if pd.isna(value) else str(value)

            # ⭐ BOLD only the Total column values
            if col == last_col:
                html_lines.append(
                    "<td style='border:1px solid #000000; padding:4px 8px; "
                    "text-align:center; font-weight:bold;'>"
                    f"{escape(text)}</td>"
                )
            else:
                html_lines.append(
                    "<td style='border:1px solid #000000; padding:4px 8px; "
                    "text-align:center;'>"
                    f"{escape(text)}</td>"
                )
        html_lines.append("</tr>")

    html_lines.append("</tbody>")
    html_lines.append("</table>")

    return "\n".join(html_lines)


def send_email_with_pivot(subject: str, html_table: str, excel_path: str) -> None:
    """
    Send an email:
      - HTML body with the pivot table
      - Excel file attached
      - Subject passed in as argument
    """
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = SENDER_EMAIL
    msg["To"] = ", ".join(RECIPIENTS)
    if CC_RECIPIENTS:
        msg["Cc"] = ", ".join(CC_RECIPIENTS)

    # Plain-text fallback
    msg.set_content(
        "Please find Yesterday's D365 sales report attached and in the email body."
    )

    # HTML body with styled table
    html_body = f"""
    <html>
      <body>
        <p>Hi Team,</p>
        <p>Please find Yesterday's D365 sales report:</p>
        {html_table}
        <p>Regards,<br>Python Automation</p>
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

    # Combine all recipients (To + Cc) for sending
    all_recipients = RECIPIENTS + CC_RECIPIENTS

    # Send via SMTP
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, all_recipients, msg.as_string())


def main():
    # Script folder (where this .py is located)
    script_folder = os.path.dirname(os.path.abspath(__file__))

    # 1. Find the Excel file in the same folder (ignoring ~$.xlsx)
    excel_path = find_single_excel_file(script_folder)
    print(f"Using Excel file: {excel_path}")

    # 2. Read the first sheet with data
    df = pd.read_excel(excel_path)

    # 3. Create pivot table with TOTAL row & column
    pivot = create_pivot(df)
    print("Pivot created successfully.")

    # 4. Save pivot to same Excel file in a new/replace sheet
    pivot_sheet_name = "Pivot_Warehouse_Channel"
    save_pivot_to_excel(excel_path, pivot, pivot_sheet_name)
    print(f"Pivot table saved to sheet: {pivot_sheet_name}")

    # 5. Build dynamic subject:
    #    "D365 yesterday Sales Report - YYYY-MM-DD"
    yesterday = date.today() - timedelta(days=1)
    subject = f"D365 yesterday Sales Report - {yesterday.strftime('%Y-%m-%d')}"

    # 6. Convert pivot to styled HTML table and send email
    html_table = build_html_table_from_df(pivot)
    send_email_with_pivot(subject, html_table, excel_path)
    print("Email sent successfully with pivot table and Excel attachment.")

    print("Completed successfully.")


if __name__ == "__main__":
    main()
