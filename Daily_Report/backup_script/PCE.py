import os
import glob
import pandas as pd
import smtplib
from email.message import EmailMessage
from datetime import datetime, timedelta


# ===================== CONFIG: UPDATE THESE =====================
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

SENDER_EMAIL = "prithvi@nandus.com"
SENDER_PASSWORD = "fheZnX0UQ"

RECIPIENTS = [
    "prithvi@nandus.com",
]

CC_RECIPIENTS = [
    "it@nandus.com",
]

# Subject will be dynamically generated
# ===============================================================


def generate_subject() -> str:
    """Return subject line: D365 Yesterday Sales Report – <DATE>"""
    yesterday = datetime.now() - timedelta(days=1)
    formatted_date = yesterday.strftime("%Y-%m-%d")
    return f"D365 Yesterday Sales Report – {formatted_date}"


def find_single_excel_file(folder: str) -> str:
    pattern = os.path.join(folder, "*.xlsx")
    files = glob.glob(pattern)
    # Ignore Excel lock files
    real_files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not real_files:
        raise FileNotFoundError(f"No valid .xlsx files found in: {folder}")
    if len(real_files) > 1:
        raise RuntimeError(f"Multiple .xlsx files found: {real_files}")
    return real_files[0]


def create_pivot(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    required_cols = ["WarehouseName", "ChannelsName", "LineAmount"]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns: {missing}\nAvailable: {list(df.columns)}")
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
    pivot = pivot.reset_index()
    return pivot


def save_pivot_to_excel(excel_path: str, pivot: pd.DataFrame, sheet_name: str):
    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:
        pivot.to_excel(writer, sheet_name=sheet_name, index=False)


def build_html_table_from_df(df: pd.DataFrame) -> str:
    """
    Convert DataFrame to styled HTML table:
      - Center aligned
      - Header bold with background color #fedfca
    """

    # Basic HTML table from pandas
    html = df.to_html(
        index=False,
        border=1,
        justify="center",
        na_rep="0",
        classes="pivot-table"
    )

    # Add CSS styling
    styled_html = f"""
    <style>
        table.pivot-table {{
            margin-left: auto;
            margin-right: auto;
            border-collapse: collapse;
            text-align: center;
            font-family: Arial, sans-serif;
        }}

        table.pivot-table th {{
            background-color: #fedfca !important;
            font-weight: bold;
            text-align: center;
            padding: 8px;
        }}

        table.pivot-table td {{
            padding: 6px;
            text-align: center;
        }}
    </style>
    {html}
    """

    return styled_html


def send_email_with_pivot(html_table: str, excel_path: str):
    msg = EmailMessage()

    # Dynamic subject
    msg["Subject"] = generate_subject()
    msg["From"] = SENDER_EMAIL
    msg["To"] = ", ".join(RECIPIENTS)
    msg["Cc"] = ", ".join(CC_RECIPIENTS)

    # Final recipient list
    all_recipients = RECIPIENTS + CC_RECIPIENTS

    msg.set_content("Please find yesterday's D365 sales report attached.")

    html_body = f"""
    <html>
      <body>
        <p>Hi Team,</p>
        <p>Please find yesterday's D365 sales report:</p>
        {html_table}
        <br>
        <p>Regards,<br>Prithiviraj S</p>
      </body>
    </html>
    """
    msg.add_alternative(html_body, subtype="html")

    # Attach Excel file
    with open(excel_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=os.path.basename(excel_path),
        )

    # Send mail
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.send_message(msg, to_addrs=all_recipients)


def main():
    script_folder = os.path.dirname(os.path.abspath(__file__))

    excel_path = find_single_excel_file(script_folder)
    print(f"Using Excel file: {excel_path}")

    df = pd.read_excel(excel_path)

    pivot = create_pivot(df)
    print("Pivot created.")

    pivot_sheet_name = "Pivot_Warehouse_Channel"
    save_pivot_to_excel(excel_path, pivot, pivot_sheet_name)
    print("Pivot saved to Excel.")

    html_table = build_html_table_from_df(pivot)
    send_email_with_pivot(html_table, excel_path)
    print("Email sent successfully.")

    print("Process completed.")


if __name__ == "__main__":
    main()
