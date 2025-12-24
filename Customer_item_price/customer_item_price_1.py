import requests
import pandas as pd
from datetime import datetime, timedelta, timezone
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import os

# ---- CONFIGURATION ----
EMAIL_FROM = "it.communication@nandus.com"
EMAIL_TO = [
    "prithvi@nandus.com", "madhukumar.cm@nandus.com", "vishal.chaturvedi@nandus.com",
    "Subodh.kr@nandus.com", "Naveen.Johnson@nandus.com", "manoharajr@nandus.com",
    "kavitha@nandus.com", "vamsi@nandus.com", "akash.dr@nandus.com",
    "kirankumar.v@nandus.com", "keerthis@nandus.com", "dileep.g@nandus.com",
    "manjunathad@nandus.com", "nagesh.n@nandus.com", "pradeepk@nandus.com"
]
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587
SMTP_USER = "it.communication@nandus.com"
SMTP_PASS = "NVvqp3VfE3"
# ------------------------

# Step 1: Generate Bearer Token
def get_access_token():
    url = "https://login.microsoftonline.com/2abe1d88-c621-4034-be6a-59e929786544/oauth2/token"
    payload = {
        'grant_type': 'client_credentials',
        'client_id': 'c73125a6-fd33-4418-b07c-a4467ebe4ec2',
        'client_secret': 'wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4',
        'resource': 'https://nanda-prod.operations.dynamics.com'
    }
    response = requests.post(url, data=payload)
    response.raise_for_status()
    return response.json().get("access_token")


# Step 2: Call D365 API
def call_d365_api(token, date_str):
    url = f"https://nanda-prod.operations.dynamics.com/data/CustSpecItems?$filter=PRO_CreatedDateTime gt {date_str}"
    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()


# Step 3: Send email with Excel attachment
def send_email(excel_file, recipients, start_time, end_time):
    recipients_str = ", ".join(recipients)
    subject = f"New Price update of CustSpecItems - {start_time.strftime('%Y-%m-%d %H:%M')} to {end_time.strftime('%Y-%m-%d %H:%M')}"
    body = (
        f"Please find attached the CustSpecItems report for the newly created item prices "
        f"from {start_time.strftime('%Y-%m-%d %H:%M')} to {end_time.strftime('%Y-%m-%d %H:%M')}."
    )

    msg = MIMEMultipart()
    msg['From'] = EMAIL_FROM
    msg['To'] = recipients_str
    msg['Subject'] = subject
    msg.attach(MIMEText(body, 'plain'))

    # Attach Excel file
    with open(excel_file, "rb") as attachment:
        part = MIMEBase('application', 'octet-stream')
        part.set_payload(attachment.read())
        encoders.encode_base64(part)
        part.add_header('Content-Disposition', f"attachment; filename={os.path.basename(excel_file)}")
        msg.attach(part)

    # Send email
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SMTP_USER, SMTP_PASS)
        server.sendmail(EMAIL_FROM, recipients, msg.as_string())

    print(f"✅ Email sent to {recipients_str}")


# ---- MAIN EXECUTION ----
if __name__ == "__main__":
    try:
        # IST timezone offset
        ist_offset = timedelta(hours=5, minutes=30)

        # Current UTC and 1 hour ago UTC
        now_utc = datetime.now(timezone.utc)
        one_hour_ago_utc = now_utc - timedelta(hours=1)

        # Format for API
        date_filter_str = one_hour_ago_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        print(f" Fetching data from last 1 hour → {date_filter_str} UTC")

        # Get token
        token = get_access_token()
        print("✅ Access token generated.")

        # Call API
        data = call_d365_api(token, date_filter_str)
        records = data.get("value", [])

        if records:
            # Filter required fields
            fields = [
                "Customer", "ItemId", "InventSiteId", "InventLocationId", "ValidFrom", "ValidTo",
                "Description", "ValidFromDate", "UnitOfMeasureSymbol", "PRO_CreatedDateTime",
                "Category", "SalesPrice", "ItemGroupId", "ValidToDate"
            ]
            filtered_records = [{k: r.get(k) for k in fields} for r in records]

            # Save to Excel
            df = pd.DataFrame(filtered_records)
            run_time_ist = (datetime.now(timezone.utc) + ist_offset).strftime("%Y-%m-%d_%H-%M-%S")
            excel_filename = f"CustSpecItems_{run_time_ist}.xlsx"
            df.to_excel(excel_filename, index=False)
            print(f"✅ Data exported to Excel: {excel_filename}")

            # Send email
            start_time_ist = one_hour_ago_utc + ist_offset
            end_time_ist = now_utc + ist_offset
            send_email(excel_filename, EMAIL_TO, start_time_ist, end_time_ist)
        else:
            print("⚠️ No records found in last 1 hour. Email will not be sent.")

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
