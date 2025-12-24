import requests
import pandas as pd
from datetime import datetime, timedelta
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import os

# ---- CONFIGURATION ----
EMAIL_FROM = "prithvi@nandus.com"
EMAIL_TO = ["prithvi@nandus.com","vishal.chaturvedi@nandus.com","madhukumar.cm@nandus.com","Subodh.kr@nandus.com","Naveen.Johnson@nandus.com","dhanush.s@nandus.com"]
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587
SMTP_USER = EMAIL_FROM
SMTP_PASS = "fheZnX0UQ"  # Replace with your Office365 App Password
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

# Step 2: Call D365 API for Transfer Orders
def call_d365_transfer_orders(token, start_date_utc, end_date_utc):
    url = (
        "https://nanda-prod.operations.dynamics.com/data/TransferOrderHeaders?"
        "$select=TransferOrderNumber,ShippingWarehouseId,ReceivingWarehouseId,"
        "TransferOrderStatus,RequestedShippingDate&"
        f"$filter=TransferOrderStatus eq Microsoft.Dynamics.DataEntities.InventTransferStatus'Created' "
        f"and RequestedShippingDate ge {start_date_utc} and RequestedShippingDate le {end_date_utc}"
    )
    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()

# Step 3: Send email with Excel attachment
def send_email(excel_filename, df, start_date_utc, end_date_utc):
    subject = "✅ Transfer Orders Created status Report - Last 12 Hours"
    body = f"""
    <p>Attached is the Transfer Orders report for the last 12 hours with Created status:</p>
    <p><b>Period:</b> {start_date_utc} → {end_date_utc}</p>
    <p><b>Total Records:</b> {len(df)}</p>
    <br>
    <p>Regards,<br>Automation Script</p>
    """
    msg = MIMEMultipart()
    msg["From"] = EMAIL_FROM
    msg["To"] = ", ".join(EMAIL_TO)
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "html"))

    # Attach Excel file
    with open(excel_filename, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(excel_filename))
    part['Content-Disposition'] = f'attachment; filename="{os.path.basename(excel_filename)}"'
    msg.attach(part)

    # Send email via SMTP
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SMTP_USER, SMTP_PASS)
        server.sendmail(EMAIL_FROM, EMAIL_TO, msg.as_string())

    print(f" Email sent to: {', '.join(EMAIL_TO)}")

# ---- MAIN EXECUTION ----
if __name__ == "__main__":
    try:
        # --- Last 12 hours relative to script run time ---
        now_utc = datetime.utcnow()
        twelve_hours_ago_utc = now_utc - timedelta(hours=12)

        start_date_utc = twelve_hours_ago_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        end_date_utc = now_utc.strftime("%Y-%m-%dT%H:%M:%SZ")

        print(f" Filtering RequestedShippingDate from {start_date_utc} to {end_date_utc} (last 12 hours)")

        # Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # Call API
        data = call_d365_transfer_orders(access_token, start_date_utc, end_date_utc)
        records = data.get("value", [])

        if records:
            fields = ["TransferOrderNumber", "ShippingWarehouseId", "ReceivingWarehouseId",
                      "TransferOrderStatus", "RequestedShippingDate"]
            filtered_records = [{k: r.get(k) for k in fields} for r in records]
            df = pd.DataFrame(filtered_records)

            run_time_utc = now_utc.strftime("%Y-%m-%d_%H-%M-%S")
            excel_filename = f"TransferOrders_Last12Hours_{run_time_utc}.xlsx"
            df.to_excel(excel_filename, index=False)
            print(f"✅ Transfer Orders exported to Excel: {excel_filename}")

            # Send email
            send_email(excel_filename, df, start_date_utc, end_date_utc)
        else:
            print("⚠️ No transfer orders found with status 'Created' in the last 12 hours. Email not sent.")

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
    except Exception as e:
        print("❌ Script failed:", e)
