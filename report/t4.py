import requests
import pandas as pd
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from datetime import datetime, timedelta

# ------------------- Zabbix API Setup -------------------
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
ZABBIX_USER = "Admin"
ZABBIX_PASSWORD = "agent@123"

HEADERS = {'Content-Type': 'application/json'}

# ------------------- Email Setup -------------------
sender_email = "prithvi@nandus.com"
receiver_email = ['prithvi@nandus.com']
# receiver_email = ['prithvi@nandus.com', 'vijaym@nandus.com', 'Naveen.Johnson@nandus.com']
# cc_email = ['madhukumar.cm@nandus.com', 'itops@nandus.com']
email_password = "fheZnX0UQ"
smtp_server = "smtp.office365.com"
smtp_port = 587

# ------------------- Date Range Logic -------------------
def get_date_ranges():
    today = datetime.now()
    weekday = today.weekday()  # Monday=0, Sunday=6
    sunday = today - timedelta(days=weekday + 1 if weekday != 6 else 0)

    date_ranges = []
    for i in range(min(weekday, 6) + 1):  # Up to today (excluding today)
        day = sunday + timedelta(days=i)
        start = datetime(day.year, day.month, day.day, 7, 0, 0)
        end = datetime(day.year, day.month, day.day, 21, 0, 0)
        date_ranges.append((day.strftime("%Y-%m-%d"), int(start.timestamp()), int(end.timestamp())))
    return date_ranges

# ------------------- Zabbix API Calls -------------------
def zabbix_login():
    payload = {
        "jsonrpc": "2.0",
        "method": "user.login",
        "params": {
            "username": ZABBIX_USER,
            "password": ZABBIX_PASSWORD
        },
        "id": 1
    }
    response = requests.post(ZABBIX_URL, headers=HEADERS, json=payload).json()
    return response["result"]

def get_hosts(auth_token):
    payload = {
        "jsonrpc": "2.0",
        "method": "host.get",
        "params": {
            "output": ["hostid", "name"],
            "selectInterfaces": ["interfaceid", "ip"]
        },
        "auth": auth_token,
        "id": 2
    }
    response = requests.post(ZABBIX_URL, headers=HEADERS, json=payload).json()
    return response["result"]

def get_item_id(auth_token, hostid, item_name):
    payload = {
        "jsonrpc": "2.0",
        "method": "item.get",
        "params": {
            "output": ["itemid", "name"],
            "hostids": hostid,
            "search": {"key_": "icmpping"},
            "filter": {"name": [item_name]}
        },
        "auth": auth_token,
        "id": 3
    }
    response = requests.post(ZABBIX_URL, headers=HEADERS, json=payload).json()
    items = response["result"]
    return items[0]["itemid"] if items else None

def get_availability(auth_token, itemid, time_from, time_till):
    payload = {
        "jsonrpc": "2.0",
        "method": "history.get",
        "params": {
            "history": 3,
            "itemids": itemid,
            "time_from": time_from,
            "time_till": time_till,
            "output": "extend"
        },
        "auth": auth_token,
        "id": 4
    }
    response = requests.post(ZABBIX_URL, headers=HEADERS, json=payload).json()
    data = response["result"]
    if not data:
        return 0.0, 0.0
    total = len(data)
    ok_count = sum(1 for d in data if float(d["value"]) == 1.0)
    fail_count = total - ok_count
    ok_percent = (ok_count / total) * 100
    fail_percent = 100 - ok_percent
    return round(fail_percent, 4), round(ok_percent, 4)

# ------------------- Report Generation -------------------
def generate_report():
    auth_token = zabbix_login()
    hosts = get_hosts(auth_token)
    date_ranges = get_date_ranges()

    full_data = []

    for host in sorted(hosts, key=lambda x: x['name']):
        row = {"Store Name": host["name"], "Name": "ICMP ping"}
        for label, t_from, t_till in date_ranges:
            itemid = get_item_id(auth_token, host["hostid"], "ICMP ping")
            if itemid:
                problems, ok = get_availability(auth_token, itemid, t_from, t_till)
            else:
                problems, ok = 0.0, 0.0
            row[label] = ok
        full_data.append(row)

    df = pd.DataFrame(full_data)

    # Save full report to Excel
    now_str = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"icmp_report_{now_str}.xlsx"
    filepath = os.path.join(os.getcwd(), filename)
    df.to_excel(filepath, index=False)

    # Prepare email table (only yesterday’s data)
    yesterday_label = date_ranges[-1][0]
    email_df = df[["Store Name", yesterday_label]]
    html_table = email_df.to_html(index=False, border=1)

    return filepath, yesterday_label, html_table

# ------------------- Email Sending -------------------
def send_email(subject, body, attachment_path):
    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = ", ".join(receiver_email)
    # msg["Cc"] = ", ".join(cc_email)
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "html"))

    with open(attachment_path, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(attachment_path))
        part['Content-Disposition'] = f'attachment; filename="{os.path.basename(attachment_path)}"'
        msg.attach(part)

    try:
        with smtplib.SMTP(smtp_server, smtp_port) as server:
            server.starttls()
            server.login(sender_email, email_password)
            server.send_message(msg)
        print("✅ Email sent successfully.")
    except Exception as e:
        print(f"❌ Email sending failed: {e}")

# ------------------- Main Logic -------------------
def main():
    filepath, yesterday_label, html_table = generate_report()

    today_str = datetime.now().strftime("%Y-%m-%d")
    subject = f"Retail Stores Network Uptime Summary - {today_str}"

    body = f"""
    <html>
    <head>
    <style>
    table, th, td {{ border: 1px solid black; border-collapse: collapse; padding: 8px; }}
    th {{ background-color: #f2f2f2; }}
    </style>
    </head>
    <body>
    <p>Dear Team,</p>
    <p>Below is the ICMP Availability summary for <b>{yesterday_label}</b>:</p>
    {html_table}
    <p>Regards,<br>IT Ops</p>
    </body>
    </html>
    """
    send_email(subject, body, filepath)

if __name__ == "__main__":
    main()
