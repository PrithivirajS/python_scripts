import requests
import json
from datetime import datetime, timedelta
from openpyxl import Workbook
import pandas as pd
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.text import MIMEText
import os

# Zabbix configuration
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
USERNAME = "Admin"
PASSWORD = "agent@123"
HOST_GROUP = "Virtual machines"

# Email configuration
SENDER_EMAIL = "prithvi@nandus.com"
RECEIVER_EMAILS = ["prithvi@nandus.com", "vijaym@nandus.com", "Naveen.Johnson@nandus.com"]
CC_EMAILS = ["madhukumar.cm@nandus.com", "itops@nandus.com"]
EMAIL_PASSWORD = "fheZnX0UQ"
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

# Date setup
YESTERDAY = datetime.now() - timedelta(days=1)
TODAY_DATE = datetime.now().strftime('%Y-%m-%d')
YESTERDAY_DATE = YESTERDAY.strftime('%Y-%m-%d')
START_TIME = YESTERDAY.replace(hour=7, minute=0, second=0)
END_TIME = YESTERDAY.replace(hour=21, minute=0, second=0)

def to_timestamp(dt_obj):
    return int(dt_obj.timestamp())

def zabbix_api(method, params, auth=None):
    headers = {"Content-Type": "application/json"}
    payload = {
        "jsonrpc": "2.0",
        "method": method,
        "params": params,
        "id": 1,
        "auth": auth,
    }
    response = requests.post(ZABBIX_URL, headers=headers, data=json.dumps(payload))
    data = response.json()
    if 'error' in data:
        raise Exception(f"Zabbix API error: {data['error']}")
    return data["result"]

def login():
    return zabbix_api("user.login", {"username": USERNAME, "password": PASSWORD})

def get_hostgroup_id(auth, group_name):
    groups = zabbix_api("hostgroup.get", {
        "output": "extend",
        "filter": {"name": [group_name]}
    }, auth)
    if not groups:
        raise Exception(f"Host group '{group_name}' not found.")
    return groups[0]["groupid"]

def get_hosts(auth, groupid):
    return zabbix_api("host.get", {
        "output": ["hostid", "host"],
        "groupids": groupid,
        "filter": {"status": 0}
    }, auth)

def get_icmpping_item(auth, hostid):
    items = zabbix_api("item.get", {
        "output": ["itemid", "key_", "name"],
        "hostids": hostid,
        "search": {"key_": "icmpping"},
        "sortfield": "name"
    }, auth)
    for item in items:
        if item["key_"] == "icmpping":
            return item["itemid"], item["name"]
    return None, None

def get_history_data(auth, itemid, from_ts, till_ts):
    return zabbix_api("history.get", {
        "output": "extend",
        "history": 3,
        "itemids": itemid,
        "sortfield": "clock",
        "sortorder": "ASC",
        "time_from": from_ts,
        "time_till": till_ts,
        "limit": 10000
    }, auth)

def calculate_availability(history_data):
    if not history_data:
        return 0.0, 0.0
    up = sum(1 for h in history_data if float(h["value"]) > 0)
    total = len(history_data)
    down = total - up
    ok_pct = round((up / total) * 100, 2)
    problem_pct = round((down / total) * 100, 2)
    return problem_pct, ok_pct

def save_report_excel(data, filename):
    wb = Workbook()
    ws = wb.active
    ws.append(["Store Name", "Name", "Problems", "Ok"])
    for row in data:
        ws.append(row)
    wb.save(filename)

def send_email(full_excel_path, filtered_data):
    df_filtered = pd.DataFrame(filtered_data, columns=["Store Name", YESTERDAY_DATE])
    html_table = df_filtered.to_html(index=False, border=1)

    msg = MIMEMultipart()
    msg["From"] = SENDER_EMAIL
    msg["To"] = ", ".join(RECEIVER_EMAILS)
    msg["Cc"] = ", ".join(CC_EMAILS)
    msg["Subject"] = f"Retail Stores Network Uptime Summary - {TODAY_DATE}"

    custom_css = """
    <style>
    table, th, td { border: 1px solid black; border-collapse: collapse; padding: 8px; }
    th { background-color: #f2f2f2; }
    </style>
    """

    html_body = f"""
    <html>
     <head>{custom_css}</head>
      <body>
        <p>Dear Team,</p>
        <p>Please find below the network uptime summary:</p>
        {html_table}
        <p>Regards,<br>IT Ops</p>
      </body>
    </html>
    """

    msg.attach(MIMEText(html_body, "html"))

    with open(full_excel_path, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(full_excel_path))
        part["Content-Disposition"] = f'attachment; filename="{os.path.basename(full_excel_path)}"'
        msg.attach(part)

    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(SENDER_EMAIL, EMAIL_PASSWORD)
            server.sendmail(SENDER_EMAIL, RECEIVER_EMAILS + CC_EMAILS, msg.as_string())
        print("✅ Email sent successfully!")
    except Exception as e:
        print(f"❌ Email sending failed: {e}")

def main():
    auth_token = login()
    groupid = get_hostgroup_id(auth_token, HOST_GROUP)
    hosts = get_hosts(auth_token, groupid)

    from_ts = to_timestamp(START_TIME)
    till_ts = to_timestamp(END_TIME)

    full_data = []
    filtered_data = []

    for host in hosts:
        hostid = host["hostid"]
        hostname = host["host"]  # Store Name
        itemid, name = get_icmpping_item(auth_token, hostid)

        if itemid:
            history = get_history_data(auth_token, itemid, from_ts, till_ts)
            problems, ok = calculate_availability(history)
            full_data.append([hostname, "ICMP ping", f"{problems}%", f"{ok}%"])
            filtered_data.append([hostname, f"{ok}%"])
        else:
            full_data.append([hostname, "ICMP ping", "No Data", "No Data"])
            filtered_data.append([hostname, "No Data"])

    # Sort both lists by Store Name (hostname)
    full_data.sort(key=lambda x: x[0])
    filtered_data.sort(key=lambda x: x[0])

    filename = f"availability_report_{YESTERDAY_DATE}.xlsx"
    current_dir = os.path.dirname(os.path.abspath(__file__))
    excel_path = os.path.join(current_dir, filename)

    save_report_excel(full_data, excel_path)
    send_email(excel_path, filtered_data)

if __name__ == "__main__":
    main()
