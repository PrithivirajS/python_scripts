import requests
import json
import pandas as pd
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.text import MIMEText
from datetime import datetime, timedelta
from openpyxl import Workbook
from io import BytesIO

# Zabbix Credentials
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
USERNAME = "Admin"
PASSWORD = "agent@123"
HOST_GROUP = "Virtual machines"

# Email Setup
sender_email = "prithvi@nandus.com"
receiver_email = ['prithvi@nandus.com']
# receiver_email = ['prithvi@nandus.com', 'vijaym@nandus.com', 'Naveen.Johnson@nandus.com']
# cc_email = ['madhukumar.cm@nandus.com', 'itops@nandus.com']
email_password = "fheZnX0UQ"
smtp_server = "smtp.office365.com"
smtp_port = 587

# Time Settings
yesterday = datetime.now() - timedelta(days=1)
start_time = yesterday.replace(hour=7, minute=0, second=0, microsecond=0)
end_time = yesterday.replace(hour=21, minute=0, second=0, microsecond=0)
header_date = yesterday.strftime("%Y-%m-%d")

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
    groups = zabbix_api("hostgroup.get", {"output": "extend", "filter": {"name": [group_name]}}, auth)
    return groups[0]["groupid"]

def get_hosts(auth, groupid):
    return zabbix_api("host.get", {"output": ["hostid", "host"], "groupids": groupid, "filter": {"status": 0}}, auth)

def get_icmpping_item(auth, hostid):
    items = zabbix_api("item.get", {
        "output": ["itemid", "key_"],
        "hostids": hostid,
        "search": {"key_": "icmpping"},
    }, auth)
    for item in items:
        if item["key_"] == "icmpping":
            return item["itemid"]
    return None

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

def calculate_ok_percentage(history_data):
    if not history_data:
        return "0%"
    up = sum(1 for h in history_data if float(h["value"]) > 0)
    total = len(history_data)
    return f"{round((up / total) * 100, 2)}%" if total else "0%"

def create_report():
    auth = login()
    groupid = get_hostgroup_id(auth, HOST_GROUP)
    hosts = get_hosts(auth, groupid)
    from_ts = to_timestamp(start_time)
    till_ts = to_timestamp(end_time)

    report_data = []
    for host in hosts:
        itemid = get_icmpping_item(auth, host["hostid"])
        if itemid:
            history = get_history_data(auth, itemid, from_ts, till_ts)
            ok = calculate_ok_percentage(history)
        else:
            ok = "No Data"
        report_data.append([host["host"], ok])

    df = pd.DataFrame(report_data, columns=["Host", header_date])
    return df

def send_email(df):
    today_name = datetime.now().strftime('%A')
    subject = f"Retail Stores Network Uptime Summary - {today_name}"

    # HTML table
    html_table = df.to_html(index=False, border=0.5, justify='center')
    custom_css = """
    <style>
    table, th, td {
        border: 1px solid black;
        border-collapse: collapse;
        padding: 8px;
    }
    th {background-color: #f2f2f2;}
    </style>
    """
    body = f"<html><head>{custom_css}</head><body>{html_table}</body></html>"

    # Create Excel in memory
    excel_stream = BytesIO()
    df.to_excel(excel_stream, index=False)
    excel_stream.seek(0)

    # Build email
    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = ", ".join(receiver_email)
    # msg["Cc"] = ", ".join(cc_email)
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "html"))

    part = MIMEApplication(excel_stream.read(), Name=f"Network_Uptime_Report_{header_date}.xlsx")
    part["Content-Disposition"] = f'attachment; filename="Network_Uptime_Report_{header_date}.xlsx"'
    msg.attach(part)

    # Send
    with smtplib.SMTP(smtp_server, smtp_port) as server:
        server.starttls()
        server.login(sender_email, email_password)
        server.send_message(msg)
    print("✅ Email sent successfully.")

if __name__ == "__main__":
    df_report = create_report()
    send_email(df_report)
