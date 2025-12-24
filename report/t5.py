import requests
import datetime
import pandas as pd
import smtplib
from email.message import EmailMessage
import os
from pathlib import Path

# ---- CONFIGURATION ----
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
ZABBIX_USER = "Admin"
ZABBIX_PASS = "agent@123"
HOST_GROUP = "Virtual machines"
EMAIL_FROM = "prithvi@nandus.com"
EMAIL_TO = ['prithvi@nandus.com']
# EMAIL_TO = ['prithvi@nandus.com','vijaym@nandus.com','Naveen.Johnson@nandus.com']
# EMAIL_CC = ['madhukumar.cm@nandus.com','itops@nandus.com']
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587
SMTP_USER = "prithvi@nandus.com"
SMTP_PASS = "fheZnX0UQ"
# ------------------------

def zabbix_api_request(method, params, auth=None):
    headers = {'Content-Type': 'application/json-rpc'}
    payload = {
        "jsonrpc": "2.0",
        "method": method,
        "params": params,
        "id": 1,
        "auth": auth
    }
    response = requests.post(ZABBIX_URL, json=payload, headers=headers)
    result = response.json()
    if "error" in result:
        print(f"❌ Zabbix API error for '{method}': {result['error']}")
        return []
    return result.get("result", [])

def login():
    response = zabbix_api_request("user.login", {
        "username": ZABBIX_USER,
        "password": ZABBIX_PASS
    })
    return response

def get_host_group_id(name, auth_token):
    groups = zabbix_api_request("hostgroup.get", {
        "filter": {"name": [name]}
    }, auth_token)
    return groups[0]["groupid"] if groups else None

def get_enabled_hosts(groupid, auth_token):
    return zabbix_api_request("host.get", {
        "groupids": groupid,
        "output": ["hostid", "name"],
        "filter": {"status": "0"}  # Enabled only
    }, auth_token)

def get_icmp_item(hostid, auth_token):
    items = zabbix_api_request("item.get", {
        "hostids": hostid,
        "search": {"name": "ICMP ping"},
        "output": ["itemid", "name", "value_type"],
        "filter": {"status": "0"}
    }, auth_token)
    for item in items:
        if item["value_type"] in ["0", "3"]:  # Numeric values
            return item
    return None

def get_availability(itemid, start_time, end_time, auth_token):
    start_ts = int(start_time.timestamp())
    end_ts = int(end_time.timestamp())

    values = zabbix_api_request("history.get", {
        "output": "extend",
        "history": 3,
        "itemids": itemid,
        "sortfield": "clock",
        "sortorder": "ASC",
        "time_from": start_ts,
        "time_till": end_ts,
        "limit": 10000
    }, auth_token)

    if not values:
        return "0.0"

    total = len(values)
    ok_count = sum(1 for v in values if float(v["value"]) > 0)
    ok_percent = round((ok_count / total) * 100, 2)
    return str(ok_percent)

def get_dynamic_days():
    today = datetime.datetime.now()
    weekday = today.weekday()  # Monday=0 ... Sunday=6
    base_days = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    if weekday == 0: return [0]     # Monday → Sunday
    elif weekday == 1: return [0, 1]
    elif weekday == 2: return [0, 1, 2]
    elif weekday == 3: return [0, 1, 2, 3]
    elif weekday == 4: return [0, 1, 2, 3, 4]
    elif weekday == 5: return [0, 1, 2, 3, 4, 5]
    elif weekday == 6: return [0, 1, 2, 3, 4, 5, 6]
    return []

def get_date_ranges_for_days():
    today = datetime.datetime.now()
    today_weekday = today.weekday()  # Monday=0
    day_offsets = get_dynamic_days()
    result = []
    for offset in day_offsets:
        days_ago = (today_weekday - offset + 7) % 7
        report_date = today - datetime.timedelta(days=days_ago)
        start = report_date.replace(hour=7, minute=0, second=0, microsecond=0)
        end = report_date.replace(hour=21, minute=0, second=0, microsecond=0)
        result.append((report_date.strftime("%d-%m-%Y"), start, end))
    return result

def build_report(auth_token):
    groupid = get_host_group_id(HOST_GROUP, auth_token)
    hosts = get_enabled_hosts(groupid, auth_token)

    headers = ["Store Name"]
    date_ranges = get_date_ranges_for_days()
    date_headers = [d[0] for d in date_ranges]
    headers.extend(date_headers)

    report_data = []
    for host in sorted(hosts, key=lambda x: x["name"]):
        icmp_item = get_icmp_item(host["hostid"], auth_token)
        if not icmp_item:
            continue
        row = [host["name"]]
        for _, start, end in date_ranges:
            ok_percent = get_availability(icmp_item["itemid"], start, end, auth_token)
            row.append(f"{ok_percent}%")
        report_data.append(row)

    df = pd.DataFrame(report_data, columns=headers)
    return df, date_headers


def send_email(df, date_headers, excel_file):
    msg = EmailMessage()
    today_str = datetime.datetime.now().strftime("%d-%m-%Y")
    msg['Subject'] = f"Retail Stores Network Uptime Summary - {today_str}"
    msg['From'] = EMAIL_FROM
    msg['To'] = EMAIL_TO
    # msg['Cc'] = EMAIL_CC

    # Simplified HTML table
    simple_df = df[["Store Name"] + date_headers]
    html_table = simple_df.to_html(index=False, border=0, justify='center', classes='zbx-table')
    styled_html = f"""
    <html>
    <head>
    <style>
    .zbx-table {{
        border-collapse: collapse;
        width: 100%;
    }}
    .zbx-table th, .zbx-table td {{
        border: 1px solid #000;
        padding: 6px;
        text-align: center;
    }}
    .zbx-table th {{
        background-color: #f2f2f2;
    }}
    </style>
    </head>
    <body>
    <p>Attached is the full availability report.</p>
    {html_table}
    </body>
    </html>
    """
    msg.set_content("Attached is the full availability report.\n\n", subtype='plain')
    msg.add_alternative(styled_html, subtype='html')

    with open(excel_file, 'rb') as f:
        msg.add_attachment(f.read(), maintype='application',
                           subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                           filename=os.path.basename(excel_file))

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SMTP_USER, SMTP_PASS)
        server.send_message(msg)
        print("✅ Email sent.")

def main():
    auth_token = login()
    df, date_headers = build_report(auth_token)

    today_str = datetime.datetime.now().strftime("%d-%m-%Y")
    excel_filename = f"Availability_Report_{today_str}.xlsx"
    filepath = Path.cwd() / excel_filename
    df.to_excel(filepath, index=False)

    send_email(df, date_headers, filepath)

if __name__ == "__main__":
    main()
