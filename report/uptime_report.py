import requests
import json
import datetime
import pytz
import openpyxl

# Zabbix Server Details
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
USERNAME = "Admin"
PASSWORD = "agent@123"
HEADERS = {"Content-Type": "application/json-rpc"}

# Convert IST to UTC timestamps (7:00 AM to 9:00 PM Yesterday)
ist = pytz.timezone('Asia/Kolkata')
yesterday = datetime.datetime.now(ist) - datetime.timedelta(days=1)
start_ist = ist.localize(datetime.datetime(yesterday.year, yesterday.month, yesterday.day, 7, 0, 0))
end_ist = ist.localize(datetime.datetime(yesterday.year, yesterday.month, yesterday.day, 21, 0, 0))
start_utc = int(start_ist.astimezone(pytz.utc).timestamp())
end_utc = int(end_ist.astimezone(pytz.utc).timestamp())

# Step 1: Authenticate
def zabbix_login():
    payload = {
        "jsonrpc": "2.0",
        "method": "user.login",
        "params": {
            "username": USERNAME,
            "password": PASSWORD
        },
        "id": 1
    }
    res = requests.post(ZABBIX_URL, json=payload, headers=HEADERS)
    data = res.json()
    if "result" in data:
        return data["result"]
    else:
        print("Login failed:", json.dumps(data, indent=2))
        raise Exception("Login failed.")

# Step 2: Get All Hosts with visible name
def get_all_hosts(auth_token):
    payload = {
        "jsonrpc": "2.0",
        "method": "host.get",
        "params": {
            "output": ["hostid", "host", "name"]
        },
        "auth": auth_token,
        "id": 2
    }
    res = requests.post(ZABBIX_URL, json=payload, headers=HEADERS).json()
    return res.get("result", [])

# Step 3: Get Availability Data
def get_availability(auth_token, hostid):
    payload = {
        "jsonrpc": "2.0",
        "method": "availability.get",
        "params": {
            "hostids": hostid,
            "time_from": start_utc,
            "time_till": end_utc
        },
        "auth": auth_token,
        "id": 3
    }
    res = requests.post(ZABBIX_URL, json=payload, headers=HEADERS).json()
    return res.get("result", [])

# Step 4: Save to Excel
def save_report(data, filename="zabbix_availability_report.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Hostname", "Name", "Problems", "Ok", "Availability %"])
    for row in data:
        ws.append(row)
    wb.save(filename)
    print(f"Report saved as: {filename}")

# Main
if __name__ == "__main__":
    token = zabbix_login()
    all_hosts = get_all_hosts(token)

    report_data = []

    for host in all_hosts:
        hostid = host["hostid"]
        hostname = host["host"]
        visible_name = host["name"]

        availability_data = get_availability(token, hostid)
        if availability_data:
            item = availability_data[0]
            problems = int(item.get("unavailable", 0))
            ok = int(item.get("available", 0))
            total = problems + ok
            availability_percent = round((ok / total) * 100, 2) if total > 0 else 0.0
        else:
            problems = 0
            ok = 0
            availability_percent = 0.0

        report_data.append([hostname, visible_name, problems, ok, availability_percent])
        print(f"{hostname} | {visible_name} | Problems: {problems} | Ok: {ok} | Availability: {availability_percent}%")

    save_report(report_data)
