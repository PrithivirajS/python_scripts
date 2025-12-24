import requests
import json
import csv
from datetime import datetime

# Zabbix server details
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
USERNAME = "Admin"
PASSWORD = "agent@123"
HOST_GROUP = "Virtual machines"

# Time range for availability report
TIME_FROM = "2025-07-30 07:00:00"
TIME_TILL = "2025-07-30 21:00:00"

def to_timestamp(dt_str):
    dt = datetime.strptime(dt_str, "%Y-%m-%d %H:%M:%S")
    return int(dt.timestamp())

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
    return zabbix_api("user.login", {
        "username": USERNAME,
        "password": PASSWORD
    })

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
        "filter": {"status": 0}  # Only enabled hosts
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
        "history": 3,  # Numeric (float)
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
    ok_pct = round((up / total) * 100, 4)
    problem_pct = round((down / total) * 100, 4)
    return problem_pct, ok_pct

def save_report(data):
    now = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"availability_report_{now}.csv"
    with open(filename, mode='w', newline='') as file:
        writer = csv.writer(file)
        writer.writerow(["Host", "Name", "Problems", "Ok"])
        for row in data:
            writer.writerow(row)
    print(f"✅ Report saved as '{filename}'")

def main():
    print("🔐 Logging into Zabbix...")
    auth_token = login()

    print("🔍 Fetching host group ID...")
    groupid = get_hostgroup_id(auth_token, HOST_GROUP)

    print("📡 Fetching hosts...")
    hosts = get_hosts(auth_token, groupid)

    print("📊 Generating report...")
    from_ts = to_timestamp(TIME_FROM)
    till_ts = to_timestamp(TIME_TILL)

    report = []
    for host in hosts:
        hostid = host["hostid"]
        hostname = host["host"]
        itemid, name = get_icmpping_item(auth_token, hostid)

        if itemid:
            history = get_history_data(auth_token, itemid, from_ts, till_ts)
            problems, ok = calculate_availability(history)
            report.append([hostname, name, f"{problems}%", f"{ok}%"])
        else:
            report.append([hostname, "ICMP Ping", "No Data", "No Data"])

    save_report(report)

main()
