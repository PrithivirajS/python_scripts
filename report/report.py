import requests
import json
import datetime
import pytz
import openpyxl

# Configuration
ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
USERNAME = "Admin"
PASSWORD = "agent@123"
HEADERS = {"Content-Type": "application/json-rpc"}

# Get time range in UTC (7 AM to 9 PM IST for yesterday)
ist = pytz.timezone('Asia/Kolkata')
yesterday = datetime.datetime.now(ist) - datetime.timedelta(days=1)
start_ist = ist.localize(datetime.datetime(yesterday.year, yesterday.month, yesterday.day, 7, 0, 0))
end_ist = ist.localize(datetime.datetime(yesterday.year, yesterday.month, yesterday.day, 21, 0, 0))
start_utc = int(start_ist.astimezone(pytz.utc).timestamp())
end_utc = int(end_ist.astimezone(pytz.utc).timestamp())

def zabbix_login():
    payload = {
        "jsonrpc": "2.0",
        "method": "user.login",
        "params": {"username": USERNAME, "password": PASSWORD},
        "id": 1
    }
    res = requests.post(ZABBIX_URL, json=payload, headers=HEADERS).json()
    if "result" in res:
        return res["result"]
    print("Login failed:", json.dumps(res, indent=2))
    exit(1)

def get_all_hosts(auth_token):
    payload = {
        "jsonrpc": "2.0",
        "method": "host.get",
        "params": {"output": ["hostid", "host"]},
        "auth": auth_token,
        "id": 2
    }
    return requests.post(ZABBIX_URL, json=payload, headers=HEADERS).json()["result"]

def get_icmp_items(auth_token, hostid):
    payload = {
        "jsonrpc": "2.0",
        "method": "item.get",
        "params": {
            "output": ["itemid", "key_", "name"],
            "hostids": hostid,
            "search": {"key_": "icmpping"},
            "sortfield": "name"
        },
        "auth": auth_token,
        "id": 3
    }
    return requests.post(ZABBIX_URL, json=payload, headers=HEADERS).json()["result"]

def get_availability_stats(auth_token, itemid):
    payload = {
        "jsonrpc": "2.0",
        "method": "history.get",
        "params": {
            "output": "extend",
            "history": 3,  # Adjust history type based on item (0 for float, 3 for integer)
            "itemids": itemid,
            "time_from": start_utc,
            "time_till": end_utc
        },
        "auth": auth_token,
        "id": 4
    }
    result = requests.post(ZABBIX_URL, json=payload, headers=HEADERS).json()["result"]
    if not result:
        return ("No Data", "No Data")
    
    values = [float(v["value"]) for v in result]
    total = len(values)
    if total == 0:
        return ("No Data", "No Data")
    
    # For icmpping, 1 is up, 0 is down
    # For icmppingloss, value is percentage of loss
    # For icmppingsec, value is response time in seconds
    ok_pct = (sum(1 for v in values if v > 0) / total * 100) if "icmpping[" in result[0]["itemid"] else (100 - sum(values) / total)
    problem_pct = 100 - ok_pct
    return (f"{problem_pct:.4f}%" if problem_pct > 0 else "", f"{ok_pct:.4f}%")

def map_item_to_trigger_name(item_key, item_name):
    if "icmpping[" in item_key:
        return "ICMP Ping: Unavailable by ICMP ping"
    elif "icmppingloss" in item_key:
        return "ICMP Ping: High ICMP ping loss"
    elif "icmppingsec" in item_key:
        return "ICMP Ping: High ICMP ping response time"
    return item_name

def write_report(data, filename="zabbix_availability_detailed1.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ICMP Availability"
    ws.append(["Host", "Name", "Problems", "Ok", "Graph"])
    for row in data:
        ws.append(row)
    wb.save(filename)
    print(f"✅ Report saved to: {filename}")

# Main
if __name__ == "__main__":
    token = zabbix_login()
    hosts = get_all_hosts(token)
    report = []

    for host in hosts:
        hostname = host["host"]
        items = get_icmp_items(token, host["hostid"])

        for item in items:
            itemid = item["itemid"]
            item_key = item["key_"]
            trigger_name = map_item_to_trigger_name(item_key, item["name"])
            problem_pct, ok_pct = get_availability_stats(token, itemid)
            report.append([hostname, trigger_name, problem_pct, ok_pct, "Show"])

    write_report(report)
