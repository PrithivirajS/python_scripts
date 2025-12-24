from zabbix_utils import ZabbixAPI
import time

# Connect to Zabbix API
zabbix = ZabbixAPI(url="https://10.10.10.12/api_jsonrpc.php")
zabbix.login("Admin", "agent@123")

print(f"Connected to Zabbix API Version: {zabbix.api_version()}")

# Define date range (Unix timestamps)
time_from = 1753128600  # 2023-10-01 00:00:00 UTC
time_till = 1753179000  # 2023-10-31 23:59:59 UTC

# Fetch events for a specific host
events = zabbix.event.get(
    output=["eventid", "clock", "value", "objectid"],
    hostids=["10682","10671"],
    source=0,
    object=0,
    time_from=time_from,
    time_till=time_till,
    sortfield=["clock"],
    sortorder="ASC"
)

# Calculate Problem and OK times
total_duration = time_till - time_from
problem_time = 0
current_state = None
last_clock = time_from

for event in events:
    clock = int(event["clock"])
    value = event["value"]
    triggerid = event["objectid"]

    if current_state == "1":  # Previous state was Problem
        problem_time += clock - last_clock
    current_state = value
    last_clock = clock

# Handle the period after the last event
if current_state == "1":
    problem_time += time_till - last_clock

ok_time = total_duration - problem_time
problem_percent = (problem_time / total_duration) * 100
ok_percent = (ok_time / total_duration) * 100

# Fetch trigger and host details
trigger = zabbix.trigger.get(triggerids=[events[0]["objectid"]], output=["description"])[0]
host = zabbix.host.get(hostids=["10160"], output=["host"])[0]

# Output results
print(f"Host: {host['host']}")
print(f"Trigger: {trigger['description']}")
print(f"Problem: {problem_percent:.2f}%")
print(f"OK: {ok_percent:.2f}%")
