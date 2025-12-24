from zabbix_utils import ZabbixAPI
import time
from datetime import datetime

# Connect to Zabbix API
try:
    zabbix = ZabbixAPI(url="http://10.10.10.12/zabbix/api_jsonrpc.php")
    zabbix.login("Admin","agent@123")
except Exception as e:
    print(f"Failed to connect to Zabbix API: {e}")
    exit(1)

# Define date range (Unix timestamps)
time_from = 1756224000  # 2025-07-18 00:00:00 UTC
time_till = 1756742399  # 2025-07-24 23:59:59 UTC
total_duration = time_till - time_from

# Fetch events for a specific host
try:
    events = zabbix.event.get(
        output=["eventid", "clock", "value", "objectid"],
        hostids=["10160"],  # Replace with your host ID
        source=0,  # Trigger events
        object=0,  # Trigger object
        time_from=time_from,
        time_till=time_till,
        sortfield=["clock"],
        sortorder="ASC"
    )
except Exception as e:
    print(f"Error fetching events: {e}")
    exit(1)

# Group events by trigger
trigger_events = {}
for event in events:
    triggerid = event["objectid"]
    if triggerid not in trigger_events:
        trigger_events[triggerid] = []
    trigger_events[triggerid].append({
        "clock": int(event["clock"]),
        "value": event["value"]
    })

# Calculate Problem and OK percentages for each trigger
results = []
for triggerid, events in trigger_events.items():
    problem_time = 0
    current_state = "0"  # Assume OK at time_from if no prior state
    last_clock = time_from

    for event in events:
        clock = event["clock"]
        value = event["value"]
        if current_state == "1":  # Previous state was Problem
            problem_time += clock - last_clock
        current_state = value
        last_clock = clock

    # Handle period after last event
    if current_state == "1":
        problem_time += time_till - last_clock

    ok_time = total_duration - problem_time
    problem_percent = (problem_time / total_duration) * 100 if total_duration > 0 else 0
    ok_percent = (ok_time / total_duration) * 100 if total_duration > 0 else 100

    # Fetch trigger and host details
    try:
        trigger = zabbix.trigger.get(triggerids=[triggerid], output=["description"])[0]
        host = zabbix.host.get(hostids=["10160"], output=["host"])[0]
    except Exception as e:
        print(f"Error fetching trigger/host details for trigger {triggerid}: {e}")
        continue

    results.append({
        "host": host["host"],
        "trigger": trigger["description"],
        "problem_percent": problem_percent,
        "ok_percent": ok_percent
    })

# Handle case with no events
if not trigger_events:
    try:
        host = zabbix.host.get(hostids=["10160"], output=["host"])[0]
        print(f"No events found for host {host['host']} in the specified date range.")
        print(f"Assuming OK state for the entire period: Problem: 0.00%, OK: 100.00%")
    except Exception as e:
        print(f"Error fetching host details: {e}")
    exit(0)

# Output results
for result in results:
    print(f"Host: {result['host']}")
    print(f"Trigger: {result['trigger']}")
    print(f"Problem: {result['problem_percent']:.2f}%")
    print(f"OK: {result['ok_percent']:.2f}%")
    print("-" * 50)

# Logout
zabbix.logout()
