from zabbix_utils import ZabbixAPI
import time
from datetime import datetime, timedelta

# Connect to Zabbix API
api = ZabbixAPI(server="http://10.10.10.12/zabbix/")
api.login("Admin", "agent@123")

# Define time range (last 30 days)
time_till = int(time.time())
time_from = time_till - (30 * 24 * 3600)

# Step 1: Get triggers for a host
triggers = api.trigger.get(
    output=["triggerid", "description"],
    filter={"host": ["Zabbix server"]}
)

# Step 2: Get events for each trigger
for trigger in triggers:
    triggerid = trigger["triggerid"]
    events = api.event.get(
        objectids=[triggerid],
        source=0,
        object=0,
        time_from=time_from,
        time_till=time_till,
        output=["eventid", "clock", "value"],
        sortfield=["clock"],
        sortorder="ASC"
    )

    # Step 3: Calculate availability
    def calculate_availability(events, time_from, time_till):
        total_time = time_till - time_from
        ok_time = 0
        problem_time = 0
        current_time = time_from
        current_state = 0

        for event in events:
            event_time = int(event["clock"])
            if event["value"] == "1":
                if current_state == 0:
                    ok_time += event_time - current_time
                current_state = 1
            else:
                if current_state == 1:
                    problem_time += event_time - current_time
                current_state = 0
            current_time = event_time

        if current_state == 1:
            problem_time += time_till - current_time
        else:
            ok_time += time_till - current_time

        ok_percent = (ok_time / total_time) * 100
        problem_percent = (problem_time / total_time) * 100
        return {"OK%": round(ok_percent, 2), "Problem%": round(problem_percent, 2)}

    result = calculate_availability(events, time_from, time_till)
    print(f"Trigger: {trigger['description']}")
    print(f"OK%: {result['OK%']}, Problem%: {result['Problem%']}")
