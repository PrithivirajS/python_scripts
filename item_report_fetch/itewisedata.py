#!/usr/bin/env python3

import os
import requests
import pandas as pd
from datetime import datetime, timedelta
import urllib3
import json

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# =========================
# CONFIG
# =========================
SALES_URL = "https://quickcheck.nandagroup.in:8086/middlewarepms/middleware/rest/billingLine/getSalesRegisterReport/"

BASE_PARAMS = {
    "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,614,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,1232,1233,1192,0",
    "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
    "reportType": "SalesRegisterReport"
}

OUTPUT_DIR = "Sales_Register_Last_7_Days"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# =========================
# DATE RANGE
# =========================
today = datetime.now()
dates = [today - timedelta(days=i) for i in range(1, 8)]

# =========================
# JSON NORMALIZER
# =========================
def extract_records(response_json):
    if isinstance(response_json, list):
        return response_json

    if isinstance(response_json, dict):
        for key in ("data", "result", "records", "response"):
            if key in response_json:
                value = response_json[key]
                if isinstance(value, list):
                    return value
                if isinstance(value, str):
                    try:
                        return json.loads(value)
                    except Exception:
                        pass
        return [response_json]

    return []

# =========================
# FETCH & SAVE
# =========================
for day in dates:
    day_display = day.strftime("%d-%b-%Y")
    day_file = day.strftime("%Y-%m-%d")

    print(f"[INFO] Fetching data for {day_display}")

    params = BASE_PARAMS.copy()
    params.update({"startDate": day_display, "endDate": day_display})

    try:
        response = requests.get(SALES_URL, params=params, verify=False, timeout=120)
        response.raise_for_status()

        records = extract_records(response.json())

        if not records:
            print(f"[WARN] No data for {day_display}")
            continue

        # JSON → column-wise DataFrame
        df = pd.DataFrame.from_records(records)

        # Flatten nested columns (if any)
        df = pd.json_normalize(df.to_dict(orient="records"), sep="_")

        # Remove fully empty columns ✅
        df.dropna(axis=1, how="all", inplace=True)

        # Add date column
        df["Sales_Date"] = day_file

        output_file = os.path.join(
            OUTPUT_DIR,
            f"Sales_Register_{day_file}.xlsx"
        )

        df.to_excel(output_file, index=False)

        print(f"[SUCCESS] Excel saved: {output_file}")

    except Exception as e:
        print(f"[ERROR] {day_display} → {e}")

print("[DONE] Empty columns removed and Excel files saved successfully")
