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

MASTER_FILE = "Aves_item_master.xlsx"
ITEM_SHEET = "Aves_itemname_master"
WAREHOUSE_SHEET = "Warehouse_name"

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
        for k in ("data", "result", "records", "response"):
            if k in response_json:
                v = response_json[k]
                if isinstance(v, list):
                    return v
                if isinstance(v, str):
                    try:
                        return json.loads(v)
                    except:
                        pass
        return [response_json]
    return []

# =========================
# LOAD MASTER FILES
# =========================
item_master = pd.read_excel(MASTER_FILE, sheet_name=ITEM_SHEET)
warehouse_master = pd.read_excel(MASTER_FILE, sheet_name=WAREHOUSE_SHEET)

# =========================
# FETCH ALL 7 DAYS DATA
# =========================
all_days_df = []

for day in dates:
    day_display = day.strftime("%d-%b-%Y")
    day_file = day.strftime("%Y-%m-%d")

    print(f"[INFO] Fetching {day_display}")

    params = BASE_PARAMS.copy()
    params.update({"startDate": day_display, "endDate": day_display})

    response = requests.get(SALES_URL, params=params, verify=False, timeout=120)
    response.raise_for_status()

    records = extract_records(response.json())
    if not records:
        continue

    df = pd.json_normalize(records, sep="_")
    df.dropna(axis=1, how="all", inplace=True)
    df["Sales_Date"] = day_file

    all_days_df.append(df)

# =========================
# MERGE 7 DAYS
# =========================
if not all_days_df:
    raise SystemExit("No data received for last 7 days")

sales_df = pd.concat(all_days_df, ignore_index=True)

# =========================
# VLOOKUP – ITEM MASTER
# =========================
sales_df = sales_df.merge(
    item_master[["aves_id", "dy_code", "D365_item_Name"]],
    left_on="itemId",
    right_on="aves_id",
    how="left"
)

sales_df.drop(columns=["aves_id"], inplace=True)

# =========================
# VLOOKUP – WAREHOUSE MASTER
# =========================
sales_df = sales_df.merge(
    warehouse_master[["Outletid", "D365 Warehouse Code", "D365 Warehouse Name"]],
    left_on="outletCode",
    right_on="Outletid",
    how="left"
)

sales_df.drop(columns=["Outletid"], inplace=True)

# =========================
# WAREHOUSE-WISE EXCEL FILES
# =========================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

for wh_name, wh_df in sales_df.groupby("D365 Warehouse Name"):
    if pd.isna(wh_name):
        continue

    safe_name = str(wh_name).replace("/", "_").replace("\\", "_")
    file_name = f"{safe_name}_Sales_{timestamp}.xlsx"
    file_path = os.path.join(OUTPUT_DIR, file_name)

    wh_df.to_excel(file_path, index=False)

    print(f"[SUCCESS] Created → {file_path}")

print("[DONE] Warehouse-wise 7 days merged Excel files created successfully")
