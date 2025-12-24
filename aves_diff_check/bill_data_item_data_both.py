import os
import requests
import pandas as pd
from datetime import datetime

# ==========================
# Common API URL
# ==========================
url = "https://quickcheck.nandagroup.in:8086/middlewarepms/middleware/rest/billingLine/getSalesRegisterReport/"

# ==========================
# Two different curl parameter sets
# ==========================
api_calls = [
    {
        "name": "Set1_02Dec2025",
        "params": {
            "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,614,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,0",
            "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
            "reportType": "SalesRegisterReport",
            "startDate": "02-Dec-2025",
            "endDate": "02-Dec-2025",
        },
    },
    {
        "name": "Set2_07Dec2025",
        "params": {
            "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,1232,1233",
            "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
            "reportType": "SalesRegisterReport",
            "startDate": "07-Dec-2025",
            "endDate": "07-Dec-2025",
        },
    },
]

# ==========================
# Helper: find row-level list from JSON
# ==========================
def find_rows(obj):
    if isinstance(obj, list):
        return obj
    if isinstance(obj, dict):
        for key, value in obj.items():
            if isinstance(value, list) and value and isinstance(value[0], dict):
                print(f"ℹ Using key '{key}' as rows")
                return value
            if isinstance(value, dict):
                nested = find_rows(value)
                if nested is not None:
                    return nested
    return None

# ==========================
# Load item_master.xlsx once
# ==========================
item_master_file = "item_master.xlsx"

if not os.path.exists(item_master_file):
    print(f"❌ '{item_master_file}' not found in current folder: {os.getcwd()}")
    raise SystemExit()

item_df = pd.read_excel(item_master_file)

# Expecting columns: Aves_id, Aves_code, Dy_code, ItemName
required_cols = ["Aves_id", "Aves_code", "Dy_code", "ItemName"]
missing = [c for c in required_cols if c not in item_df.columns]
if missing:
    print(f"❌ Missing columns in item_master file: {missing}")
    raise SystemExit()

# Ensure join key type
item_df["Aves_id"] = item_df["Aves_id"].astype(str)

# ==========================
# Process each API call
# ==========================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

for call in api_calls:
    name = call["name"]
    params = call["params"]

    print(f"\n==============================")
    print(f"▶ Processing API call: {name}")
    print(f"==============================")

    # -------- Call API --------
    try:
        response = requests.get(url, params=params, verify=False, timeout=120)
        response.raise_for_status()
        data = response.json()
        print("✅ API Data Received")
    except Exception as e:
        print(f"❌ API Error for {name}:", e)
        continue  # go to next call

    # -------- Extract rows --------
    rows = find_rows(data)
    if rows is None:
        print(f"❌ Could not detect row data inside JSON for {name}.")
        continue

    # -------- Convert to DataFrame --------
    df = pd.json_normalize(rows)

    if "itemId" not in df.columns:
        print(f"❌ 'itemId' column not found in API data for {name}.")
        print("Available columns:", df.columns.tolist())
        continue

    # -------- VLOOKUP-style merge (itemId ↔ Aves_id) --------
    df["itemId"] = df["itemId"].astype(str)

    df = df.merge(
        item_df[required_cols],
        how="left",
        left_on="itemId",
        right_on="Aves_id"
    )

    # If you don't want Aves_id in final output, uncomment:
    # df.drop(columns=["Aves_id"], inplace=True)

    # -------- Remove completely empty columns --------
    df.dropna(axis=1, how="all", inplace=True)

    print(f"✅ Final Columns for {name}:")
    print(df.columns.tolist())

    # -------- Save to Excel (separate file per curl) --------
    start_date_clean = params.get("startDate", "").replace("-", "")
    output_file = f"Sales_Register_Report_{name}_{start_date_clean}_{timestamp}.xlsx"

    df.to_excel(output_file, index=False)
    print(f"✅ Excel created for {name}: {output_file}")

print("\n🎉 All API calls processed.")
