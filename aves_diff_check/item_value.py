import requests
import pandas as pd
from datetime import datetime, timedelta
import urllib3
import os

# ==========================
# CONFIG
# ==========================

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

yesterday = (datetime.now() - timedelta(days=1)).strftime("%d-%b-%Y")

SALES_URL = "https://quickcheck.nandagroup.in:8086/middlewarepms/middleware/rest/billingLine/getSalesRegisterReport/"

SALES_PARAMS = {
    "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,614,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,1232,1233,1192,0",
    "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
    "reportType": "SalesRegisterReport",
    "startDate": yesterday,
    "endDate": yesterday,
}

TENANT_ID = "2abe1d88-c621-4034-be6a-59e929786544"
CLIENT_ID = "c73125a6-fd33-4418-b07c-a4467ebe4ec2"
CLIENT_SECRET = "wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4"  # keep safe
RESOURCE = "https://nanda-prod.operations.dynamics.com"
TOKEN_URL = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/token"

D365_BASE_URL = "https://nanda-prod.operations.dynamics.com"
ITEM_MASTER_URL = f"{D365_BASE_URL}/data/ItemMasterDatas"
# WAREHOUSE_URL = f"{D365_BASE_URL}/data/Warehouses"

AVES_ITEM_MASTER_FILE = "Aves_item_master.xlsx"   # same folder as script

# ==========================
# HELPERS
# ==========================

def json_to_dataframe(data):
    if isinstance(data, list):
        return pd.json_normalize(data)
    if isinstance(data, dict):
        if "value" in data and isinstance(data["value"], list):
            return pd.json_normalize(data["value"])
        for k, v in data.items():
            if isinstance(v, list):
                return pd.json_normalize(v)
        return pd.json_normalize(data)
    return pd.DataFrame(data)

def get_d365_token():
    data = {
        "grant_type": "client_credentials",
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "resource": RESOURCE,
    }
    resp = requests.post(TOKEN_URL, data=data, timeout=60)
    resp.raise_for_status()
    token_json = resp.json()
    access_token = token_json.get("access_token")
    if not access_token:
        raise RuntimeError("No access_token found in token response")
    return access_token

# ==========================
# 1) SALES REGISTER API
# ==========================

print(f"📅 Fetching Sales Register report for date: {yesterday}")

try:
    sales_resp = requests.get(SALES_URL, params=SALES_PARAMS, verify=False, timeout=120)
    sales_resp.raise_for_status()
    sales_data = sales_resp.json()
    print("✅ Sales API Data Received Successfully")
except Exception as e:
    print("❌ Sales API Error:", str(e))
    raise SystemExit(e)

df_sales = json_to_dataframe(sales_data)
df_sales.replace("", pd.NA, inplace=True)
df_sales.dropna(axis=1, how="all", inplace=True)

print("✅ Sales Data - Columns After Cleanup:")
print(df_sales.columns.tolist())

# ==========================
# 2) GET D365 TOKEN
# ==========================

print("🔑 Getting D365 OAuth token...")
try:
    token = get_d365_token()
    print("✅ Token Retrieved Successfully")
except Exception as e:
    print("❌ Token Error:", str(e))
    raise SystemExit(e)

headers = {"Authorization": f"Bearer {token}"}

# ==========================
# 3) D365 ITEM MASTER DATA
# ==========================

print("📦 Fetching D365 ItemMasterDatas...")
try:
    item_resp = requests.get(ITEM_MASTER_URL, headers=headers, timeout=120)
    item_resp.raise_for_status()
    item_data = item_resp.json()
    print("✅ D365 ItemMasterDatas Retrieved")
except Exception as e:
    print("❌ D365 ItemMasterDatas Error:", str(e))
    raise SystemExit(e)

df_item_raw = json_to_dataframe(item_data)

item_cols = ["ItemId", "ItemGroupName", "ItemName", "Warehouse"]
existing_item_cols = [c for c in item_cols if c in df_item_raw.columns]
df_item_master = df_item_raw[existing_item_cols].copy()

print("✅ D365 Item Master - Columns Used:")
print(df_item_master.columns.tolist())

# ==========================
# # 4) D365 WAREHOUSE DATA
# # ==========================

# print("🏬 Fetching D365 Warehouses...")
# try:
#     wh_resp = requests.get(WAREHOUSE_URL, headers=headers, timeout=120)
#     wh_resp.raise_for_status()
#     wh_data = wh_resp.json()
#     print("✅ D365 Warehouses Retrieved")
# except Exception as e:
#     print("❌ D365 Warehouses Error:", str(e))
#     raise SystemExit(e)

# df_wh_raw = json_to_dataframe(wh_data)

# wh_cols = ["WarehouseId", "OperationalSiteId", "WarehouseName"]
# existing_wh_cols = [c for c in wh_cols if c in df_wh_raw.columns]
# df_warehouse = df_wh_raw[existing_wh_cols].copy()

# print("✅ D365 Warehouse Data - Columns Used:")
# print(df_warehouse.columns.tolist())

# ==========================
# 4.5) AVES ITEM MASTER VLOOKUP (itemId -> aves_id -> dy_code -> ItemName)
# ==========================

print("🔍 Enriching Sales data using Aves_item_master (aves_id -> dy_code) and D365_item_master (dy_code -> ItemName)...")

df_aves = None
if os.path.exists(AVES_ITEM_MASTER_FILE):
    try:
        # Default sheet (item master)
        df_aves = pd.read_excel(AVES_ITEM_MASTER_FILE)
        df_aves.columns = df_aves.columns.str.strip()
        print(f"✅ Loaded {AVES_ITEM_MASTER_FILE} (default sheet) with columns: {df_aves.columns.tolist()}")
    except Exception as e:
        print(f"❌ Error reading {AVES_ITEM_MASTER_FILE}: {e}")
else:
    print(f"⚠️ Aves item master file not found: {AVES_ITEM_MASTER_FILE}")

# --- Step 1: itemId (Sales) -> aves_id (Aves) to fetch dy_code ---

if df_aves is not None and "itemId" in df_sales.columns:
    required_aves_cols = {"aves_id", "dy_code"}
    if required_aves_cols.issubset(df_aves.columns):

        df_sales["itemId"] = df_sales["itemId"].astype("string").str.strip()
        df_aves["aves_id"] = df_aves["aves_id"].astype("string").str.strip()
        df_aves["dy_code"] = df_aves["dy_code"].astype("string").str.strip()

        dy_null_before = df_sales.get("dy_code", pd.Series([pd.NA] * len(df_sales))).isna().sum()

        df_sales = df_sales.merge(
            df_aves[["aves_id", "dy_code"]],
            how="left",
            left_on="itemId",
            right_on="aves_id"
        )

        df_sales.drop(columns=["aves_id"], inplace=True, errors="ignore")

        dy_null_after = df_sales["dy_code"].isna().sum()
        print("✅ dy_code added to Sales_Register from Aves_item_master (itemId -> aves_id)")
        print(f"   dy_code nulls before merge: {dy_null_before}")
        print(f"   dy_code nulls after merge:  {dy_null_after}")
    else:
        print(f"⚠️ Aves_item_master missing required columns: {required_aves_cols}")
else:
    if "itemId" not in df_sales.columns:
        print("⚠️ Sales data does not contain 'itemId' column. Cannot map to Aves 'aves_id'.")

# --- Step 2: dy_code (Sales) -> ItemId (D365) to fetch ItemName ---

if "dy_code" in df_sales.columns and {"ItemId", "ItemName"}.issubset(df_item_master.columns):
    df_item_key = df_item_master[["ItemId", "ItemName"]].copy()
    df_item_key["ItemId"] = df_item_key["ItemId"].astype("string").str.strip()
    df_sales["dy_code"] = df_sales["dy_code"].astype("string").str.strip()

    itemname_null_before = df_sales.get("ItemName", pd.Series([pd.NA] * len(df_sales))).isna().sum()

    df_sales = df_sales.merge(
        df_item_key,
        how="left",
        left_on="dy_code",
        right_on="ItemId",
        suffixes=("", "_fromD365")
    )

    itemname_null_after = df_sales["ItemName"].isna().sum()
    print("✅ ItemName added to Sales_Register from D365_item_master (dy_code -> ItemId)")
    print(f"   ItemName nulls before merge: {itemname_null_before}")
    print(f"   ItemName nulls after merge:  {itemname_null_after}")
else:
    print("⚠️ Missing columns for D365 VLOOKUP (need dy_code in Sales, ItemId & ItemName in D365_item_master)")

# ==========================
# 4.6) WAREHOUSE_NAME SHEET VLOOKUP (outletCode -> Outletid)
# ==========================

print("🏷️ Enriching Sales data using 'Warehouse_name' sheet (outletCode -> Outletid)...")

if os.path.exists(AVES_ITEM_MASTER_FILE) and "outletCode" in df_sales.columns:
    try:
        df_wh_map = pd.read_excel(AVES_ITEM_MASTER_FILE, sheet_name="Warehouse_name")
        df_wh_map.columns = df_wh_map.columns.str.strip()
        print(f"✅ Loaded sheet 'Warehouse_name' with columns: {df_wh_map.columns.tolist()}")

        required_wh_cols = {"Outletid", "Outletid Name", "D365 Warehouse Code", "D365 Warehouse Name"}
        if required_wh_cols.issubset(df_wh_map.columns):

            df_sales["outletCode"] = df_sales["outletCode"].astype("string").str.strip()
            df_wh_map["Outletid"] = df_wh_map["Outletid"].astype("string").str.strip()

            before_outlet_match_nulls = df_sales["outletCode"].isna().sum()

            df_sales = df_sales.merge(
                df_wh_map[["Outletid", "Outletid Name", "D365 Warehouse Code", "D365 Warehouse Name"]],
                how="left",
                left_on="outletCode",
                right_on="Outletid"
            )

            # Optional: drop Outletid (we already have outletCode)
            df_sales.drop(columns=["Outletid"], inplace=True, errors="ignore")

            print("✅ Added warehouse info to Sales_Register from Warehouse_name sheet")
            print(f"   outletCode nulls before merge: {before_outlet_match_nulls}")
            print(f"   'Outletid Name' nulls after merge: {df_sales['Outletid Name'].isna().sum()}")
        else:
            print(f"⚠️ 'Warehouse_name' sheet missing required columns: {required_wh_cols}")
    except Exception as e:
        print(f"❌ Error processing 'Warehouse_name' sheet: {e}")
else:
    if "outletCode" not in df_sales.columns:
        print("⚠️ Sales data does not contain 'outletCode' column. Cannot map to 'Outletid'.")
    else:
        print(f"⚠️ File {AVES_ITEM_MASTER_FILE} not found for Warehouse_name mapping.")

# ==========================
# 5) SAVE ALL TO SAME EXCEL
# ==========================

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = f"Sales_Register_and_D365_{timestamp}.xlsx"

with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
    df_sales.to_excel(writer, sheet_name="Sales_Register", index=False)
    df_item_master.to_excel(writer, sheet_name="D365_item_master", index=False)
    # df_warehouse.to_excel(writer, sheet_name="D365_warehouse_data", index=False)

print("✅ Excel File Created Successfully:", output_file)
