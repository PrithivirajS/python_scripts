import requests
import pandas as pd
from datetime import datetime, timedelta
import urllib3

# ==========================
# CONFIG
# ==========================

# Disable SSL warnings for your internal API (because verify=False is used there)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ---- Dates ----
yesterday = (datetime.now() - timedelta(days=1)).strftime("%d-%b-%Y")

# ---- Sales Register API ----
SALES_URL = "https://quickcheck.nandagroup.in:8086/middlewarepms/middleware/rest/billingLine/getSalesRegisterReport/"

SALES_PARAMS = {
    "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,614,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,1232,1233,1192,0",
    "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
    "reportType": "SalesRegisterReport",
    "startDate": yesterday,
    "endDate": yesterday,
}

# ---- Azure AD OAuth2 (Token) ----
TENANT_ID = "2abe1d88-c621-4034-be6a-59e929786544"
CLIENT_ID = "c73125a6-fd33-4418-b07c-a4467ebe4ec2"
CLIENT_SECRET = "wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4"  # <<< PUT REAL SECRET HERE (DO NOT COMMIT TO GIT)
RESOURCE = "https://nanda-prod.operations.dynamics.com"

TOKEN_URL = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/token"

# ---- D365 API URLs ----
D365_BASE_URL = "https://nanda-prod.operations.dynamics.com"
ITEM_MASTER_URL = f"{D365_BASE_URL}/data/ItemMasterDatas"
WAREHOUSE_URL = f"{D365_BASE_URL}/data/Warehouses"

# ==========================
# HELPER FUNCTIONS
# ==========================

def json_to_dataframe(data):
    """Flatten JSON into a column-wise pandas DataFrame."""
    if isinstance(data, list):
        return pd.json_normalize(data)

    if isinstance(data, dict):
        # Common OData style: { "value": [ {...}, {...} ] }
        if "value" in data and isinstance(data["value"], list):
            return pd.json_normalize(data["value"])
        # If any key contains a list of records
        for key, value in data.items():
            if isinstance(value, list):
                return pd.json_normalize(value)
        # Fallback: single row
        return pd.json_normalize(data)

    # Last-resort fallback
    return pd.DataFrame(data)


def get_d365_token():
    """Get OAuth2 token from Azure AD using client_credentials."""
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

# Remove completely empty columns
df_sales.replace("", pd.NA, inplace=True)        # Treat empty strings as NA
df_sales.dropna(axis=1, how="all", inplace=True) # Drop columns where ALL values are NA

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

headers = {
    "Authorization": f"Bearer {token}"
}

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

# Keep only required columns
item_cols = ["ItemId", "ItemGroupName", "ItemName", "Warehouse"]
existing_item_cols = [c for c in item_cols if c in df_item_raw.columns]
df_item_master = df_item_raw[existing_item_cols].copy()

print("✅ D365 Item Master - Columns Used:")
print(df_item_master.columns.tolist())

# ==========================
# 4) D365 WAREHOUSE DATA
# ==========================

print("🏬 Fetching D365 Warehouses...")
try:
    wh_resp = requests.get(WAREHOUSE_URL, headers=headers, timeout=120)
    wh_resp.raise_for_status()
    wh_data = wh_resp.json()
    print("✅ D365 Warehouses Retrieved")
except Exception as e:
    print("❌ D365 Warehouses Error:", str(e))
    raise SystemExit(e)

df_wh_raw = json_to_dataframe(wh_data)

# Keep only required columns
wh_cols = ["WarehouseId", "OperationalSiteId", "WarehouseName"]
existing_wh_cols = [c for c in wh_cols if c in df_wh_raw.columns]
df_warehouse = df_wh_raw[existing_wh_cols].copy()

print("✅ D365 Warehouse Data - Columns Used:")
print(df_warehouse.columns.tolist())

# ==========================
# 5) SAVE ALL TO SAME EXCEL (MULTI-SHEET)
# ==========================

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = f"Sales_Register_and_D365_{timestamp}.xlsx"

with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
    df_sales.to_excel(writer, sheet_name="Sales_Register", index=False)
    df_item_master.to_excel(writer, sheet_name="D365_item_master", index=False)
    df_warehouse.to_excel(writer, sheet_name="D365_warehouse_data", index=False)

print("✅ Excel File Created Successfully:", output_file)
