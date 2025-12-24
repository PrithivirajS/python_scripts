import requests
import pandas as pd
from datetime import datetime, timedelta

# ==========================
# GET YESTERDAY DATE
# ==========================
yesterday = (datetime.now() - timedelta(days=1)).strftime("%d-%b-%Y")

# ==========================
# API URL
# ==========================
url = "https://quickcheck.nandagroup.in:8086/middlewarepms/middleware/rest/billingLine/getSalesRegisterReport/"

params = {
    "unitMappingIds": "334,335,354,356,360,522,530,563,603,604,607,614,623,624,631,665,666,708,721,727,756,797,808,844,867,882,961,988,1020,1052,1076,1087,1100,1172,1174,1178,1181,1185,1187,1196,1204,1224,1225,1228,1229,1230,1231,1234,0",
    "categoryIds": "139,151,188,128,189,180,194,149,190,138,174,135,153,207,150,185,181,178,186,187,0",
    "reportType": "SalesRegisterReport",
    "startDate": yesterday,
    "endDate": yesterday
}

print(f"📅 Fetching report for date: {yesterday}")

# ==========================
# API Call
# ==========================
try:
    response = requests.get(url, params=params, verify=False, timeout=120)
    response.raise_for_status()
    data = response.json()
    print("✅ API Data Received Successfully")

except Exception as e:
    print("❌ API Error:", str(e))
    raise SystemExit(e)

# ==========================
# JSON → COLUMN-WISE DATAFRAME
# ==========================
# We will flatten JSON safely using json_normalize

def json_to_dataframe(data):
    # Case 1: API returns a list of objects
    if isinstance(data, list):
        return pd.json_normalize(data)

    # Case 2: API returns a dict
    if isinstance(data, dict):
        # If any key contains a list of records, use that
        for key, value in data.items():
            if isinstance(value, list):
                # Flatten nested objects inside that list
                df = pd.json_normalize(value)
                # Optional: keep the top-level key as a prefix if needed
                return df
        # Fallback: flatten the whole dict as one row
        return pd.json_normalize(data)

    # Unknown structure → just build DataFrame directly
    return pd.DataFrame(data)

df = json_to_dataframe(data)

print("✅ Columns in DataFrame:")
print(df.columns.tolist())

# ==========================
# Save to Excel with Timestamp
# ==========================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = f"Sales_Register_Report_{timestamp}.xlsx"

df.to_excel(output_file, index=False)

print("✅ Excel File Created Successfully:", output_file)
