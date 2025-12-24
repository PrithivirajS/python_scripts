import requests
import pandas as pd
from datetime import datetime

# ===============================
# Step 1: Generate Bearer Token
# ===============================
def get_access_token():
    url = "https://login.microsoftonline.com/2abe1d88-c621-4034-be6a-59e929786544/oauth2/token"

    payload = {
        'grant_type': 'client_credentials',
        'client_id': 'c73125a6-fd33-4418-b07c-a4467ebe4ec2',
        'client_secret': 'wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4',
        'resource': 'https://nanda-prod.operations.dynamics.com'
    }

    response = requests.post(url, data=payload)
    response.raise_for_status()
    token_data = response.json()
    return token_data.get("access_token")


# ===============================
# Step 2: Call D365 API with pagination
# ===============================
def call_d365_api(token, batch_size=10000):
    all_records = []
    skip = 0

    while True:
        url = (
            f"https://nanda-prod.operations.dynamics.com/data/OnhandDatas"
            f"?$select=AvailPhysical,InventLocationId,InventBatchId,InventSiteId,ItemId"
            f"&$filter=InventSiteId eq 'RET-BLR' and AvailPhysical gt 0.1"
            f"&$skip={skip}&$top={batch_size}"
        )

        headers = {
            'Authorization': f'Bearer {token}',
            'Accept': 'application/json'
        }

        response = requests.get(url, headers=headers)
        response.raise_for_status()
        data = response.json()

        records = data.get("value", [])
        if not records:
            break
        all_records.extend(records)

        print(f"✅ Retrieved {len(records)} records (skip={skip})")
        skip += batch_size

    return all_records


# ===============================
# Step 3: Save response to Excel
# ===============================
def save_to_excel(records):
    if not records:
        print("⚠ No records found to save")
        return

    df = pd.DataFrame(records)

    # Remove @odata.etag if present
    if "@odata.etag" in df.columns:
        df.drop(columns=["@odata.etag"], inplace=True)

    # Format AvailPhysical: 2 decimals only if decimal exists
    if "AvailPhysical" in df.columns:
        df["AvailPhysical"] = df["AvailPhysical"].apply(
            lambda x: f"{x:.2f}".rstrip('0').rstrip('.') if pd.notnull(x) else x
        )

    # Create timestamp for filename
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"D365_Onhand_{timestamp}.xlsx"

    df.to_excel(filename, index=False, sheet_name="OnhandData")

    print(f"✅ Saved {len(df)} records to {filename}")


# ===============================
# Main Execution
# ===============================
if __name__ == "__main__":
    token = get_access_token()
    if token:
        records = call_d365_api(token)
        save_to_excel(records)
