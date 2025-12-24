import requests
import math
import pandas as pd
from datetime import datetime
from openpyxl import Workbook

# Step 1: Generate Bearer Token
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
    return response.json().get("access_token")


# Step 2: Call D365 API with pagination
def call_d365_api(token, batch_size=10000):
    all_records = []
    skip = 0
    while True:
        url = (
            f"https://nanda-prod.operations.dynamics.com/data/OnhandDatas"
            f"?$select=AvailPhysical,InventLocationId,InventBatchId,InventSiteId,ItemId"
            f"&$filter=(InventSiteId eq 'RET-BLR' or InventSiteId eq 'HYD-HUB') and AvailPhysical gt 0.01"
            f"&$skip={skip}&$top={batch_size}"
        )
        headers = {'Authorization': f'Bearer {token}', 'Accept': 'application/json'}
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


# Step 3: Save to Excel with unique_id and System_Qty
def save_to_excel(records):
    if not records:
        print("⚠ No records found to save")
        return

    df = pd.DataFrame(records)

    # Remove @odata.etag if present
    if "@odata.etag" in df.columns:
        df.drop(columns=["@odata.etag"], inplace=True)

    # --- Apply transformations ---
    df["System_Qty"] = df["AvailPhysical"].apply(lambda x: math.trunc(x * 100) / 100)

    # 2️⃣ Compute unique_id (InventLocationId-ItemId-InventBatchId)
    df["unique_id"] = df.apply(
    lambda row: f"{row['InventLocationId']}_{row['ItemId']}_{row['InventBatchId']}", axis=1
    )

    # Reorder columns: unique_id before System_Qty
    cols = list(df.columns)
    if "unique_id" in cols and "System_Qty" in cols:
        cols.remove("unique_id")
        cols.remove("System_Qty")
        cols.extend(["unique_id", "System_Qty"])
        df = df[cols]

    # Create timestamp for filename
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"D365_Onhand_{timestamp}.xlsx"

    # Write to Excel (values only)
    wb = Workbook()
    ws = wb.active
    ws.title = "OnhandData"

    # Write headers
    for col_num, header in enumerate(df.columns, 1):
        ws.cell(row=1, column=col_num, value=header)

    # Write data
    for row_num, record in enumerate(df.to_dict(orient='records'), 2):
        for col_num, header in enumerate(df.columns, 1):
            ws.cell(row=row_num, column=col_num, value=record[header])

    wb.save(filename)
    print(f"✅ Excel saved as {filename} with 'unique_id' and 'System_Qty' values.")


if __name__ == "__main__":
    token = get_access_token()
    if token:
        records = call_d365_api(token)
        save_to_excel(records)
