import requests
import json
import pandas as pd
from datetime import datetime

# Step 1: Generate Bearer Token
def get_access_token():
    url = "https://login.microsoftonline.com/2abe1d88-c621-4034-be6a-59e929786544/oauth2/token"

    payload = {
        'grant_type': 'client_credentials',
        'client_id': 'c73125a6-fd33-4418-b07c-a4467ebe4ec2',
        'client_secret': 'wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4',
        'resource': 'https://d365fo-qa.sandbox.operations.dynamics.com'
    }

    response = requests.post(url, data=payload)
    response.raise_for_status()
    token_data = response.json()
    return token_data.get("access_token")

# Step 2: Call D365 API
def call_d365_api(token):
    url = (
        "https://nanda-prod.operations.dynamics.com/data/OnhandDatas"
        "?$select=AvailPhysical,InventLocationId,InventBatchId,InventSiteId,ItemId"
        "&$filter=InventSiteId eq 'RET-BLR' and AvailPhysical gt 0.1"
    )

    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }

    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()

# Step 3: Save response to Excel
def save_to_excel(data):
    if "value" not in data:
        print("No 'value' key found in response")
        return

    df = pd.DataFrame(data["value"])

    # Create timestamp for filename
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"D365_Onhand_{timestamp}.xlsx"

    df.to_excel(filename, index=False)
    print(f"✅ Data saved to {filename}")

if __name__ == "__main__":
    token = get_access_token()
    if token:
        data = call_d365_api(token)
        save_to_excel(data)
