import requests
import json
from datetime import datetime, timedelta
import pandas as pd  # pip install pandas openpyxl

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
    token_data = response.json()

    return token_data.get("access_token")


# Step 2: Use Bearer Token to Call D365 API
def call_d365_api(token, date_str):
    url = (
        "https://nanda-prod.operations.dynamics.com/"
        f"data/PRO_CustInvoiceTransBi?$filter=InvoiceDate gt {date_str}"
    )

    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }

    response = requests.get(url, headers=headers)
    response.raise_for_status()

    return response.json()


# Step 3: Save response to Excel
def save_to_excel(data, file_path):
    """
    Expects D365 OData style response:
    {
      "value": [
        {...row1...},
        {...row2...}
      ]
    }
    """
    records = data.get("value", [])

    if not records:
        print("ℹ️ No records found in response. Nothing to write to Excel.")
        return

    # Convert to DataFrame
    df = pd.DataFrame(records)

    # Write to Excel
    df.to_excel(file_path, index=False)
    print(f"✅ Data written to Excel file: {file_path}")


if __name__ == "__main__":
    try:
        # Get yesterday's date at 00:00:00 UTC
        yesterday = (datetime.utcnow() - timedelta(days=1)).replace(
            hour=0, minute=0, second=0, microsecond=0
        )
        date_str = yesterday.strftime("%Y-%m-%dT%H:%M:%SZ")

        print(f"📅 Using date filter: {date_str}")

        # Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # Call API with yesterday's date
        data = call_d365_api(access_token, date_str)
        print("✅ API response received.")

        # Build Excel file name with date (e.g., PRO_CustInvoiceTransBi_20251118.xlsx)
        file_name = f"PRO_CustInvoiceTransBi_{yesterday.strftime('%Y%m%d')}.xlsx"

        # Save to Excel in current directory
        save_to_excel(data, file_name)

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
    except Exception as e:
        print("❌ Unexpected error:", e)
