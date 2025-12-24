import requests
import pandas as pd
from datetime import datetime, timedelta, timezone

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


# Step 2: Use Bearer Token to Call D365 API
def call_d365_api(token, date_str):
    url = f"https://d365fo-qa.sandbox.operations.dynamics.com/data/CustSpecItems?$filter=PRO_CreatedDateTime ge {date_str}"
    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()


if __name__ == "__main__":
    try:
        # IST timezone offset
        ist_offset = timedelta(hours=5, minutes=30)

        # Today's date in IST at 00:00
        now_utc = datetime.utcnow()
        today_ist = (now_utc + ist_offset).replace(hour=0, minute=0, second=0, microsecond=0)
        # Convert back to UTC string for API (D365 expects UTC)
        date_filter_utc = (today_ist - ist_offset).strftime("%Y-%m-%dT%H:%M:%SZ")
        print(f"📅 Fetching data from IST today 00:00 → API UTC filter: {date_filter_utc}")

        # Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # Call API
        data = call_d365_api(access_token, date_filter_utc)

        # Extract 'value' array
        records = data.get("value", [])

        if records:
            # Filter only required fields
            fields = [
                "Customer","ItemId","InventSiteId","InventLocationId","ValidFrom","ValidTo",
                "Description","ValidFromDate","UnitOfMeasureSymbol","PRO_CreatedDateTime",
                "Category","SalesPrice","ItemGroupId","ValidToDate"
            ]
            filtered_records = [{k: r.get(k) for k in fields} for r in records]

            # Convert to DataFrame
            df = pd.DataFrame(filtered_records)

            # Excel filename with current IST datetime
            run_time_ist = (datetime.utcnow() + ist_offset).strftime("%Y-%m-%d_%H-%M-%S")
            excel_filename = f"CustSpecItems_{run_time_ist}.xlsx"

            # Save to Excel
            df.to_excel(excel_filename, index=False)
            print(f"✅ Data exported to Excel: {excel_filename}")

        else:
            print("⚠️ No records found for today (IST).")

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
