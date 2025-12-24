import requests
import pandas as pd
from datetime import datetime, timedelta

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


# Step 2: Call D365 API for Transfer Orders with date filter
def call_d365_transfer_orders(token, start_date_utc, end_date_utc):
    url = (
        "https://d365fo-qa.sandbox.operations.dynamics.com/data/"
        "TransferOrderHeaders?"
        "$select=TransferOrderNumber,ShippingWarehouseId,ReceivingWarehouseId,"
        "TransferOrderStatus,RequestedShippingDate&"
        f"$filter=TransferOrderStatus eq Microsoft.Dynamics.DataEntities.InventTransferStatus'Created' "
        f"and RequestedShippingDate ge {start_date_utc} and RequestedShippingDate lt {end_date_utc}"
    )

    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }

    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()


if __name__ == "__main__":
    try:
        # Get IST offset
        ist_offset = timedelta(hours=5, minutes=30)
        now_utc = datetime.utcnow()

        # Yesterday 00:00 IST
        yesterday_ist = (now_utc + ist_offset).replace(hour=0, minute=0, second=0, microsecond=0) - timedelta(days=1)
        today_ist = yesterday_ist + timedelta(days=1)

        # Convert to UTC
        start_date_utc = (yesterday_ist - ist_offset).strftime("%Y-%m-%dT%H:%M:%SZ")
        end_date_utc = (today_ist - ist_offset).strftime("%Y-%m-%dT%H:%M:%SZ")

        print(f"📅 Filtering RequestedShippingDate between {start_date_utc} and {end_date_utc}")

        # Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # Call API
        data = call_d365_transfer_orders(access_token, start_date_utc, end_date_utc)

        # Extract records
        records = data.get("value", [])

        if records:
            # Fields we want
            fields = [
                "TransferOrderNumber",
                "ShippingWarehouseId",
                "ReceivingWarehouseId",
                "TransferOrderStatus",
                "RequestedShippingDate"
            ]

            # Filter records
            filtered_records = [{k: r.get(k) for k in fields} for r in records]

            # Convert to DataFrame
            df = pd.DataFrame(filtered_records)

            # Excel filename with IST timestamp
            run_time_ist = (datetime.utcnow() + ist_offset).strftime("%Y-%m-%d_%H-%M-%S")
            excel_filename = f"TransferOrders_{run_time_ist}.xlsx"

            # Save Excel
            df.to_excel(excel_filename, index=False)
            print(f"✅ Transfer Orders exported to Excel: {excel_filename}")

        else:
            print("⚠️ No transfer orders found with status 'Created' in last 1 day.")

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
