import requests
import json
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


# Step 2: Use Bearer Token to Call D365 API
def call_d365_api(token, date_str):
    url = f"https://d365fo-qa.sandbox.operations.dynamics.com/data/CustSpecItems?$filter=PRO_CreatedDateTime gt {date_str}"

    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }

    response = requests.get(url, headers=headers)
    response.raise_for_status()

    return response.json()


if __name__ == "__main__":
    try:
        # Get yesterday's date at 00:00:00 UTC
        yesterday = (datetime.utcnow() - timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
        date_str = yesterday.strftime("%Y-%m-%dT%H:%M:%SZ")

        print(f"📅 Using date filter: {date_str}")

        # Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # Call API with yesterday's date
        data = call_d365_api(access_token, date_str)
        print("✅ API response received:")
        print(json.dumps(data, indent=2))

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
