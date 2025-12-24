import requests
import json
from datetime import datetime, timedelta
import pandas as pd  # pip install pandas openpyxl

# =========================
# Step 1: Generate Bearer Token
# =========================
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


# =========================
# Step 2: Call D365 Invoice API (PRO_CustInvoiceTransBi)
# =========================
def call_d365_invoice_api(token, date_str):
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


# =========================
# Step 3: Call D365 Customer API (CustTableBiEntities)
# =========================
def call_d365_customer_api(token):
    # Add $select to limit to required columns (if names differ, adjust here)
    url = (
        "https://nanda-prod.operations.dynamics.com/"
        "data/CustTableBiEntities?$select=AccountNum,Channels,StateName,ChannelsName"
    )

    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }

    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()


# =========================
# Step 4: Save a D365 response (value[]) to Excel
# =========================
def save_to_excel_from_odata(data, file_path):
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
        print(f"ℹ️ No records found in response. Nothing to write to {file_path}.")
        return None

    df = pd.DataFrame(records)
    df.to_excel(file_path, index=False)
    print(f"✅ Data written to Excel file: {file_path}")
    return df


# =========================
# Step 5: VLOOKUP-style merge (CustAccount ↔ AccountNum)
# =========================
def merge_invoice_with_customer(df_invoice, df_customer, merged_file_path):
    # Basic checks
    if "CustAccount" not in df_invoice.columns:
        raise KeyError("Column 'CustAccount' not found in invoice data (PRO_CustInvoiceTransBi).")

    if "AccountNum" not in df_customer.columns:
        raise KeyError("Column 'AccountNum' not found in customer data (CustTableBiEntities).")

    # We only need these columns from customer file for VLOOKUP-style join
    cols_needed = ["AccountNum", "Channels", "StateName", "ChannelsName"]
    for col in cols_needed:
        if col not in df_customer.columns:
            raise KeyError(f"Column '{col}' not found in customer data (CustTableBiEntities).")

    df_customer_small = df_customer[cols_needed]

    # VLOOKUP equivalent:
    # Excel: VLOOKUP(CustAccount, CustTable[AccountNum:ChannelsName], ...)
    # Pandas: merge on CustAccount (left) ~ AccountNum (right)
    merged = pd.merge(
        df_invoice,
        df_customer_small,
        how="left",
        left_on="CustAccount",
        right_on="AccountNum",
        suffixes=("", "_Cust")
    )

    # If you don’t want duplicate AccountNum column (since CustAccount is already there):
    # You can drop it after merge if not needed
    # merged.drop(columns=["AccountNum"], inplace=True)

    # Save merged result
    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Merged file (with Channels / StateName / ChannelsName) saved as: {merged_file_path}")

    return merged


# =========================
# Main
# =========================
if __name__ == "__main__":
    try:
        # Get yesterday's date at 00:00:00 UTC
        yesterday = (datetime.utcnow() - timedelta(days=1)).replace(
            hour=0, minute=0, second=0, microsecond=0
        )
        date_str = yesterday.strftime("%Y-%m-%dT%H:%M:%SZ")

        print(f"📅 Using date filter: {date_str}")

        # 1) Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # 2) Call invoice API (PRO_CustInvoiceTransBi)
        invoice_data = call_d365_invoice_api(access_token, date_str)
        print("✅ Invoice API response received.")

        # Build Excel file names with date
        date_tag = yesterday.strftime('%Y%m%d')
        invoice_file_name = f"PRO_CustInvoiceTransBi_{date_tag}.xlsx"
        merged_file_name = f"PRO_CustInvoiceTransBi_with_CustTable_{date_tag}.xlsx"

        # 3) Save invoice data to Excel (file 1)
        df_invoice = save_to_excel_from_odata(invoice_data, invoice_file_name)

        if df_invoice is None:
            print("ℹ️ No invoice data. Skipping customer API and merge.")
        else:
            # 4) Call customer API (CustTableBiEntities) using SAME token
            customer_data = call_d365_customer_api(access_token)
            print("✅ Customer API response received.")

            # 5) Convert customer data to DataFrame (no need to write separate file unless you want to)
            df_customer = pd.DataFrame(customer_data.get("value", []))

            # OPTIONAL: if you also want a separate raw CustTable file:
            # cust_file_name = f"CustTableBiEntities_{date_tag}.xlsx"
            # df_customer.to_excel(cust_file_name, index=False)
            # print(f"✅ Customer raw data written to: {cust_file_name}")

            # 6) Do VLOOKUP-style merge and create NEW file
            merge_invoice_with_customer(df_invoice, df_customer, merged_file_name)

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
    except Exception as e:
        print("❌ Unexpected error:", e)
