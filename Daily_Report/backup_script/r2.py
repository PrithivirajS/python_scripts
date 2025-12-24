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
    # Only required columns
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
# Step 4: Call D365 Warehouses API (Warehouses)
# =========================
def call_d365_warehouse_api(token):
    # Only required columns
    url = (
        "https://nanda-prod.operations.dynamics.com/"
        "data/Warehouses?$select=WarehouseId,WarehouseName,TransitWarehouseId,OperationalSiteId"
    )

    headers = {
        'Authorization': f'Bearer {token}',
        'Accept': 'application/json'
    }

    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.json()


# =========================
# Step 5: Save a D365 response (value[]) to Excel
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
# Step 6: VLOOKUP-style merge (CustAccount ↔ AccountNum)
# =========================
def merge_invoice_with_customer(df_invoice, df_customer, merged_file_path):
    if "CustAccount" not in df_invoice.columns:
        raise KeyError("Column 'CustAccount' not found in invoice data (PRO_CustInvoiceTransBi).")

    if "AccountNum" not in df_customer.columns:
        raise KeyError("Column 'AccountNum' not found in customer data (CustTableBiEntities).")

    cols_needed = ["AccountNum", "Channels", "StateName", "ChannelsName"]
    for col in cols_needed:
        if col not in df_customer.columns:
            raise KeyError(f"Column '{col}' not found in customer data (CustTableBiEntities).")

    df_customer_small = df_customer[cols_needed]

    # CustAccount (invoice) → AccountNum (customer)
    merged = pd.merge(
        df_invoice,
        df_customer_small,
        how="left",
        left_on="CustAccount",
        right_on="AccountNum",
        suffixes=("", "_Cust")
    )

    # If you don't need AccountNum after merge, uncomment:
    # merged.drop(columns=["AccountNum"], inplace=True)

    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Merged invoice + customer file saved as: {merged_file_path}")

    return merged


# =========================
# Step 7: VLOOKUP-style merge (InventLocationId ↔ WarehouseId)
# =========================
def merge_with_warehouse(df_in, df_warehouse, merged_file_path):
    if "InventLocationId" not in df_in.columns:
        raise KeyError("Column 'InventLocationId' not found in invoice/merged data.")

    required_wh_cols = [
        "WarehouseId",
        "WarehouseName",
        "TransitWarehouseId",
        "OperationalSiteId"
    ]

    for col in required_wh_cols:
        if col not in df_warehouse.columns:
            raise KeyError(f"Column '{col}' not found in warehouse data (Warehouses).")

    df_wh_small = df_warehouse[required_wh_cols]

    # InventLocationId (from first file) → WarehouseId (from third file)
    merged = pd.merge(
        df_in,
        df_wh_small,
        how="left",
        left_on="InventLocationId",
        right_on="WarehouseId",
        suffixes=("", "_Wh")
    )

    # If you don't want duplicate WarehouseId (because InventLocationId already holds it):
    # merged.drop(columns=["WarehouseId"], inplace=True)

    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Final merged file (with warehouse columns) saved as: {merged_file_path}")

    return merged


# =========================
# Main
# =========================
if __name__ == "__main__":
    try:
        # ===== Dates / Times =====
        # Current time (for filenames) - "today date & time"
        now_utc = datetime.utcnow()
        now_tag = now_utc.strftime('%Y%m%d_%H%M%S')  # e.g., 20251120_154530

        # Yesterday's date at 00:00:00 UTC (for InvoiceDate filter)
        yesterday_start_utc = (now_utc - timedelta(days=1)).replace(
            hour=0, minute=0, second=0, microsecond=0
        )
        date_str = yesterday_start_utc.strftime("%Y-%m-%dT%H:%M:%SZ")

        print(f"📅 Using invoice date filter (yesterday start UTC): {date_str}")
        print(f"📝 Files will be saved with current timestamp: {now_tag}")

        # 1) Get token
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # 2) Call invoice API (PRO_CustInvoiceTransBi)
        invoice_data = call_d365_invoice_api(access_token, date_str)
        print("✅ Invoice API response received.")

        # Build Excel file names with TODAY's date + time
        invoice_file_name = f"PRO_CustInvoiceTransBi_{now_tag}.xlsx"
        merged_cust_file_name = f"PRO_CustInvoiceTransBi_with_CustTable_{now_tag}.xlsx"
        final_merged_file_name = f"PRO_CustInvoiceTransBi_with_CustTable_Warehouses_{now_tag}.xlsx"

        # 3) Save invoice data to Excel (file 1)
        df_invoice = save_to_excel_from_odata(invoice_data, invoice_file_name)

        if df_invoice is None:
            print("ℹ️ No invoice data. Skipping customer & warehouse API and merge.")
        else:
            # 4) Call customer API (CustTableBiEntities)
            customer_data = call_d365_customer_api(access_token)
            print("✅ Customer API response received.")

            df_customer = pd.DataFrame(customer_data.get("value", []))

            # 5) Merge invoice + customer (VLOOKUP on CustAccount ↔ AccountNum)
            df_invoice_customer = merge_invoice_with_customer(
                df_invoice,
                df_customer,
                merged_cust_file_name
            )

            # 6) Call warehouses API (Warehouses)
            warehouse_data = call_d365_warehouse_api(access_token)
            print("✅ Warehouses API response received.")

            df_warehouse = pd.DataFrame(warehouse_data.get("value", []))

            # 7) Merge previous result with warehouse data
            merge_with_warehouse(df_invoice_customer, df_warehouse, final_merged_file_name)

    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
    except Exception as e:
        print("❌ Unexpected error:", e)
