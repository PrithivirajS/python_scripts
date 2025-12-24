import requests
import json
from datetime import datetime, timedelta, timezone
import pandas as pd  # pip install pandas openpyxl
import os
import shutil

# =========================
# CONFIG – FILL THESE
# =========================
TENANT_ID = "2abe1d88-c621-4034-be6a-59e929786544"  # your real tenant ID
CLIENT_ID = "c73125a6-fd33-4418-b07c-a4467ebe4ec2"  # app registration (client) ID
CLIENT_SECRET = "wRz8Q~bbEDYZjCaUCFkzX7Q007DVXocHjb3L6ab4"  # your client secret
RESOURCE = "https://nanda-prod.operations.dynamics.com"
BASE_URL = "https://nanda-prod.operations.dynamics.com/"


# =========================
# Step 1: Generate Bearer Token
# =========================
def get_access_token():
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/token"

    payload = {
        "grant_type": "client_credentials",
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "resource": RESOURCE,
    }

    response = requests.post(url, data=payload)
    response.raise_for_status()

    token_data = response.json()
    access_token = token_data.get("access_token")

    if not access_token:
        raise RuntimeError(f"No access_token in token response: {token_data}")

    return access_token


# =========================
# Step 2: Call D365 Invoice API (PRO_CustInvoiceTransBi)
# =========================
def call_d365_invoice_api(token, date_str):
    """
    date_str example: '2025-11-18T00:00:00Z'
    Filter: InvoiceDate gt <2 days before today 00:00 UTC>
    (Later we filter to *yesterday only* before final D365 file)
    """
    odata = "data/PRO_CustInvoiceTransBi"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    # Use params so requests handles URL encoding
    params = {
        "$filter": f"InvoiceDate gt {date_str}"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 3: Call D365 Customer API (CustTableBiEntities)
# =========================
def call_d365_customer_api(token):
    odata = "data/CustTableBiEntities"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$select": "AccountNum,Channels,StateName,ChannelsName"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 4: Call D365 Warehouses API (Warehouses)
# =========================
def call_d365_warehouse_api(token):
    odata = "data/Warehouses"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$select": "WarehouseId,WarehouseName,TransitWarehouseId,OperationalSiteId"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 5: Call D365 Item Master API (ItemMasterDatas)
# =========================
def call_d365_item_api(token):
    odata = "data/ItemMasterDatas"
    url = BASE_URL + odata

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }

    params = {
        "$select": "ItemId,ItemGroupName,ItemName,CategoryName,CityName"
    }

    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()


# =========================
# Step 6: Save a D365 response (value[]) to Excel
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
# Step 7: VLOOKUP-style merge (CustAccount ↔ AccountNum)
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
        suffixes=("", "_Cust"),
    )

    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Merged invoice + customer file saved as: {merged_file_path}")

    return merged


# =========================
# Step 8: VLOOKUP-style merge (InventLocationId ↔ WarehouseId)
# =========================
def merge_with_warehouse(df_in, df_warehouse, merged_file_path):
    if "InventLocationId" not in df_in.columns:
        raise KeyError("Column 'InventLocationId' not found in invoice/merged data.")

    required_wh_cols = [
        "WarehouseId",
        "WarehouseName",
        "TransitWarehouseId",
        "OperationalSiteId",
    ]

    for col in required_wh_cols:
        if col not in df_warehouse.columns:
            raise KeyError(f"Column '{col}' not found in warehouse data (Warehouses).")

    df_wh_small = df_warehouse[required_wh_cols]

    # InventLocationId (from first file) → WarehouseId (from Warehouses)
    merged = pd.merge(
        df_in,
        df_wh_small,
        how="left",
        left_on="InventLocationId",
        right_on="WarehouseId",
        suffixes=("", "_Wh"),
    )

    merged.to_excel(merged_file_path, index=False)
    print(f"✅ Merged file (with warehouse columns) saved as: {merged_file_path}")

    return merged


# =========================
# Helper: Filter to *yesterday only* by InvoiceDate
# =========================
def filter_to_yesterday_invoice(df_in, yesterday_date):
    """
    Filter dataframe rows where InvoiceDate's DATE part == yesterday_date.
    Keeps all other columns as-is.
    """
    if "InvoiceDate" not in df_in.columns:
        print("⚠️ 'InvoiceDate' column not found; skipping date filter.")
        return df_in

    df = df_in.copy()
    # Parse InvoiceDate to datetime (auto-handles strings like '2025-11-19T10:30:00Z')
    df["__InvoiceDate_dt"] = pd.to_datetime(df["InvoiceDate"], errors="coerce", utc=True)

    before_rows = len(df)
    mask = df["__InvoiceDate_dt"].dt.date == yesterday_date
    filtered = df[mask].drop(columns=["__InvoiceDate_dt"])

    print(
        f"ℹ️ Filtered rows by InvoiceDate = {yesterday_date}: "
        f"{before_rows} → {len(filtered)}"
    )

    return filtered


# =========================
# Step 9: VLOOKUP-style merge (ItemId ↔ ItemId with ItemMasterDatas)
# AND reorder final columns + save as final D365 file
# =========================
def merge_with_item_master_and_finalize(df_in, df_item, final_file_path):
    if "ItemId" not in df_in.columns:
        raise KeyError("Column 'ItemId' not found in invoice/merged data.")

    required_item_cols = [
        "ItemId",
        "ItemGroupName",
        "ItemName",
        "CategoryName",
        "CityName",
    ]

    for col in required_item_cols:
        if col not in df_item.columns:
            raise KeyError(f"Column '{col}' not found in item master data (ItemMasterDatas).")

    df_item_small = df_item[required_item_cols]

    # ItemId (from invoice/merged) → ItemId (from ItemMasterDatas)
    merged = pd.merge(
        df_in,
        df_item_small,
        how="left",
        on="ItemId",       # same column name in both
        suffixes=("", "_Item"),
    )

    # Desired final column order
    desired_columns = [
        "InvoiceId",
        "InvoiceDate",
        "LineCreationSequenceNumber",
        "Name",
        "InventSiteId",
        "PRO_TotalTax",
        "DiscAmount",
        "Qty",
        "QtyPhysical",
        "SalesId",
        "LineDisc",
        "DiscPercent",
        "LineAmount",
        "LineHeader",
        "InventLocationId",
        "SalesPrice",
        "SumLineDisc",
        "InventQty",
        "SalesUnit",
        "SGSTAmt",
        "LineNum",
        "TotalCharge",
        "ItemId",
        "CustAccount",
        "CGSTAmt",
        "LineAmountMST",
        "LinePercent",
        "InventTransId",
        "IGSTAmt",
        "Channels",
        "StateName",
        "ChannelsName",
        "WarehouseId",
        "WarehouseName",
        "TransitWarehouseId",
        "OperationalSiteId",
        "ItemGroupName",
        "ItemName",
        "CategoryName",
        "CityName",
    ]

    # Keep only columns that actually exist
    cols_present = [c for c in desired_columns if c in merged.columns]
    missing_cols = [c for c in desired_columns if c not in merged.columns]

    if missing_cols:
        print("⚠️ These expected columns are missing and will not appear in final file:")
        print(", ".join(missing_cols))

    # Reorder dataframe
    merged_final = merged[cols_present]

    merged_final.to_excel(final_file_path, index=False)
    print(f"✅ Final D365 file saved as: {final_file_path}")

    return final_file_path


# =========================
# Step 10: Move intermediate files into a folder
# =========================
def archive_intermediate_files(folder_name, files_to_move, final_file_path):
    os.makedirs(folder_name, exist_ok=True)

    final_abs = os.path.abspath(final_file_path)

    for f in files_to_move:
        if not f:
            continue
        if not os.path.exists(f):
            continue

        src_abs = os.path.abspath(f)
        # Don't move the final file
        if src_abs == final_abs:
            continue

        dest_path = os.path.join(folder_name, os.path.basename(f))
        shutil.move(src_abs, dest_path)

    print(f"📂 Intermediate files moved to folder: {folder_name}")


# =========================
# Main
# =========================
if __name__ == "__main__":
    try:
        # ========== 1) DATE HANDLING ==========
        # We'll:
        # - Use "today - 2 days, 00:00 UTC" for API filter (wider range).
        # - Use "yesterday (date only)" to filter final D365 file.
        today_utc_midnight = datetime.now(timezone.utc).replace(
            hour=0, minute=0, second=0, microsecond=0
        )

        # 2 days before today (for API)
        two_days_before_start = today_utc_midnight - timedelta(days=2)
        date_str = two_days_before_start.strftime("%Y-%m-%dT%H:%M:%SZ")

        # Yesterday date (for final file filter)
        yesterday_start = today_utc_midnight - timedelta(days=1)
        yesterday_date_only = yesterday_start.date()

        print(f"📅 Using InvoiceDate API filter (2 days before today, 00:00 UTC): {date_str}")
        print(f"📅 Final D365 will keep only rows where InvoiceDate date = {yesterday_date_only}")

        # Today date + time (local) for file names & folder
        now_for_files = datetime.now()
        file_timestamp = now_for_files.strftime("%Y%m%d_%H%M%S")
        print(f"🗂 File timestamp (today date & time): {file_timestamp}")

        # Final D365 file name
        final_d365_filename = f"D365_{file_timestamp}.xlsx"
        archive_folder_name = f"d365_{file_timestamp}"

        # ========== 2) GET TOKEN ==========
        access_token = get_access_token()
        print("✅ Access token generated successfully.")

        # ========== 3) CALL INVOICE API ==========
        invoice_data = call_d365_invoice_api(access_token, date_str)
        print("✅ Invoice API response received.")

        # Intermediate file names
        invoice_file_name = f"PRO_CustInvoiceTransBi_{file_timestamp}.xlsx"
        merged_cust_file_name = f"PRO_CustInvoiceTransBi_with_CustTable_{file_timestamp}.xlsx"
        merged_wh_file_name = (
            f"PRO_CustInvoiceTransBi_with_CustTable_Warehouses_{file_timestamp}.xlsx"
        )

        # 4) Save invoice data to Excel (file 1)
        df_invoice = save_to_excel_from_odata(invoice_data, invoice_file_name)

        if df_invoice is None:
            print("ℹ️ No invoice data. Skipping customer, warehouse & item API and merges.")
        else:
            # ========== 5) CALL CUSTOMER API ==========
            customer_data = call_d365_customer_api(access_token)
            print("✅ Customer API response received.")
            df_customer = pd.DataFrame(customer_data.get("value", []))

            # 6) Merge invoice + customer (CustAccount ↔ AccountNum)
            df_invoice_customer = merge_invoice_with_customer(
                df_invoice,
                df_customer,
                merged_cust_file_name,
            )

            # ========== 6) CALL WAREHOUSES API ==========
            warehouse_data = call_d365_warehouse_api(access_token)
            print("✅ Warehouses API response received.")
            df_warehouse = pd.DataFrame(warehouse_data.get("value", []))

            # 7) Merge with warehouse data (InventLocationId ↔ WarehouseId)
            df_inv_cust_wh = merge_with_warehouse(
                df_invoice_customer,
                df_warehouse,
                merged_wh_file_name,
            )

            # 7.5) Filter merged data to *yesterday only* by InvoiceDate
            df_inv_cust_wh_yesterday = filter_to_yesterday_invoice(
                df_inv_cust_wh,
                yesterday_date_only,
            )

            # ========== 7) CALL ITEM MASTER API ==========
            item_data = call_d365_item_api(access_token)
            print("✅ Item master API response received.")
            df_item = pd.DataFrame(item_data.get("value", []))

            # 8) Merge with item master data (ItemId ↔ ItemId)
            #    and create final D365 file (only yesterday's invoices)
            final_path = merge_with_item_master_and_finalize(
                df_inv_cust_wh_yesterday,
                df_item,
                final_d365_filename,
            )

            # 9) Move all intermediate files into archive folder (keep only D365 in current folder)
            intermediate_files = [
                invoice_file_name,
                merged_cust_file_name,
                merged_wh_file_name,
            ]
            archive_intermediate_files(archive_folder_name, intermediate_files, final_path)

    except requests.exceptions.HTTPError as e:
        print("❌ HTTP error:", e)
        if e.response is not None:
            print("Status code:", e.response.status_code)
            try:
                print("Response body:", e.response.text)
            except Exception:
                pass
    except requests.exceptions.RequestException as e:
        print("❌ API Request failed:", e)
    except Exception as e:
        print("❌ Unexpected error:", e)
