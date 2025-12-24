import pymysql
import pandas as pd
from sqlalchemy import create_engine
from urllib.parse import quote_plus
from datetime import datetime, timedelta
import requests
import math
import os
import shutil
from openpyxl import Workbook
import smtplib
from email.message import EmailMessage

# ------------------- AWS RDS Section -------------------
DB_HOST = "nandusfeed-prod-rds8-replica2.cmrjrnkixiqn.ap-south-1.rds.amazonaws.com"
DB_PORT = 3323
DB_USER = "prithvi"
DB_PASSWORD = "ml3oy5bc4@#2auh"
DB_NAME = "test"


def create_sales_unique_qty(row):
    """Create 'sales_unique_qty' as store_code_item_code_batch; skip empty or None batch"""
    parts = [str(row['store_code']).strip(), str(row['item_code']).strip()]
    batch = str(row.get('batch', '')).strip()
    if batch and batch.lower() not in ['none', 'nan', 'null', '']:
        parts.append(batch)
    return "_".join(parts)


# def fetch_rds_data():
#     """Fetch sales data from RDS and save as Excel"""
#     yesterday = datetime.now() - timedelta(days=1)
#     start_date = yesterday.replace(hour=0, minute=0, second=0, microsecond=0)
#     end_date = yesterday.replace(hour=23, minute=59, second=59, microsecond=0)
#     start_str = start_date.strftime("%Y-%m-%d %H:%M:%S")
#     end_str = end_date.strftime("%Y-%m-%d %H:%M:%S")

#     QUERY = f"""
#     SELECT *
#     FROM test.tbl_sales_order_b
#     WHERE invoice_date > "{start_str}" AND invoice_date < "{end_str}";
#     """

#     encoded_password = quote_plus(DB_PASSWORD)
#     engine = create_engine(
#         f"mysql+pymysql://{DB_USER}:{encoded_password}@{DB_HOST}:{DB_PORT}/{DB_NAME}"
#     )

#     try:
#         df = pd.read_sql(QUERY, engine)
#         if df.empty:
#             print("⚠️ RDS query returned no data.")
#             return None, None

#         df['sales_unique_qty'] = df.apply(create_sales_unique_qty, axis=1)

#         if 'quantity' in df.columns:
#             cols = list(df.columns)
#             qty_idx = cols.index('quantity')
#             cols.insert(qty_idx, cols.pop(cols.index('sales_unique_qty')))
#             df = df[cols]

#         timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
#         excel_file = f"AWS_RDS_Data_{timestamp}.xlsx"
#         df.to_excel(excel_file, index=False)
#         print(f"✅ RDS data saved: {excel_file}")
#         return df, excel_file

#     except Exception as e:
#         print(f"❌ RDS Error: {e}")
#         return None, None
#     finally:
#         engine.dispose()
def fetch_rds_data():
    """Fetch sales data from RDS and save as Excel"""
    yesterday = datetime.now() - timedelta(days=1)
    start_date = yesterday.replace(hour=0, minute=0, second=0, microsecond=0)
    end_date = yesterday.replace(hour=23, minute=59, second=59, microsecond=0)
    start_str = start_date.strftime("%Y-%m-%d %H:%M:%S")
    end_str = end_date.strftime("%Y-%m-%d %H:%M:%S")

    # 🧩 For testing: comment out this line if you want full data
    QUERY = f"""
    SELECT *
    FROM test.tbl_sales_order_b
    WHERE invoice_date > "{start_str}" AND invoice_date < "{end_str}";
    """

    print("🔍 Running SQL Query:")
    print(QUERY)

    encoded_password = quote_plus(DB_PASSWORD)
    engine = create_engine(
        f"mysql+pymysql://{DB_USER}:{encoded_password}@{DB_HOST}:{DB_PORT}/{DB_NAME}"
    )

    try:
        print("⏳ Fetching data from RDS...")
        df = pd.read_sql(QUERY, engine)
        print(f"✅ Rows fetched: {len(df)}")

        if df.empty:
            print("⚠️ RDS query returned no data.")
            return None, None

        required_cols = ['store_code', 'item_code', 'batch', 'quantity']
        missing = [col for col in required_cols if col not in df.columns]
        if missing:
            print(f"⚠️ Missing columns in RDS data: {missing}")

        df['sales_unique_qty'] = df.apply(create_sales_unique_qty, axis=1)

        if 'quantity' in df.columns:
            cols = list(df.columns)
            qty_idx = cols.index('quantity')
            cols.insert(qty_idx, cols.pop(cols.index('sales_unique_qty')))
            df = df[cols]

        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        excel_file = f"AWS_RDS_Data_{timestamp}.xlsx"
        df.to_excel(excel_file, index=False)
        print(f"✅ RDS data saved as: {excel_file}")
        return df, excel_file

    except Exception as e:
        print(f"❌ RDS Error: {e}")
        return None, None

    finally:
        engine.dispose()



# ------------------- D365 Onhand Section -------------------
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
        print(f"✅ Retrieved {len(records)} D365 records (skip={skip})")
        skip += batch_size
    return all_records


def save_d365_to_excel(records):
    """Save D365 data as Excel and return DataFrame"""
    if not records:
        print("⚠ No D365 records found to save")
        return None, None

    df = pd.DataFrame(records)
    if "@odata.etag" in df.columns:
        df.drop(columns=["@odata.etag"], inplace=True)

    df["System_Qty"] = df["AvailPhysical"].apply(lambda x: math.trunc(x * 100) / 100)

    def build_unique_id(row):
        parts = [str(row['InventLocationId']), str(row['ItemId'])]
        batch = str(row.get('InventBatchId', '')).strip()
        if batch and batch.lower() not in ['none', 'nan', 'null', '']:
            parts.append(batch)
        return "_".join(parts)

    df["unique_id"] = df.apply(build_unique_id, axis=1)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"D365_Onhand_{timestamp}.xlsx"
    df.to_excel(filename, index=False)
    print(f"✅ D365 Excel saved: {filename}")
    return df, filename


# ------------------- Merge + Final File -------------------
def merge_rds_d365(rds_df, d365_df, rds_filename):
    if rds_df is None or d365_df is None:
        print("⚠ Cannot merge — one of the datasets is missing.")
        return None, None

    lookup_dict = dict(zip(d365_df['unique_id'], d365_df['System_Qty']))
    rds_df['Onhand_qty'] = rds_df['sales_unique_qty'].map(lookup_dict).fillna(0)
    rds_df['onhand-quantity'] = rds_df['Onhand_qty'] - rds_df['quantity']

    if 'quantity' in rds_df.columns:
        cols = list(rds_df.columns)
        for col in ['Onhand_qty', 'onhand-quantity']:
            if col in cols:
                cols.remove(col)
        qty_idx = cols.index('quantity') + 1
        cols[qty_idx:qty_idx] = ['Onhand_qty', 'onhand-quantity']
        rds_df = rds_df[cols]

    rds_df.to_excel(rds_filename, index=False)
    print(f"✅ Updated RDS file: {rds_filename}")

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    final_filename = f"dif_bwt_onhand_to_sale_{timestamp}.xlsx"
    final_df = rds_df[['sales_unique_qty', 'quantity', 'Onhand_qty', 'onhand-quantity']]
    final_df.to_excel(final_filename, index=False)
    print(f"✅ Final difference file created: {final_filename}")

    return final_filename, final_df


# ------------------- Folder Management -------------------
def move_all_files_to_folder():
    """Move all .xlsx files into a timestamped folder."""
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    folder_name = f"Reports_{timestamp}"
    os.makedirs(folder_name, exist_ok=True)
    for file in os.listdir():
        if file.endswith(".xlsx"):
            shutil.move(file, os.path.join(folder_name, file))
    print(f"📂 All Excel files moved to: {folder_name}")
    return folder_name


# ------------------- Email Sending -------------------
def send_email_with_attachment(final_filename, final_df):
    sender = "prithvi@nandus.com"
    to = ["prithvi@nandus.com"]
    cc = ["Subodh.kr@nandus.com","itops@nandus.com"]
    password = "fheZnX0UQ"

    subject = "Difference Report: Onhand vs Sales"

    # Filter rows where onhand-quantity < 0
    negative_df = final_df[final_df["onhand-quantity"] < 0]

    if not negative_df.empty:
        summary_html = (
            "<p>⚠️ <b>Negative Differences Found (Onhand < Sales)</b>:</p>"
            + negative_df.head(100).to_html(index=False)
        )
    else:
        summary_html = "<p>✅ No negative differences found.</p>"

    body = (
        "<p>Dear Team,</p>"
        "<p>Please find attached the latest <b>Onhand vs Sales Difference Report</b>.</p>"
        + summary_html
        + "<p>Best Regards,<br>Automation Bot</p>"
    )

    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = ", ".join(to)
    msg["Cc"] = ", ".join(cc)
    msg["Subject"] = subject
    msg.set_content("Please view this email in HTML format.")
    msg.add_alternative(body, subtype="html")

    with open(final_filename, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=os.path.basename(final_filename),
        )

    all_recipients = to + cc
    try:
        with smtplib.SMTP("smtp.office365.com", 587) as smtp:
            smtp.starttls()
            smtp.login(sender, password)
            smtp.send_message(msg, to_addrs=all_recipients)
            print("📧 Email sent successfully!")
    except Exception as e:
        print(f"❌ Email sending failed: {e}")


# ------------------- Main -------------------
if __name__ == "__main__":
    print("=== Fetching AWS RDS Data ===")
    rds_df, rds_file = fetch_rds_data()

    print("\n=== Fetching D365 Onhand Data ===")
    token = get_access_token()
    d365_df, d365_file = None, None
    if token:
        records = call_d365_api(token)
        d365_df, d365_file = save_d365_to_excel(records)

    print("\n=== Performing VLOOKUP and Generating Final File ===")
    final_filename, final_df = merge_rds_d365(rds_df, d365_df, rds_file)

    if final_filename:
        print("\n=== Sending Email ===")
        send_email_with_attachment(final_filename, final_df)

        print("\n=== Moving Files to Folder ===")
        move_all_files_to_folder()
