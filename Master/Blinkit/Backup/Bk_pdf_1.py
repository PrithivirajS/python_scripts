import os
import re
from datetime import datetime
import pandas as pd
import fitz  # PyMuPDF

# -----------------------------
# Paths
# -----------------------------
script_dir = os.path.dirname(os.path.abspath(__file__))

raw_pdf_folder = os.path.join(script_dir, "Raw_Blinkit_PDF")
master_folder = os.path.join(script_dir, "Master_Blinkit")
os.makedirs(master_folder, exist_ok=True)  # ensure master folder exists

blinkit_master_file = os.path.join(script_dir, "Blinkit_Master.xlsx")
master_sheet_customer = "Customer master"
master_sheet_billing = "Customer Billing Name"

# -----------------------------
# Step 1: Extract data from PDFs
# -----------------------------
data = []

for file_name in os.listdir(raw_pdf_folder):
    if file_name.lower().endswith(".pdf"):
        file_path = os.path.join(raw_pdf_folder, file_name)
        pdf_document = fitz.open(file_path)
        full_text = "".join([page.get_text() for page in pdf_document])
        pdf_document.close()

        # Extract P.O. Number
        po_match = re.search(r"P\.O\. Number\s*:\s*([^\n\r]+)", full_text, re.I)
        po_number = po_match.group(1).strip() if po_match else ""

        # Extract Moonstone
        moonstone_match = re.search(r"Moonstone\s*-\s*([^\n\r]+)", full_text, re.I)
        moonstone = moonstone_match.group(1).strip() if moonstone_match else ""

        data.append({
            "P.O. Number": po_number,
            "Moonstone": moonstone
        })

df = pd.DataFrame(data)

# -----------------------------
# Step 2: Reduce Moonstone to first word and create Client_Name
# -----------------------------
df["Moonstone_FirstWord"] = df["Moonstone"].astype(str).str.split().str[0]

def create_client_name(word):
    if word.upper() == "SS":
        return "Moonstone Ventures LLP - Hassan"
    else:
        return f"Moonstone Ventures LLP - {word}"

df["Client_Name"] = df["Moonstone_FirstWord"].apply(create_client_name)
df.drop(columns=["Moonstone_FirstWord"], inplace=True)

# -----------------------------
# Step 3: First VLOOKUP from "Customer master"
# -----------------------------
if os.path.exists(blinkit_master_file):
    try:
        master_df_customer = pd.read_excel(blinkit_master_file, sheet_name=master_sheet_customer)

        # Normalize keys for matching
        df["lookup_key"] = df["Client_Name"].astype(str).str.strip().str.lower()
        master_df_customer["lookup_key"] = master_df_customer["Name"].astype(str).str.strip().str.lower()

        df = df.merge(master_df_customer.drop(columns=["Name"]), on="lookup_key", how="left")
        df.drop(columns=["lookup_key"], inplace=True)

        # ✅ Add "pdf_file and item id" column at position 0
        if "D365 Code" in df.columns:
            df.insert(
                0,
                "pdf_file and item id",
                df["P.O. Number"].astype(str) + "-" + df["D365 Code"].astype(str)
            )
        else:
            print("⚠️ 'D365 Code' column not found after Customer master merge.")

        print("✅ First VLOOKUP from 'Customer master' completed.")

    except Exception as e:
        print(f"⚠️ Error reading sheet '{master_sheet_customer}': {e}")
else:
    print(f"⚠️ Blinkit_Master.xlsx not found at {blinkit_master_file}")

# -----------------------------
# Step 4: Second VLOOKUP from "Customer Billing Name"
# -----------------------------
if os.path.exists(blinkit_master_file):
    try:
        master_df_billing = pd.read_excel(blinkit_master_file, sheet_name=master_sheet_billing)

        # Normalize for matching
        df["billing_key"] = df["Moonstone"].astype(str).str.strip().str.lower()
        master_df_billing["billing_key"] = master_df_billing["Client Area"].astype(str).str.strip().str.lower()

        df = df.merge(
            master_df_billing[["billing_key", "Billing Name"]],
            on="billing_key",
            how="left"
        )

        df.drop(columns=["billing_key"], inplace=True)
        print("✅ Second VLOOKUP from 'Customer Billing Name' completed.")

    except Exception as e:
        print(f"⚠️ Error reading sheet '{master_sheet_billing}': {e}")

# -----------------------------
# Step 5: Save final file
# -----------------------------
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
output_file = os.path.join(master_folder, f"Blinkit_PDF_{timestamp}.xlsx")
df.to_excel(output_file, index=False)

print(f"✅ All steps complete! File saved in Master_Blinkit as: {output_file}")
