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
blinkit_master_sheet = "Customer master"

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

# Create DataFrame
df = pd.DataFrame(data)

# -----------------------------
# Step 2: Reduce Moonstone to first word and create Client_Name
# -----------------------------
df["Moonstone_FirstWord"] = df["Moonstone"].astype(str).str.split().str[0]

# Create Client_Name, replace "SS" with "Hassan"
def create_client_name(word):
    if word.upper() == "SS":
        return "Moonstone Ventures LLP - Hassan"
    else:
        return f"Moonstone Ventures LLP - {word}"

df["Client_Name"] = df["Moonstone_FirstWord"].apply(create_client_name)

# Drop temporary column
df.drop(columns=["Moonstone_FirstWord"], inplace=True)

# -----------------------------
# Step 3: VLOOKUP from Blinkit_Master.xlsx
# -----------------------------
if os.path.exists(blinkit_master_file):
    try:
        master_df = pd.read_excel(blinkit_master_file, sheet_name=blinkit_master_sheet)

        # Normalize text for case-insensitive matching
        df["lookup_key"] = df["Client_Name"].astype(str).str.strip().str.lower()
        master_df["lookup_key"] = master_df["Name"].astype(str).str.strip().str.lower()

        # Merge (VLOOKUP equivalent)
        df = df.merge(master_df.drop(columns=["Name"]), on="lookup_key", how="left")

        # Drop temporary key column
        df.drop(columns=["lookup_key"], inplace=True)
        print("✅ VLOOKUP from Blinkit_Master completed successfully.")

    except Exception as e:
        print(f"⚠️ Error reading Blinkit_Master: {e}")
else:
    print(f"⚠️ Blinkit_Master.xlsx not found at {blinkit_master_file}")

# -----------------------------
# Step 4: Save final Excel in Master_Blinkit
# -----------------------------
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
output_file = os.path.join(master_folder, f"Blinkit_PDF_{timestamp}.xlsx")

df.to_excel(output_file, index=False)
print(f"✅ Extraction and VLOOKUP complete! File saved in Master_Blinkit as: {output_file}")
