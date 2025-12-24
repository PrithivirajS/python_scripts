import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

# ---------------- Functions ---------------- #

def process_files(pdf_folder, master_file):
    # 📂 Create Blinkit_data folder
    result_folder = os.path.join(os.path.dirname(master_file), "Blinkit_data")
    os.makedirs(result_folder, exist_ok=True)

    # 📄 Output file with timestamp
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_file = os.path.join(result_folder, f"Blinkit_final_{timestamp}.xlsx")

    # Sheet names
    item_master_sheet = "Item Master"
    customer_master_sheet = "Customer master"
    billing_master_sheet = "Customer Billing Name"

    # PDF table structure
    columns = ["#", "Item Code", "HSN Code", "Product UPC", "Product Description",
               "Basic Cost Price", "SGST %", "IGST %", "CESS %", "ADDT.CESS", "Tax Amt",
               "Landing Rate", "Qty.", "MRP", "Margin%", "Total Amt"]

    final_columns = ["HSN Code", "Product Description", "Qty.", "MRP",
                     "Margin%", "Total Amt", "Location", "PO Number"]

    all_data = []

    # Loop through PDFs
    for file in os.listdir(pdf_folder):
        if file.lower().endswith(".pdf"):
            pdf_path = os.path.join(pdf_folder, file)
            rows = []
            moonstone_value = None
            po_number_value = None

            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text()

                    # Location
                    if text and "Moonstone -" in text and "Contact Name:" in text and moonstone_value is None:
                        match = re.search(r"(Moonstone\s*-\s*.*?)(?=\s*Contact Name:)", text, re.S)
                        if match:
                            moonstone_value = match.group(1).strip()

                    # PO Number
                    if text and "P.O. Number" in text and "Date :" in text and po_number_value is None:
                        match = re.search(r"P\.O\. Number\s*:\s*(.*?)(?=\s*Date\s*:)", text, re.S)
                        if match:
                            po_number_value = match.group(1).strip()

                    # Extract table
                    table = page.extract_table()
                    if table:
                        for row in table:
                            if row[0] == "#" or "Total Quantity" in str(row[0]):
                                continue

                            if len(row) == len(columns) - 1:
                                row = row[:6] + ["0.00"] + row[6:]

                            if len(row) >= len(columns):
                                rows.append(row[:len(columns)])

            # DataFrame
            df = pd.DataFrame(rows, columns=columns)

            if len(df) > 5:
                df = df.iloc[5:].reset_index(drop=True)

            df["Location"] = re.sub(r"^Moonstone\s*-\s*", "", moonstone_value).strip() if moonstone_value else "N/A"
            df["PO Number"] = po_number_value.splitlines()[0].strip() if po_number_value else "N/A"

            df = df[final_columns]

            df["Location"] = df["Location"].astype(str).str.replace(r"^SS\s+", "", regex=True)
            df["Location Name"] = "Moonstone Ventures LLP - " + df["Location"].str.split().str[0]
            df["Product Description"] = df["Product Description"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
            df["HSN Code"] = df["HSN Code"].astype(str).str.replace(r"\s+", "", regex=True)

            all_data.append(df)

    if not all_data:
        return None

    final_df = pd.concat(all_data, ignore_index=True)

    # 🔹 Merge Masters
    item_master_df = pd.read_excel(master_file, sheet_name=item_master_sheet)
    merged_df = pd.merge(final_df, item_master_df[["Partner Name", "D365 Name", "Item Id"]],
                         how="left", left_on="Product Description", right_on="Partner Name")
    merged_df.rename(columns={"D365 Name": "SKU name", "Item Id": "Item Code"}, inplace=True)
    merged_df.drop(columns=["Partner Name"], inplace=True, errors="ignore")

    customer_master_df = pd.read_excel(master_file, sheet_name=customer_master_sheet)
    merged_df = pd.merge(merged_df, customer_master_df[["Name", "D365 Code"]],
                         how="left", left_on="Location Name", right_on="Name")
    merged_df.rename(columns={"D365 Code": "D365 Customer Code"}, inplace=True)
    merged_df.drop(columns=["Name"], inplace=True, errors="ignore")

    billing_master_df = pd.read_excel(master_file, sheet_name=billing_master_sheet)
    merged_df = pd.merge(merged_df, billing_master_df[["Client Area", "Billing Name"]],
                         how="left", left_on="Location", right_on="Client Area")
    merged_df.rename(columns={"Billing Name": "Store Location"}, inplace=True)
    merged_df.drop(columns=["Client Area"], inplace=True, errors="ignore")

    # 🔹 Final Cleanup
    merged_df.drop(columns=["Product Description", "Margin%", "Total Amt"], inplace=True, errors="ignore")
    merged_df.rename(columns={"Qty.": "QTY", "HSN Code": "HSN"}, inplace=True)
    merged_df["Amount"] = pd.to_numeric(merged_df["QTY"], errors="coerce").fillna(0) * pd.to_numeric(merged_df["MRP"], errors="coerce").fillna(0)

    if "Location Name" in merged_df.columns:
        merged_df[["Customer Name", "City"]] = merged_df["Location Name"].str.split(" - ", n=1, expand=True)
        merged_df.drop(columns=["Location Name"], inplace=True, errors="ignore")

    final_order = ["PO Number", "D365 Customer Code", "Item Code", "QTY", "SKU name",
                   "MRP", "HSN", "City", "Amount", "Store Location", "Customer Name"]
    merged_df = merged_df[final_order]

    merged_df.to_excel(excel_file, index=False)

    return len(all_data), excel_file


# ---------------- GUI ---------------- #

def browse_pdf_folder():
    folder = filedialog.askdirectory(title="Select Raw_Blinkit_PDF Folder")
    if folder:
        pdf_folder_var.set(folder)

def browse_master_file():
    file = filedialog.askopenfilename(title="Select Blinkit_Master Excel File",
                                      filetypes=[("Excel Files", "*.xlsx")])
    if file:
        master_file_var.set(file)

def run_processing():
    pdf_folder = pdf_folder_var.get()
    master_file = master_file_var.get()

    if not pdf_folder or not master_file:
        messagebox.showerror("Error", "Please select both PDF folder and Master Excel file.")
        return

    result = process_files(pdf_folder, master_file)

    if result:
        count, excel_path = result
        messagebox.showinfo("Success", f"✅ Processed {count} PDF files.\n\nSaved to:\n{excel_path}")
    else:
        messagebox.showwarning("No Data", "⚠ No PDF data found in folder.")

# Tkinter window
root = tk.Tk()
root.title("Blinkit PDF Processor")
root.geometry("500x250")

pdf_folder_var = tk.StringVar()
master_file_var = tk.StringVar()

tk.Label(root, text="Select Raw_Blinkit_PDF Folder").pack(pady=5)
tk.Entry(root, textvariable=pdf_folder_var, width=50).pack()
tk.Button(root, text="Browse", command=browse_pdf_folder).pack(pady=5)

tk.Label(root, text="Select Blinkit_Master Excel File").pack(pady=5)
tk.Entry(root, textvariable=master_file_var, width=50).pack()
tk.Button(root, text="Browse", command=browse_master_file).pack(pady=5)

tk.Button(root, text="Submit", command=run_processing, bg="green", fg="white").pack(pady=10)
tk.Button(root, text="Exit", command=root.quit, bg="red", fg="white").pack(pady=5)

root.mainloop()
