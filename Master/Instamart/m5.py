import os
import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

# Your processing function refactored to accept raw_folder and master_file as parameters
def process_files(raw_folder, master_file):
    # Check Raw folder
    if not os.path.exists(raw_folder):
        messagebox.showerror("Error", f"'Raw' folder not found: {raw_folder}")
        return

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_folder = os.path.join(raw_folder, f"raw_file_merged_{timestamp}")
    os.makedirs(output_folder, exist_ok=True)

    merged_file = os.path.join(output_folder, f"raw_file_merged_{timestamp}.xlsx")
    filtered_file = os.path.join(output_folder, f"filtered_data_{timestamp}.xlsx")

    all_dataframes = []

    for file_name in os.listdir(raw_folder):
        if file_name.endswith(".xlsx"):
            file_path = os.path.join(raw_folder, file_name)
            try:
                df = pd.read_excel(file_path, skiprows=6)
                df_cleaned = df.dropna(subset=[df.columns[0], df.columns[1]], how='all')
                all_dataframes.append(df_cleaned)
            except Exception as e:
                messagebox.showwarning("Warning", f"Failed to process {file_name}: {e}")

    if not all_dataframes:
        messagebox.showerror("Error", "No Excel files were processed.")
        return

    merged_df = pd.concat(all_dataframes, ignore_index=True)
    merged_df.to_excel(merged_file, index=False)

    required_columns = [
        "PO Number", "Item Code", "Item Desc", "Hsn Code",
        "Qty", "MRP", "POD ID", "POD Name"
    ]
    missing_columns = [col for col in required_columns if col not in merged_df.columns]
    if missing_columns:
        messagebox.showerror("Error", f"Missing columns in merged data: {missing_columns}")
        return

    filtered_df = merged_df[required_columns].copy()

    filtered_df["Qty"] = pd.to_numeric(filtered_df["Qty"], errors="coerce")
    filtered_df["MRP"] = pd.to_numeric(filtered_df["MRP"], errors="coerce")
    filtered_df["Amount"] = filtered_df["Qty"] * filtered_df["MRP"]

    if not os.path.exists(master_file):
        messagebox.showerror("Error", f"Master file not found: {master_file}")
        return

    try:
        item_master_df = pd.read_excel(master_file, sheet_name="QC - Insta Item Master")
        location_master_df = pd.read_excel(master_file, sheet_name="QC - Insta Location Master")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to read master sheets: {e}")
        return

    item_lookup = item_master_df[["Patner SKU Name", "D365 Name", "Item Id"]].drop_duplicates()
    filtered_df = filtered_df.merge(
        item_lookup,
        how="left",
        left_on="Item Desc",
        right_on="Patner SKU Name"
    )
    filtered_df.drop(columns=["Patner SKU Name"], inplace=True, errors="ignore")

    location_lookup = location_master_df[
        ["Partner Customer Name", "D365 Code", "D365 Name", "City", "D365 Billing Name"]
    ].drop_duplicates()

    filtered_df = filtered_df.merge(
        location_lookup,
        how="left",
        left_on="POD Name",
        right_on="Partner Customer Name"
    )
    filtered_df.drop(columns=["Partner Customer Name"], inplace=True, errors="ignore")

    cols_to_drop = ["Item Code", "POD ID", "POD Name", "Item Desc"]
    filtered_df.drop(columns=[c for c in cols_to_drop if c in filtered_df.columns], inplace=True)

    rename_map = {
        "D365 Name_x": "SKU name",
        "D365 Code": "D365 Customer Code",
        "D365 Name_y": "Customer Name",
        "City": "City Name",
        "Hsn Code": "HSN",
        "Item Id": "Item Codes",
        "D365 Billing Name": "Billing Name",
    }
    filtered_df.rename(columns=rename_map, inplace=True)

    if "Customer Name" in filtered_df.columns:
        filtered_df["Customer Name"] = (
            filtered_df["Customer Name"].astype(str).str.split(" - ").str[0].str.strip()
        )

    uom_list = ["100g", "200g", "250g", "450g", "500g"]

    def extract_uom_and_clean(sku):
        if not isinstance(sku, str):
            return pd.Series([sku, None])
        for uom in uom_list:
            if uom in sku:
                before = sku.split(uom)[0].strip(" -")
                return pd.Series([before, uom])
        return pd.Series([sku, None])

    filtered_df[["SKU name", "UOM"]] = filtered_df["SKU name"].apply(extract_uom_and_clean)

    filtered_df.to_excel(filtered_file, index=False)

    messagebox.showinfo("Success", f"Files processed and saved:\n{filtered_file}")

# --- GUI setup ---
def main():
    root = tk.Tk()
    root.title("Excel Processor")

    raw_folder_path = tk.StringVar()
    master_file_path = tk.StringVar()

    def select_raw_folder():
        folder_selected = filedialog.askdirectory()
        if folder_selected:
            raw_folder_path.set(folder_selected)

    def select_master_file():
        file_selected = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if file_selected:
            master_file_path.set(file_selected)

    def on_submit():
        raw_folder = raw_folder_path.get()
        master_file = master_file_path.get()
        if not raw_folder or not master_file:
            messagebox.showwarning("Input needed", "Please select both Raw folder and Master file.")
            return
        process_files(raw_folder, master_file)

    # Widgets
    tk.Label(root, text="Select Raw Excel Folder:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
    tk.Entry(root, textvariable=raw_folder_path, width=50).grid(row=0, column=1, padx=5, pady=5)
    tk.Button(root, text="Browse", command=select_raw_folder).grid(row=0, column=2, padx=5, pady=5)

    tk.Label(root, text="Select Master Excel File:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
    tk.Entry(root, textvariable=master_file_path, width=50).grid(row=1, column=1, padx=5, pady=5)
    tk.Button(root, text="Browse", command=select_master_file).grid(row=1, column=2, padx=5, pady=5)

    tk.Button(root, text="Submit", command=on_submit, bg="green", fg="white").grid(row=2, column=1, pady=15)
    tk.Button(root, text="Exit", command=root.quit, bg="red", fg="white").grid(row=2, column=2, pady=15)

    root.mainloop()

if __name__ == "__main__":
    main()
