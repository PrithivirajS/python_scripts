import pandas as pd
import os
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

selected_folder = ""
processed_data = []
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

# Step 1: Select Folder
def select_folder():
    global selected_folder, processed_data, timestamp
    selected_folder = filedialog.askdirectory(title="Select Folder with Excel Files")
    if selected_folder:
        messagebox.showinfo("Folder Selected", f"Selected folder:\n{selected_folder}")
        processed_data.clear()
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    else:
        messagebox.showwarning("No Selection", "No folder selected.")

# Step 2: Apply Formula
def apply_formula():
    global processed_data, selected_folder
    if not selected_folder:
        messagebox.showwarning("No Folder", "Please select a folder first.")
        return

    files = [f for f in os.listdir(selected_folder) if f.endswith(".xlsx") and not f.startswith("~$")]
    if not files:
        messagebox.showwarning("No Files", "No Excel files found in the selected folder.")
        return

    for file in files:
        file_path = os.path.join(selected_folder, file)
        file_name = Path(file).stem
        try:
            df = pd.read_excel(file_path)

            # Drop column J (index 9) if exists
            if df.shape[1] > 9:
                df.drop(df.columns[9], axis=1, inplace=True)

            # Add 'File name' column
            file_name_column = [file_name] * len(df)
            if "File name" in df.columns:
                df["File name"] = file_name_column
            else:
                df.insert(0, "File name", file_name_column)

            processed_data.append(df)
        except Exception as e:
            messagebox.showerror("Error", f"Error reading {file}:\n{str(e)}")

    if processed_data:
        messagebox.showinfo("Step Complete", "Formula applied successfully to all Excel files.")
    else:
        messagebox.showwarning("No Data", "No files processed.")

# Step 3: Merge and Save
def merge_and_save():
    global processed_data, selected_folder, timestamp
    if not processed_data:
        messagebox.showwarning("No Data", "Please apply the formula before merging.")
        return

    output_folder_name = f"Merged_{timestamp}"
    output_folder_path = os.path.join(selected_folder, output_folder_name)
    os.makedirs(output_folder_path, exist_ok=True)
    merged_file_path = os.path.join(output_folder_path, f"{output_folder_name}.xlsx")

    # Merge and clean
    merged_df = pd.concat(processed_data, ignore_index=True)
    # merged_df = merged_df[merged_df.iloc[:, 1].astype(str).str.strip() != ""]  # Remove empty B column rows
    merged_df = merged_df[~(merged_df.iloc[:, 1].isna() & merged_df.iloc[:, 2].isna())]
    merged_df.to_excel(merged_file_path, index=False)

    messagebox.showinfo("Success", f"Merged file saved to:\n{merged_file_path}")

# GUI Setup
root = tk.Tk()
root.title("Excel Merger Tool")
root.geometry("420x300")
root.resizable(False, False)

tk.Label(root, text="Excel Merger and Cleaner", font=("Arial", 16, "bold")).pack(pady=20)

tk.Button(root, text="Step 1: Select Excel Folder", font=("Arial", 12), width=30, command=select_folder).pack(pady=10)
tk.Button(root, text="Step 2: Apply Formula", font=("Arial", 12), width=30, command=apply_formula).pack(pady=10)
tk.Button(root, text="Step 3: Merge & Save File", font=("Arial", 12), width=30, command=merge_and_save).pack(pady=10)

tk.Button(root, text="Exit", font=("Arial", 10), command=root.quit).pack(pady=20)

root.mainloop()
