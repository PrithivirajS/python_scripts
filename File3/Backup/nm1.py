import pandas as pd
import os
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

def clean_dataframe(df):
    df.columns = [str(col).strip() for col in df.columns]
    for col in df.select_dtypes(include='object').columns:
        df[col] = df[col].map(lambda x: x.strip() if isinstance(x, str) else x)
    df = df.dropna(how='all', axis=0)
    df = df.dropna(how='all', axis=1)
    if df.shape[1] >= 2:
        df = df[~(df.iloc[:, 0].isna() & df.iloc[:, 1].isna())]
    return df

def merge_excels(folder_path):
    merged_data = []
    all_columns = set()

    # First pass to gather all columns
    for file in Path(folder_path).glob("*.xls*"):
        if not file.name.startswith("~$"):
            try:
                df = pd.read_excel(file, sheet_name='Sheet1', dtype=str)
                df = clean_dataframe(df)
                if not df.empty:
                    all_columns.update(df.columns)
                    merged_data.append(df)
            except Exception as e:
                print(f"⚠️ Error reading {file.name}: {e}")

    # Second pass to align all DataFrames
    all_columns = list(all_columns)
    aligned_data = []
    for df in merged_data:
        aligned_df = df.reindex(columns=all_columns)
        aligned_data.append(aligned_df)

    if aligned_data:
        final_df = pd.concat(aligned_data, ignore_index=True)

        output_folder = Path(folder_path) / "merged_files"
        output_folder.mkdir(exist_ok=True)

        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        output_file = output_folder / f"Inventory_merge_{timestamp}.xlsx"
        final_df.to_excel(output_file, index=False)
        messagebox.showinfo("Success", f"Merged file saved:\n{output_file}")
    else:
        messagebox.showwarning("No Data", "No usable Excel data found in folder.")

def select_folder():
    folder = filedialog.askdirectory()
    if folder:
        folder_path.set(folder)

def run_merge():
    if not folder_path.get():
        messagebox.showerror("Error", "Please select a folder.")
        return
    merge_excels(folder_path.get())

def exit_app():
    root.destroy()

# GUI Setup
root = tk.Tk()
root.title("Excel Merger")

folder_path = tk.StringVar()

tk.Label(root, text="Select Folder with Excel Files").pack(pady=10)
tk.Entry(root, textvariable=folder_path, width=60).pack()
tk.Button(root, text="Browse", command=select_folder).pack(pady=5)
tk.Button(root, text="Submit", command=run_merge).pack(pady=10)
tk.Button(root, text="Exit", command=exit_app).pack(pady=5)

root.mainloop()
