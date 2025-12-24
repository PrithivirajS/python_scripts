import pandas as pd
import os
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

selected_folder = ""
processed_data = []

def select_folder():
    global selected_folder
    selected_folder = filedialog.askdirectory(title="Select Folder Containing Excel Files")
    if selected_folder:
        folder_label.config(text=f"Selected Folder: {selected_folder}")

def update_and_merge():
    global selected_folder, processed_data
    if not selected_folder:
        messagebox.showwarning("Warning", "Please select a folder first.")
        return

    all_data = []
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    try:
        for file in os.listdir(selected_folder):
            if file.endswith(".xlsx") and not file.startswith("~$"):
                file_path = os.path.join(selected_folder, file)
                try:
                    df = pd.read_excel(file_path, skiprows=6)
                    df.dropna(subset=[df.columns[0], df.columns[1]], how='all', inplace=True)
                    df['Filename'] = file
                    all_data.append(df)
                except Exception as e:
                    print(f"Error reading {file}: {e}")
                    continue

        if not all_data:
            messagebox.showinfo("Info", "No valid Excel data found.")
            return

        merged_df = pd.concat(all_data, ignore_index=True)

        # Create subfolder
        output_folder = os.path.join(selected_folder, "Merged_Files")
        os.makedirs(output_folder, exist_ok=True)

        output_filename = f"Inventory_merge_{timestamp}.xlsx"
        output_path = os.path.join(output_folder, output_filename)
        merged_df.to_excel(output_path, index=False)

        messagebox.showinfo("Success", f"Merged file saved:\n{output_path}")

    except Exception as e:
        messagebox.showerror("Error", f"Failed to merge files:\n{e}")

def exit_app():
    app.destroy()

# GUI
app = tk.Tk()
app.title("Excel Merger Tool")
app.geometry("400x200")

folder_label = tk.Label(app, text="No folder selected", fg="blue")
folder_label.pack(pady=10)

select_button = tk.Button(app, text="Select Folder", command=select_folder)
select_button.pack(pady=5)

update_button = tk.Button(app, text="Update and Merge", command=update_and_merge)
update_button.pack(pady=5)

exit_button = tk.Button(app, text="Exit", command=exit_app)
exit_button.pack(pady=5)

app.mainloop()
