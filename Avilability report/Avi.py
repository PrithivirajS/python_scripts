#!/usr/bin/env python3
"""
itemwise_pivot_report.py

Reads an input Excel file (must contain a sheet named "RAW Data"),
builds an Itemwise pivot (rows = Item Name, value = average Availability%)
and writes an output workbook named based on the input filename + timestamp.

Usage:
    python itemwise_pivot_report.py --input "/path/to/Availablity Report-- 11-11-2025.xlsx"
"""

import argparse
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

def make_output_filename(input_path: Path) -> Path:
    """
    Create output filename using input filename base and current timestamp.
    Example:
      input: "Availablity Report-- 11-11-2025.xlsx"
      output: "Availablity Report-- 11-11-2025__generated_2025-11-11_153012.xlsx"
    """
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    base = input_path.stem  # filename without extension
    parent = input_path.parent
    out_name = f"{base}__generated_{ts}.xlsx"
    return parent / out_name

def generate_itemwise_pivot(input_file: str, output_file: str = None, raw_sheet_name: str = "RAW Data"):
    input_path = Path(input_file)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_file}")

    if output_file is None:
        output_path = make_output_filename(input_path)
    else:
        output_path = Path(output_file)

    # Read RAW Data sheet
    df = pd.read_excel(input_path, sheet_name=raw_sheet_name, engine='openpyxl')
    # Normalize column names
    df.columns = [c.strip() for c in df.columns]

    # Ensure the pivot column exists
    if 'Item Name' not in df.columns:
        raise KeyError("Column 'Item Name' not found in RAW Data")
    if 'Availability%' not in df.columns:
        raise KeyError("Column 'Availability%' not found in RAW Data")

    # Convert Availability% to numeric (handles values like '85%', '85.2', etc.)
    def parse_avail(x):
        if pd.isna(x):
            return pd.NA
        # If string with percent sign
        if isinstance(x, str):
            s = x.strip().replace('%', '')
            try:
                return float(s)
            except:
                return pd.NA
        # if numeric already
        try:
            return float(x)
        except:
            return pd.NA

    df['Availability_numeric'] = df['Availability%'].apply(parse_avail)

    # Pivot/aggregate: average availability per Item Name
    pivot = df.groupby('Item Name', dropna=False).agg(
        Availability_mean = ('Availability_numeric', 'mean'),
        Count_records = ('Availability_numeric', 'count')
    ).reset_index()

    # Convert to percentage fraction for Excel formatting: pivot currently in percent points (e.g., 85.2)
    # Excel percentage format expects 0.852 for 85.2% if we set cell number_format to '0.00%'.
    # We'll store both the percent (e.g., 85.2) and the Excel fraction (e.g., 0.852).
    pivot['Availability_percent'] = pivot['Availability_mean']  # e.g. 85.20
    pivot['Availability_fraction'] = pivot['Availability_mean'] / 100.0

    # Reorder and rename columns for the Itemwise sheet
    itemwise_df = pivot[['Item Name', 'Availability_percent', 'Availability_fraction', 'Count_records']].copy()
    itemwise_df.columns = ['Item Name', 'Availability (%)', 'Availability_fraction_for_excel', 'Records']

    # Write to new Excel file and format the Availability column as percentage
    # We'll write using openpyxl because pandas' ExcelWriter + openpyxl can write, but to set cell number_format we need openpyxl
    itemwise_df_to_write = itemwise_df.drop(columns=['Availability_fraction_for_excel'])

    # Use pandas to create the file then re-open with openpyxl and set percent format
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        itemwise_df_to_write.to_excel(writer, sheet_name='Itemwise', index=False)

    # Now open with openpyxl to convert the numeric percentage column values to Excel fractions and format
    wb = load_workbook(output_path)
    ws = wb['Itemwise']

    # Find column indexes by header
    headers = {cell.value: cell.column for cell in ws[1]}
    # We expect "Availability (%)" to be present
    if 'Availability (%)' not in headers:
        # safety fallback: try to find any column name that contains 'Availability'
        for name, col in headers.items():
            if name and 'Availability' in str(name):
                headers['Availability (%)'] = col
                break
        else:
            raise KeyError("Could not locate 'Availability (%)' column in the written sheet")

    avail_col_idx = headers['Availability (%)']  # numeric index (1-based)

    # Update the cells: convert stored percent numbers (85.2) to fraction (0.852) and set number_format
    # Start from row 2 (skip header)
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=avail_col_idx)
        raw_val = cell.value
        # If value is None or not a number, skip
        try:
            if raw_val is None:
                continue
            # If the value looks like percent (e.g., '85.2' or 85.2), convert to fraction
            val_float = float(raw_val)
            cell.value = val_float / 100.0
            cell.number_format = '0.00%'
        except Exception:
            # leave as-is if cannot convert
            continue

    # Optionally set column widths for readability
    def set_col_width(ws, col_letter, width):
        ws.column_dimensions[col_letter].width = width

    # Simple column width adjustments (best-effort)
    try:
        from openpyxl.utils import get_column_letter
        for idx, col in enumerate(ws.iter_cols(1, ws.max_column), start=1):
            col_letter = get_column_letter(idx)
            # set width based on header length up to max 30
            header = ws.cell(row=1, column=idx).value
            width = min(max(10, len(str(header)) + 2), 40)
            set_col_width(ws, col_letter, width)
    except Exception:
        pass

    wb.save(output_path)
    print(f"Itemwise pivot sheet written to: {output_path}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Itemwise pivot (Availability %) from RAW Data sheet")
    parser.add_argument('--input', '-i', required=True, help='Input Excel file path (must contain RAW Data sheet)')
    parser.add_argument('--output', '-o', required=False, help='Optional output file path')
    args = parser.parse_args()

    generate_itemwise_pivot(args.input, args.output)
