#!/usr/bin/env python3
"""
Avi.py

Reads RAW Data sheet and generates:
 - Itemwise sheet (Item Name rows; Availability (%) formatted correctly)
 - ASM pivot (rows = ASM NAME, columns = Category, values = Avg Availability%)
 - Stockout Time sheet (with duration)

Usage:
    python Avi.py -i "input.xlsx" [-o "output.xlsx"]
"""
import argparse
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

def make_output_filename(input_path: Path) -> Path:
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    return input_path.parent / f"{input_path.stem}__generated_{ts}.xlsx"

def parse_availability_val(x):
    """Return numeric parsed value (could be fraction like 0.8937 or percent like 89.37)."""
    if pd.isna(x):
        return pd.NA
    if isinstance(x, str):
        s = x.strip().replace('%', '').strip()
        try:
            return float(s)
        except:
            return pd.NA
    try:
        return float(x)
    except:
        return pd.NA

def fmt_duration_min(m):
    if pd.isna(m):
        return None
    mins = int(round(m))
    h = mins // 60
    r = mins % 60
    return f"{h}h {r}m" if h > 0 else f"{r}m"

def normalize_percent_point(v):
    """Normalize parsed numeric to percent-points (e.g., 0.8937 -> 89.37, 89.37 -> 89.37)."""
    if pd.isna(v):
        return pd.NA
    try:
        vfloat = float(v)
    except:
        return pd.NA
    return vfloat * 100.0 if vfloat <= 1 else vfloat

def generate_reports(input_file: str, output_file: str = None, raw_sheet_name: str = "RAW Data"):
    input_path = Path(input_file)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_file}")
    output_path = Path(output_file) if output_file else make_output_filename(input_path)

    # Read RAW Data
    df = pd.read_excel(input_path, sheet_name=raw_sheet_name, engine='openpyxl')
    df.columns = [str(c).strip() for c in df.columns]

    # Required columns
    if 'Item Name' not in df.columns or 'Availability%' not in df.columns:
        raise KeyError("Columns 'Item Name' and 'Availability%' are required in RAW Data sheet.")

    # Parse datetimes if present
    for col in ['Date', 'First grn time', 'Stock-Out Time']:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')

    # Parse availability into numeric (could be fraction or percent)
    df['Availability_parsed'] = df['Availability%'].apply(parse_availability_val)

    # ========== ITEMWISE ==========
    item_pivot = (
        df.groupby('Item Name', dropna=False)
          .agg(Availability_parsed_mean=('Availability_parsed', 'mean'),
               Records=('Availability_parsed','count'))
          .reset_index()
    )

    # Normalize to percent-points then create fraction for excel
    item_pivot['Availability_pct'] = item_pivot['Availability_parsed_mean'].apply(
        lambda v: round(normalize_percent_point(v), 2) if pd.notna(v) else pd.NA
    )
    item_pivot['Availability_fraction'] = item_pivot['Availability_pct'].apply(
        lambda v: (v / 100.0) if pd.notna(v) else pd.NA
    )

    # Prepare dataframe for writing (exclude raw numeric column)
    itemwise_df = item_pivot[['Item Name', 'Records', 'Availability_fraction']].copy()

    # ========== ASM PIVOT ==========
    asm_pivot = pd.DataFrame()
    asm_fraction = pd.DataFrame()
    if 'ASM NAME' in df.columns and 'Category' in df.columns:
        # normalize per-row to percent-points before pivot
        df['Availability_norm_pct'] = df['Availability_parsed'].apply(normalize_percent_point)
        # pivot: mean percent-points per ASM NAME x Category
        asm_pivot = pd.pivot_table(
            df,
            values='Availability_norm_pct',
            index='ASM NAME',
            columns='Category',
            aggfunc='mean'
        ).round(2)
        # create fraction version for Excel formatting (divide by 100)
        asm_fraction = asm_pivot.applymap(lambda v: (v / 100.0) if pd.notna(v) else pd.NA)

    # ========== STOCKOUT ==========
    stock_df = pd.DataFrame()
    if 'Stock-Out Time' in df.columns:
        stock_df = df[df['Stock-Out Time'].notna()].copy()
        if 'First grn time' in stock_df.columns:
            stock_df['Stockout_Duration_minutes'] = (
                stock_df['Stock-Out Time'] - stock_df['First grn time']
            ).dt.total_seconds() / 60.0
            stock_df['Stockout_Duration_readable'] = stock_df['Stockout_Duration_minutes'].apply(fmt_duration_min)

    # ========== WRITE INITIAL WORKBOOK ==========
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # Write Itemwise (we'll insert percent col with formatting later)
        itemwise_df[['Item Name', 'Records']].to_excel(writer, sheet_name='Itemwise', index=False)
        # Write ASM pivot if present
        if not asm_pivot.empty:
            asm_pivot.to_excel(writer, sheet_name='ASM', index=True)
        # Write Stockout sheet if present
        if not stock_df.empty:
            stock_df.to_excel(writer, sheet_name='Stockout Time', index=False)

    # ========== POST-PROCESS WITH openpyxl ==========
    wb = load_workbook(output_path)

    # --- Itemwise: insert Availability (%) column and format ---
    ws_item = wb['Itemwise']
    headers = {cell.value: cell.column for cell in ws_item[1]}
    name_col = headers.get('Item Name', 1)
    insert_at = name_col + 1
    try:
        ws_item.insert_cols(idx=insert_at)
    except Exception:
        pass
    ws_item.cell(row=1, column=insert_at).value = 'Availability (%)'
    # Build lookup from item to fraction
    frac_map = dict(zip(item_pivot['Item Name'], item_pivot['Availability_fraction']))
    pct_col = insert_at
    for r in range(2, ws_item.max_row + 1):
        item = ws_item.cell(row=r, column=name_col).value
        if item in frac_map and pd.notna(frac_map[item]):
            cell = ws_item.cell(row=r, column=pct_col)
            cell.value = float(frac_map[item])   # e.g. 0.8937
            cell.number_format = '0.00%'

    # Adjust widths for itemwise
    for c in range(1, ws_item.max_column + 1):
        header = ws_item.cell(row=1, column=c).value or ""
        ws_item.column_dimensions[get_column_letter(c)].width = min(max(10, len(str(header)) + 2), 40)

    # --- ASM: format pivot values as percent if ASM sheet exists ---
    if 'ASM' in wb.sheetnames and not asm_fraction.empty:
        ws_asm = wb['ASM']
        # build header map for columns in ASM sheet
        asm_headers = {cell.value: cell.column for cell in ws_asm[1]}
        # find row numbers of ASM names (index values are in col 1)
        # create a map from ASM name -> excel row
        asm_row_map = {}
        for r in range(2, ws_asm.max_row + 1):
            name = ws_asm.cell(row=r, column=1).value
            if name is not None:
                asm_row_map[str(name)] = r

        # for each column in asm_fraction, find its excel column index and write fraction values
        for col_name in asm_fraction.columns:
            excel_col = asm_headers.get(col_name)
            if excel_col is None:
                continue
            for asm_name in asm_fraction.index:
                frac_val = asm_fraction.loc[asm_name, col_name]
                if pd.isna(frac_val):
                    continue
                row_num = asm_row_map.get(str(asm_name))
                if row_num is None:
                    continue
                cell = ws_asm.cell(row=row_num, column=excel_col)
                cell.value = float(frac_val)    # e.g. 0.8937
                cell.number_format = '0.00%'

        # Adjust column widths for ASM sheet
        for c in range(1, ws_asm.max_column + 1):
            header = ws_asm.cell(row=1, column=c).value or ""
            ws_asm.column_dimensions[get_column_letter(c)].width = min(max(10, len(str(header)) + 2), 40)

    # Save workbook
    wb.save(output_path)
    print(f"Generated file: {output_path}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Itemwise pivot and ASM pivot from RAW Data")
    parser.add_argument('--input', '-i', required=True, help='Input Excel file path (must contain RAW Data sheet)')
    parser.add_argument('--output', '-o', required=False, help='Optional output file path')
    args = parser.parse_args()

    generate_reports(args.input, args.output)
