#!/usr/bin/env python3
"""
Avi.py (final clean version – no Availability_raw column)

Generates:
 - Itemwise sheet with correct 89.37% formatting
 - ASM sheet
 - Stockout Time sheet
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
    """Parse availability into a numeric value (may be fraction or percent)."""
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
        raise KeyError("Columns 'Item Name' and 'Availability%' are required.")

    # Parse datetimes
    for col in ['Date', 'First grn time', 'Stock-Out Time']:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')

    # Parse Availability
    df['Availability_parsed'] = df['Availability%'].apply(parse_availability_val)

    # Itemwise Pivot
    pivot = (
        df.groupby('Item Name', dropna=False)
          .agg(Availability_raw_mean=('Availability_parsed', 'mean'),
               Records=('Availability_parsed', 'count'))
          .reset_index()
    )

    # Normalize values
    def normalize(v):
        if pd.isna(v):
            return (pd.NA, pd.NA)
        percent_points = v * 100 if v <= 1 else v
        percent_points = round(percent_points, 2)
        fraction = percent_points / 100
        return (percent_points, fraction)

    pivot[['Availability_pct', 'Availability_fraction']] = pivot['Availability_raw_mean'].apply(
        lambda v: pd.Series(normalize(v))
    )

    # Prepare final Itemwise data (excluding raw column)
    itemwise_df = pivot[['Item Name', 'Records', 'Availability_fraction']].copy()

    # ASM Sheet
    if 'ASM NAME' in df.columns:
        asm_df = df.groupby('ASM NAME', dropna=False).agg(
            Outlets_Count=('Outlet', lambda x: x.nunique()),
            Total_GRN_Qty=('GRN Qty', 'sum'),
            Avg_Availability=('Availability_parsed', lambda x: round(x.mean(), 2)),
            Stockout_Count=('Stock-Out Time', lambda x: x.notna().sum())
        ).reset_index()
    else:
        asm_df = pd.DataFrame()

    # Stockout Sheet
    if 'Stock-Out Time' in df.columns:
        stock_df = df[df['Stock-Out Time'].notna()].copy()
        if 'First grn time' in stock_df.columns:
            stock_df['Stockout_Duration_minutes'] = (
                stock_df['Stock-Out Time'] - stock_df['First grn time']
            ).dt.total_seconds() / 60.0
            stock_df['Stockout_Duration_readable'] = stock_df['Stockout_Duration_minutes'].apply(fmt_duration_min)
    else:
        stock_df = pd.DataFrame()

    # Write workbook
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        itemwise_df[['Item Name', 'Records']].to_excel(writer, sheet_name='Itemwise', index=False)
        if not asm_df.empty:
            asm_df.to_excel(writer, sheet_name='ASM', index=False)
        if not stock_df.empty:
            stock_df.to_excel(writer, sheet_name='Stockout Time', index=False)

    # Insert Availability (%) column in Itemwise sheet and format correctly
    wb = load_workbook(output_path)
    ws = wb['Itemwise']

    headers = {cell.value: cell.column for cell in ws[1]}
    name_col = headers.get('Item Name')
    insert_at = name_col + 1

    ws.insert_cols(insert_at)
    ws.cell(row=1, column=insert_at).value = 'Availability (%)'

    # Build lookup map
    frac_map = dict(zip(itemwise_df['Item Name'], itemwise_df['Availability_fraction']))

    pct_col = insert_at

    # Write and format the percentage correctly
    for r in range(2, ws.max_row + 1):
        item = ws.cell(row=r, column=name_col).value
        if item in frac_map and pd.notna(frac_map[item]):
            cell = ws.cell(row=r, column=pct_col)
            cell.value = float(frac_map[item])   # e.g. 0.8937
            cell.number_format = '0.00%'         # Excel shows 89.37%

    # Adjust column widths
    for c in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=c).value or ""
        ws.column_dimensions[get_column_letter(c)].width = min(max(10, len(str(header)) + 2), 40)

    wb.save(output_path)
    print(f"Generated file: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument('--input', '-i', required=True)
    parser.add_argument('--output', '-o')
    args = parser.parse_args()

    generate_reports(args.input, args.output)
