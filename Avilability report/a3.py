#!/usr/bin/env python3
"""
Avi.py

Reads RAW Data sheet and generates:
 - Itemwise sheet (Item Name rows; Availability (%) formatted correctly)
 - ASM pivot (rows = ASM NAME, columns = Category, values = Avg Availability%)
 - Stockout Time sheet with:
      Item Name, Availability%, GRN Qty, First grn time, Stock-Out Time,
      Hours Available, 08:00 AM .. 08:00 PM

Usage:
    pip install pandas openpyxl
    python Avi.py -i "input.xlsx" [-o "output.xlsx"]
"""
import argparse
from pathlib import Path
from datetime import datetime, time, timedelta
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# hours to build columns for (08:00 to 20:00)
HOURS = list(range(8, 21))  # 08..20 inclusive

def make_output_filename(input_path: Path) -> Path:
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    return input_path.parent / f"{input_path.stem}__generated_{ts}.xlsx"

def parse_availability_val(x):
    """Parse Availability% cell to numeric value. Accepts '0.8937', '89.37', '89.37%', etc."""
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

    # -------- Read RAW Data --------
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

    # -------- ITEMWISE --------
    item_pivot = (
        df.groupby('Item Name', dropna=False)
          .agg(Availability_parsed_mean=('Availability_parsed', 'mean'),
               Records=('Availability_parsed', 'count'))
          .reset_index()
    )

    item_pivot['Availability_pct'] = item_pivot['Availability_parsed_mean'].apply(
        lambda v: round(normalize_percent_point(v), 2) if pd.notna(v) else pd.NA
    )
    item_pivot['Availability_fraction'] = item_pivot['Availability_pct'].apply(
        lambda v: (v / 100.0) if pd.notna(v) else pd.NA
    )

    itemwise_df = item_pivot[['Item Name', 'Records', 'Availability_fraction']].copy()

    # -------- ASM PIVOT --------
    asm_pivot = pd.DataFrame()
    asm_fraction = pd.DataFrame()
    if 'ASM NAME' in df.columns and 'Category' in df.columns:
        df['Availability_norm_pct'] = df['Availability_parsed'].apply(normalize_percent_point)
        asm_pivot = pd.pivot_table(
            df,
            values='Availability_norm_pct',
            index='ASM NAME',
            columns='Category',
            aggfunc='mean'
        ).round(2)
        asm_fraction = asm_pivot.applymap(lambda v: (v / 100.0) if pd.notna(v) else pd.NA)

    # -------- STOCKOUT TIME (hourly matrix with AM/PM labels) --------
    stock_report_rows = []
    grouped = df.groupby('Item Name', dropna=False)

    for item_name, group in grouped:
        # Availability % (from item_pivot)
        row_pivot = item_pivot[item_pivot['Item Name'] == item_name]
        avail_pct = (float(row_pivot['Availability_pct'].values[0])
                     if not row_pivot.empty and pd.notna(row_pivot['Availability_pct'].values[0]) else pd.NA)

        # GRN Qty sum
        if 'GRN Qty' in group.columns:
            total_grn = pd.to_numeric(group['GRN Qty'], errors='coerce').sum(skipna=True)
            if pd.isna(total_grn):
                total_grn = ''
        else:
            total_grn = ''

        # earliest times
        first_grn = group['First grn time'].dropna()
        first_grn = first_grn.min() if not first_grn.empty else pd.NaT
        # pick earliest stock_out **after** the GRN if possible, otherwise earliest stock_out
        stock_out = pd.NaT
        if 'Stock-Out Time' in group.columns:
            souts = group['Stock-Out Time'].dropna().sort_values()
            if not souts.empty:
                if pd.notna(first_grn):
                    later = souts[souts >= first_grn]
                    stock_out = later.min() if not later.empty else souts.min()
                else:
                    stock_out = souts.min()

        # hour flags (08:00 AM .. 08:00 PM)
        hour_flags = {}
        for h in HOURS:
            hour_label = time(h, 0, 0).strftime("%I:%M %p")  # e.g. "08:00 AM"
            available = 0

            if pd.notna(first_grn) and first_grn != pd.NaT:
                # Use first_grn's date as reference for window boundaries
                ref_date = first_grn.date() if hasattr(first_grn, 'date') else datetime.today().date()
                window_start = datetime.combine(ref_date, time(h, 0, 0))
                window_end = window_start + timedelta(hours=1)

                # NEW LOGIC: available if first_grn < window_end AND (no stock_out OR stock_out > window_start)
                if pd.isna(stock_out) or stock_out == pd.NaT:
                    if first_grn < window_end:
                        available = 1
                else:
                    if (first_grn < window_end) and (stock_out > window_start):
                        available = 1
            else:
                # No first_grn: use Availability% as fallback
                if pd.notna(avail_pct) and avail_pct > 0:
                    available = 1
                else:
                    available = 0

            hour_flags[hour_label] = available

        # total hours available
        hours_available = sum(hour_flags.values())

        row_dict = {
            'Item Name': item_name,
            'Availability%': avail_pct,      # percent-points (e.g., 89.37)
            'GRN Qty': total_grn,
            'First grn time': first_grn,
            'Stock-Out Time': stock_out,
            'Hours Available': hours_available,
        }
        row_dict.update(hour_flags)
        stock_report_rows.append(row_dict)

    stock_report = pd.DataFrame(stock_report_rows)

    # ensure columns in right order
    hour_labels = [time(h, 0, 0).strftime("%I:%M %p") for h in HOURS]  # 08:00 AM style
    cols = ['Item Name', 'Availability%', 'GRN Qty',
            'First grn time', 'Stock-Out Time', 'Hours Available'] + hour_labels

    for c in cols:
        if c not in stock_report.columns:
            stock_report[c] = ''

    stock_report = stock_report[cols].copy()

    # -------- WRITE INITIAL WORKBOOK --------
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # Itemwise
        itemwise_df[['Item Name', 'Records']].to_excel(writer, sheet_name='Itemwise', index=False)
        # ASM pivot
        if not asm_pivot.empty:
            asm_pivot.to_excel(writer, sheet_name='ASM', index=True)
        # Stockout Time
        if not stock_report.empty:
            stock_report.to_excel(writer, sheet_name='Stockout Time', index=False)

    # -------- POST-PROCESS (openpyxl) --------
    wb = load_workbook(output_path)

    # --- Itemwise: insert Availability (%) column ---
    ws_item = wb['Itemwise']
    headers = {cell.value: cell.column for cell in ws_item[1]}
    name_col = headers.get('Item Name', 1)
    insert_at = name_col + 1
    try:
        ws_item.insert_cols(idx=insert_at)
    except Exception:
        pass
    ws_item.cell(row=1, column=insert_at).value = 'Availability (%)'
    frac_map = dict(zip(item_pivot['Item Name'], item_pivot['Availability_fraction']))
    pct_col = insert_at
    for r in range(2, ws_item.max_row + 1):
        item = ws_item.cell(row=r, column=name_col).value
        if item in frac_map and pd.notna(frac_map[item]):
            cell = ws_item.cell(row=r, column=pct_col)
            cell.value = float(frac_map[item])
            cell.number_format = '0.00%'

    for c in range(1, ws_item.max_column + 1):
        header = ws_item.cell(row=1, column=c).value or ""
        ws_item.column_dimensions[get_column_letter(c)].width = min(max(10, len(str(header)) + 2), 40)

    # --- ASM sheet formatting ---
    if 'ASM' in wb.sheetnames and not asm_fraction.empty:
        ws_asm = wb['ASM']
        asm_headers = {cell.value: cell.column for cell in ws_asm[1]}
        asm_row_map = {}
        for r in range(2, ws_asm.max_row + 1):
            name = ws_asm.cell(row=r, column=1).value
            if name is not None:
                asm_row_map[str(name)] = r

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
                cell.value = float(frac_val)
                cell.number_format = '0.00%'

        for c in range(1, ws_asm.max_column + 1):
            header = ws_asm.cell(row=1, column=c).value or ""
            ws_asm.column_dimensions[get_column_letter(c)].width = min(max(10, len(str(header)) + 2), 40)

    # --- Stockout Time formatting ---
    if 'Stockout Time' in wb.sheetnames:
        ws_stock = wb['Stockout Time']
        headers_stock = {cell.value: cell.column for cell in ws_stock[1]}

        # Availability% -> percent format
        avail_col = headers_stock.get('Availability%')
        if avail_col:
            for r in range(2, ws_stock.max_row + 1):
                cell = ws_stock.cell(row=r, column=avail_col)
                raw = cell.value
                try:
                    if raw is None or raw == '':
                        continue
                    rawf = float(raw)
                    frac = rawf / 100.0
                    cell.value = frac
                    cell.number_format = '0.00%'
                except Exception:
                    continue

        # Hour columns -> ensure 0/1 ints
        for h in HOURS:
            label = time(h, 0, 0).strftime("%I:%M %p")
            colidx = headers_stock.get(label)
            if not colidx:
                continue
            for r in range(2, ws_stock.max_row + 1):
                c = ws_stock.cell(row=r, column=colidx)
                try:
                    if c.value in (None, ''):
                        c.value = 0
                    else:
                        c.value = int(c.value)
                except Exception:
                    c.value = 0

        # Column widths
        for c in range(1, ws_stock.max_column + 1):
            header = ws_stock.cell(row=1, column=c).value or ""
            ws_stock.column_dimensions[get_column_letter(c)].width = min(max(10, len(str(header)) + 2), 40)

    wb.save(output_path)
    print(f"Generated file: {output_path}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Itemwise, ASM pivot, and Stockout Time from RAW Data")
    parser.add_argument('--input', '-i', required=True, help='Input Excel file path (must contain RAW Data sheet)')
    parser.add_argument('--output', '-o', required=False, help='Optional output file path')
    args = parser.parse_args()

    generate_reports(args.input, args.output)
