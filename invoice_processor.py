# invoice_processor.py
import pandas as pd
import os
import json
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

def process_invoice(input_path, uploader_name="Unknown", output_base_dir="output", custom_prefix=None):
    """
    Processes the uploaded DDR file and returns path to the generated INVOICED_DDR.xlsx file and a log entry dict.
    """

    TRACK_FILE = "invoice_tracker.json"
    GROUP_COLUMNS = ['DATE', 'DEPOT', 'OMC', 'PRODUCT']
    SUMMARY_TOTAL_COLUMNS = ['QUANTITY', 'AMOUNT']

    # 1) Read input
    # Automatically detect the only sheet in the uploaded file
    excel_file = pd.ExcelFile(input_path)
    if len(excel_file.sheet_names) != 1:
        raise ValueError(
            f"Expected exactly one sheet, but found {len(excel_file.sheet_names)}: {excel_file.sheet_names}"
    )

    sheet_name = excel_file.sheet_names[0]
    df = pd.read_excel(excel_file, sheet_name=sheet_name, dtype=str)

    if 'DATE' not in df.columns:
        raise ValueError("Input file must contain a 'DATE' column.")
    date_str_series = df['DATE'].copy()
    df['DATE_TMP'] = pd.to_datetime(df['DATE'], errors='coerce')
    valid_dates = df['DATE_TMP'].dropna()
    if valid_dates.empty:
        raise ValueError("No valid DATE values found in 'DATE' column.")

    # 2) Determine period from earliest date (user requested)
    first_date = valid_dates.min()
    year_str = first_date.strftime("%Y")
    month_str = first_date.strftime("%m")   # numeric month for prefix
    month_name = first_date.strftime("%b")  # short name for folder

    if custom_prefix:
        INVOICE_PREFIX = custom_prefix
    else:
        INVOICE_PREFIX = f"JE/INV/{year_str}/{month_str}"
    output_folder = os.path.join(output_base_dir, f"Invoices_{year_str}_{month_str}")
    os.makedirs(output_folder, exist_ok=True)
    OUTPUT_FILE = os.path.join(output_folder, "INVOICED_DDR.xlsx")

    # 3) Load or init tracker
    if os.path.exists(TRACK_FILE):
        with open(TRACK_FILE, "r") as f:
            tracker = json.load(f)
    else:
        tracker = {}

    start_number = 1 if INVOICE_PREFIX not in tracker else tracker[INVOICE_PREFIX] + 1

    # 4) Grouping and invoice assign
    # ensure grouping columns exist
    for c in GROUP_COLUMNS:
        if c not in df.columns:
            raise ValueError(f"Missing grouping column: {c}")

    df = df.sort_values(by=GROUP_COLUMNS).reset_index(drop=True)
    # create a group key (string)
    df['GROUP_KEY'] = df[GROUP_COLUMNS].astype(str).agg('|'.join, axis=1)
    unique_groups = df['GROUP_KEY'].unique()
    invoice_map = {}
    for i, group in enumerate(unique_groups, start=start_number):
        invoice_map[group] = f"{INVOICE_PREFIX}/{i:04d}"

    df['INVOICE NO'] = df['GROUP_KEY'].map(invoice_map)

    # restore date string format unchanged
    df['DATE'] = date_str_series

    # 5) Build summary sheet: first row per group + totals for QUANTITY & AMOUNT
    # Make numeric copies for aggregation
    df_summary_calc = df.copy()
    for col in SUMMARY_TOTAL_COLUMNS:
        if col in df_summary_calc.columns:
            df_summary_calc[col] = pd.to_numeric(df_summary_calc[col], errors='coerce').fillna(0)
        else:
            # If missing column, create it with zeros
            df_summary_calc[col] = 0

    # group totals
    totals = df_summary_calc.groupby(GROUP_COLUMNS, as_index=False)[SUMMARY_TOTAL_COLUMNS].sum()

    # first rows (keep other columns)
    first_rows = df.drop_duplicates(subset=GROUP_COLUMNS, keep='first').reset_index(drop=True)

    # merge totals into first rows
    summary_final = pd.merge(
        first_rows,
        totals,
        on=GROUP_COLUMNS,
        how='left',
        suffixes=('', '_TOTAL')
    )

    # Ensure summary has INVOICE NO
    # We already assigned invoice numbers to all rows, so first_rows has INVOICE NO
    # For safety:
    if 'INVOICE NO' not in summary_final.columns:
        summary_final['INVOICE NO'] = summary_final[GROUP_COLUMNS].astype(str).agg('|'.join, axis=1).map(invoice_map)

    # 6) Save both sheets to Excel
    with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name="INVOICED_DDR", index=False)
        summary_final.to_excel(writer, sheet_name="SUMMARY", index=False)

    # 7) Update tracker
    tracker[INVOICE_PREFIX] = start_number + len(unique_groups) - 1
    with open(TRACK_FILE, "w") as f:
        json.dump(tracker, f, indent=4)

    # 8) Run log
    log_entry = {
        "Uploader": uploader_name,
        "Input File": os.path.basename(input_path),
        "Output File": os.path.abspath(OUTPUT_FILE),
        "Date Run": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Prefix": INVOICE_PREFIX,
        "Invoices Generated": int(len(unique_groups))
    }
    run_log_csv = os.path.join(output_base_dir, "run_log.csv")
    if os.path.exists(run_log_csv):
        old = pd.read_csv(run_log_csv)
        new = pd.DataFrame([log_entry])
        pd.concat([old, new], ignore_index=True).to_csv(run_log_csv, index=False)
    else:
        pd.DataFrame([log_entry]).to_csv(run_log_csv, index=False)

    # 9) Apply formatting with openpyxl (Century Gothic 10, bold headers, borders, auto-width)
    wb = load_workbook(OUTPUT_FILE)
    font_header = Font(name='Century Gothic', size=10, bold=True)
    font_body = Font(name='Century Gothic', size=10)
    align_center = Alignment(horizontal='center', vertical='center')
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    def format_sheet(ws):
        # header row formatting
        max_col = ws.max_column
        max_row = ws.max_row
        for r in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in r:
                # set fonts and basic alignment
                cell.font = font_body
                cell.alignment = align_center
                cell.border = thin_border
        # header bold + fill
        for cell in ws[1]:
            cell.font = font_header
            cell.fill = header_fill
        # autofit columns
        for col in ws.columns:
            max_length = max((len(str(cell.value)) if cell.value is not None else 0) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max_length + 2

    for sheetname in wb.sheetnames:
        ws = wb[sheetname]
        format_sheet(ws)

    # Add number formatting for QUANTITY and AMOUNT in SUMMARY (if present)
    if 'SUMMARY' in wb.sheetnames:
        ws = wb['SUMMARY']
        # find columns by header name
        headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        for col_name in SUMMARY_TOTAL_COLUMNS:
            if col_name in headers:
                idx = headers.index(col_name) + 1
                for row in ws.iter_rows(min_row=2, min_col=idx, max_col=idx):
                    for cell in row:
                        cell.number_format = '#,##0.00'

    wb.save(OUTPUT_FILE)

    # Track the final invoice number assigned for this prefix
    last_invoice_number = tracker[INVOICE_PREFIX]

    # Include invoice tracking info for the tracker system
    log_entry["invoice_prefix"] = INVOICE_PREFIX
    log_entry["last_invoice_number"] = last_invoice_number

    return os.path.abspath(OUTPUT_FILE), log_entry

