import sys
import os
import re
import csv
import shutil
import glob
import argparse
import pandas as pd
import openpyxl as op
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule
from tqdm import tqdm

def apply_zebra_stripes(sheet, start_row, end_row, end_col_letter):
    """Applies a light gray zebra stripe to even rows."""
    if not sheet: return
    gray_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    dxf = DifferentialStyle(fill=gray_fill)
    rule = Rule(type="expression", dxf=dxf, stopIfTrue=True)
    rule.formula = ["MOD(ROW(), 2)=0"]
    range_str = f"A{start_row}:{end_col_letter}{end_row}"
    sheet.conditional_formatting.add(range_str, rule)

def convert_file(csv_path, template_path, log_file):
    try:
        # Read CSV Raw
        with open(csv_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()

        # Parse Metadata (First 2 lines)
        client_name, hmis_id = "UNKNOWN", "N/A"
        if len(lines) > 1:
            row1 = lines[0].split(',')
            if len(row1) > 1: client_name = row1[1].strip()
            
            row2 = lines[1].split(',')
            if len(row2) > 1: hmis_id = row2[1].strip()

        # Find Header
        header_row = -1
        for i, line in enumerate(lines):
            if "Date,Staff,Note" in line:
                header_row = i
                break
        
        if header_row == -1:
            return False, "Header not found"

        # Load Data
        df = pd.read_csv(csv_path, skiprows=header_row, encoding='utf-8')
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
        df = df.dropna(subset=['Date'])
        df = df.sort_values(by='Date', ascending=False)
        df['Date'] = df['Date'].dt.date

        # Prepare Output
        output_path = str(csv_path).replace("_CASENOTES_extracted.csv", ".xlsx")
        shutil.copy2(template_path, output_path)

        wb = op.load_workbook(output_path)

        # Update Profile
        if 'Profile' in wb.sheetnames:
            ws_prof = wb['Profile']
            ws_prof.cell(row=1, column=2, value=client_name) # B1
            ws_prof.cell(row=3, column=2, value=hmis_id)     # B3
            apply_zebra_stripes(ws_prof, 1, 15, 'E')

        # Update Case Notes
        if 'Case Notes' in wb.sheetnames:
            ws_notes = wb['Case Notes']
            ws_notes.delete_rows(2, ws_notes.max_row) # Clear dummy data

            for r_idx, row in enumerate(df.values.tolist(), 2):
                for c_idx, val in enumerate(row, 1):
                    ws_notes.cell(row=r_idx, column=c_idx, value=val)

            ws_notes.column_dimensions['A'].width = 12
            ws_notes.column_dimensions['B'].width = 15
            ws_notes.column_dimensions['C'].width = 70
            apply_zebra_stripes(ws_notes, 2, len(df)+10, 'C')

        wb.save(output_path)
        return True, ""

    except Exception as e:
        return False, str(e)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--dir', required=True)
    parser.add_argument('--template', required=True)
    parser.add_argument('--log', required=False)
    args = parser.parse_args()

    files = [f for f in glob.glob(os.path.join(args.dir, '**', '*_CASENOTES_extracted.csv'), recursive=True)]
    
    if not files:
        print("  No extracted CSV files found.")
        return

    success_cnt = 0
    for csv_file in tqdm(files, desc="Generating Excel", unit="file"):
        success, err = convert_file(csv_file, args.template, args.log)
        if success:
            success_cnt += 1
        else:
            if args.log:
                with open(args.log, 'a') as f: f.write(f"[XLSX Error] {os.path.basename(csv_file)}: {err}\n")

    print(f"  Successfully created {success_cnt} Excel workbooks.")

if __name__ == "__main__":
    main()
