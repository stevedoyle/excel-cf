#!/usr/bin/env python3
"""Fully inspect the Excel file including all sheets."""

from openpyxl import load_workbook

def inspect_full(filename):
    wb = load_workbook(filename)

    print(f"Number of sheets: {len(wb.sheetnames)}")
    print(f"Sheet names: {wb.sheetnames}\n")

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"\n{'='*60}")
        print(f"Sheet: {sheet_name}")
        print(f"{'='*60}")
        print(f"Dimensions: {ws.dimensions}")
        print(f"Max row: {ws.max_row}")
        print(f"Max column: {ws.max_column}")

        # Check for data in the entire sheet
        print(f"\nAll non-empty cells:")
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                if cell.value is not None and cell.value != '':
                    print(f"  {cell.coordinate}: '{cell.value}'")

if __name__ == '__main__':
    inspect_full('sample.xlsx')
