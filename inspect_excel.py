#!/usr/bin/env python3
"""Inspect the contents of the Excel file."""

from openpyxl import load_workbook

def inspect_excel(filename):
    wb = load_workbook(filename)
    ws = wb.active

    print(f"Sheet name: {ws.title}")
    print(f"Max row: {ws.max_row}")
    print(f"Max column: {ws.max_column}")
    print(f"\nFirst 20 rows of data:\n")

    # Print column headers
    print("Row | A | B | C | D | E | F | G | H |")
    print("-" * 60)

    for row_idx in range(1, min(21, ws.max_row + 1)):
        row_data = []
        for col_idx in range(1, 9):  # Columns A-H
            cell = ws.cell(row=row_idx, column=col_idx)
            value = cell.value
            if value is None:
                value = ''
            row_data.append(str(value)[:10])

        print(f"{row_idx:3} | {' | '.join(row_data)} |")

if __name__ == '__main__':
    inspect_excel('sample.xlsx')
