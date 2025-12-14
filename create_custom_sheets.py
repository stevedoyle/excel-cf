#!/usr/bin/env python3
"""Create a test file with custom sheet names."""

from openpyxl import Workbook

def create_custom_sheets_file():
    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create custom sheet names
    key_sheet = wb.create_sheet('Keys', 0)
    key_sheet['A1'] = 'Alpha'
    key_sheet['A2'] = 'Beta'
    key_sheet['A3'] = 'Gamma'

    # Create Schedule sheet with some sample data
    schedule_sheet = wb.create_sheet('Schedule', 1)

    # Add headers
    headers = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri']
    for col, header in enumerate(headers, start=1):
        schedule_sheet.cell(row=1, column=col, value=header)

    # Add sample data
    sample_data = [
        ['Alpha', 'Beta', 'Gamma', 'Alpha', 'Beta'],
        ['Beta', 'Gamma', 'Alpha', 'Beta', 'Gamma'],
        ['Gamma', 'Alpha', 'Beta', 'Gamma', 'Alpha'],
    ]

    for row_idx, row_data in enumerate(sample_data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            schedule_sheet.cell(row=row_idx, column=col_idx, value=value)

    # Save the file
    filename = 'custom_sheets.xlsx'
    wb.save(filename)
    print(f"Custom sheets file created: {filename}")
    print(f"\nSheets:")
    print(f"  - Keys (formatting key)")
    print(f"  - Schedule (target sheet)")

if __name__ == '__main__':
    create_custom_sheets_file()
