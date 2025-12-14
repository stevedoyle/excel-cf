#!/usr/bin/env python3
"""Create a test file to verify case-sensitive conditional formatting."""

from openpyxl import Workbook

def create_case_test_file():
    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create Formatting Key sheet with case-sensitive values
    key_sheet = wb.create_sheet('Formatting Key', 0)
    key_sheet['A1'] = 'Test'
    key_sheet['A2'] = 'test'
    key_sheet['A3'] = 'TEST'
    key_sheet['A4'] = 'TeSt'

    # Create Rota sheet with mixed case data
    rota_sheet = wb.create_sheet('Rota', 1)

    # Add headers
    headers = ['Column 1', 'Column 2', 'Column 3', 'Column 4']
    for col, header in enumerate(headers, start=1):
        rota_sheet.cell(row=1, column=col, value=header)

    # Add test data with different cases
    test_data = [
        ['Test', 'test', 'TEST', 'TeSt'],
        ['test', 'TEST', 'TeSt', 'Test'],
        ['TEST', 'TeSt', 'Test', 'test'],
        ['TeSt', 'Test', 'test', 'TEST'],
    ]

    for row_idx, row_data in enumerate(test_data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            rota_sheet.cell(row=row_idx, column=col_idx, value=value)

    # Save the file
    filename = 'case_sensitivity_test.xlsx'
    wb.save(filename)
    print(f"Case sensitivity test file created: {filename}")
    print(f"\nFormatting Key values:")
    print(f"  - Test")
    print(f"  - test")
    print(f"  - TEST")
    print(f"  - TeSt")
    print(f"\nEach should get a different color when formatted.")

if __name__ == '__main__':
    create_case_test_file()
