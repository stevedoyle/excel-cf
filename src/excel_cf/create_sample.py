#!/usr/bin/env python3
"""Create a sample Excel file with Formatting Key and Rota sheets."""

from openpyxl import Workbook

def create_sample_file():
    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create Formatting Key sheet
    key_sheet = wb.create_sheet('Formatting Key', 0)
    key_sheet['A1'] = 'H'
    key_sheet['A2'] = 'LC'
    key_sheet['A3'] = 'E'
    key_sheet['A4'] = 'T'
    key_sheet['A5'] = 'S'

    # Create Rota sheet with some sample data
    rota_sheet = wb.create_sheet('Rota', 1)

    # Add headers
    headers = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
    for col, header in enumerate(headers, start=1):
        rota_sheet.cell(row=1, column=col, value=header)

    # Add some sample data
    sample_data = [
        ['H', 'LC', 'E', 'T', 'S', 'H', 'LC'],
        ['LC', 'E', 'T', 'S', 'H', 'LC', 'E'],
        ['E', 'T', 'S', 'H', 'LC', 'E', 'T'],
        ['T', 'S', 'H', 'LC', 'E', 'T', 'S'],
        ['S', 'H', 'LC', 'E', 'T', 'S', 'H'],
    ]

    for row_idx, row_data in enumerate(sample_data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            rota_sheet.cell(row=row_idx, column=col_idx, value=value)

    # Save the file
    filename = 'sample_rota.xlsx'
    wb.save(filename)
    print(f"Sample file created: {filename}")
    print(f"\nSheets:")
    print(f"  - Formatting Key: Contains values H, LC, E, T, S in column A")
    print(f"  - Rota: Contains a 7-day rota with sample data")

def main():
    """Main entry point for the script."""
    create_sample_file()


if __name__ == '__main__':
    main()
