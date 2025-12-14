#!/usr/bin/env python3
"""Create a test file with pre-colored formatting key."""

from openpyxl import Workbook
from openpyxl.styles import PatternFill

def create_colored_key_file():
    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create Formatting Key sheet with custom colors
    key_sheet = wb.create_sheet('Formatting Key', 0)

    # Add values with custom colors
    values_and_colors = [
        ('Morning', 'FFFFE599'),    # Light yellow/gold
        ('Afternoon', 'FFBDD7EE'),  # Light blue
        ('Evening', 'FFC5E0B4'),    # Light green
        ('Night', 'FFD0CECE'),      # Light gray
        ('Off', 'FFF4B084'),        # Light orange
    ]

    for row_idx, (value, color) in enumerate(values_and_colors, start=1):
        cell = key_sheet.cell(row=row_idx, column=1, value=value)
        fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
        cell.fill = fill

    # Create Rota sheet with some sample data
    rota_sheet = wb.create_sheet('Rota', 1)

    # Add headers
    headers = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
    for col, header in enumerate(headers, start=1):
        rota_sheet.cell(row=1, column=col, value=header)

    # Add sample data
    sample_data = [
        ['Morning', 'Afternoon', 'Evening', 'Night', 'Off'],
        ['Afternoon', 'Evening', 'Night', 'Off', 'Morning'],
        ['Evening', 'Night', 'Off', 'Morning', 'Afternoon'],
    ]

    for row_idx, row_data in enumerate(sample_data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            rota_sheet.cell(row=row_idx, column=col_idx, value=value)

    # Save the file
    filename = 'pre_colored.xlsx'
    wb.save(filename)
    print(f"Pre-colored file created: {filename}")
    print(f"\nFormatting Key with custom colors:")
    for value, color in values_and_colors:
        print(f"  {value} -> {color}")

if __name__ == '__main__':
    create_colored_key_file()
