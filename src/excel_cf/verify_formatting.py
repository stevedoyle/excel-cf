#!/usr/bin/env python3
"""Verify that formatting was applied correctly."""

from openpyxl import load_workbook

def verify_formatting(filename):
    wb = load_workbook(filename)

    # Check Formatting Key sheet
    key_sheet = wb['Formatting Key']
    print("Formatting Key sheet - Column A cell colors:")
    print("-" * 50)

    for row_idx in range(1, 10):
        cell = key_sheet.cell(row=row_idx, column=1)
        value = cell.value
        fill_color = cell.fill.start_color.rgb if cell.fill.start_color else 'No color'

        if value:
            print(f"  Row {row_idx}: '{value}' -> {fill_color}")

    # Check Rota sheet conditional formatting
    rota_sheet = wb['Rota']
    print(f"\nRota sheet conditional formatting rules:")
    print("-" * 50)
    print(f"  Number of rules: {len(rota_sheet.conditional_formatting._cf_rules)}")

    for cf_range, rules in rota_sheet.conditional_formatting._cf_rules.items():
        print(f"  Range: {cf_range}")
        print(f"  Rules: {len(rules)} rule(s)")

    # Check data preservation
    print(f"\nRota sheet data (first 5 rows):")
    print("-" * 50)
    for row_idx in range(1, 6):
        row_data = []
        for col_idx in range(1, 8):
            cell = rota_sheet.cell(row=row_idx, column=col_idx)
            value = cell.value if cell.value else ''
            row_data.append(str(value))
        print(f"  Row {row_idx}: {' | '.join(row_data)}")

def main():
    """Main entry point for the script."""
    import sys

    if len(sys.argv) < 2:
        filename = 'sample_rota_formatted.xlsx'
        print(f"Using default filename: {filename}")
    else:
        filename = sys.argv[1]

    verify_formatting(filename)


if __name__ == '__main__':
    main()
