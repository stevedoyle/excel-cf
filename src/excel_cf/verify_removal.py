#!/usr/bin/env python3
"""Verify that conditional formatting was removed but cell colors preserved."""

from openpyxl import load_workbook

def verify_removal(filename):
    wb = load_workbook(filename)

    print(f"Verifying file: {filename}\n")

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        # Check conditional formatting
        rule_count = sum(len(rules) for rules in ws.conditional_formatting._cf_rules.values())

        print(f"Sheet: {sheet_name}")
        print(f"  Conditional formatting rules: {rule_count}")

        # Check for direct cell fill colors in Formatting Key sheet
        if sheet_name == 'Formatting Key':
            print(f"  Direct cell fill colors in column A:")
            for row_idx in range(1, 10):
                cell = ws.cell(row=row_idx, column=1)
                value = cell.value
                fill_color = cell.fill.start_color.rgb if cell.fill.start_color else None

                if value and fill_color and fill_color not in ['00000000', '00FFFFFF', None]:
                    print(f"    Row {row_idx}: '{value}' -> {fill_color} (PRESERVED)")

        # Check data preservation
        if sheet_name == 'Rota':
            print(f"  Data sample (row 2):")
            row_data = []
            for col_idx in range(1, 8):
                cell = ws.cell(row=2, column=col_idx)
                value = cell.value if cell.value else ''
                row_data.append(str(value))
            print(f"    {' | '.join(row_data)}")

        print()

def main():
    """Main entry point for the script."""
    import sys

    if len(sys.argv) < 2:
        filename = 'sample_rota_formatted_no_cf.xlsx'
        print(f"Using default filename: {filename}")
    else:
        filename = sys.argv[1]

    verify_removal(filename)


if __name__ == '__main__':
    main()
