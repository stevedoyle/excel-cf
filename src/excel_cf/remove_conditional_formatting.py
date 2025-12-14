#!/usr/bin/env python3
"""
Remove conditional formatting from an Excel file.

Usage:
    python3 remove_conditional_formatting.py <excel_filename> [sheet_name]

Arguments:
    excel_filename: Path to the Excel file
    sheet_name: (Optional) Name of the sheet to remove formatting from
                If not specified, formatting is removed from all sheets

Examples:
    # Remove formatting from all sheets
    python3 remove_conditional_formatting.py my_file.xlsx

    # Remove formatting from specific sheet only
    python3 remove_conditional_formatting.py my_file.xlsx "Rota"
"""

import sys
from openpyxl import load_workbook


def remove_conditional_formatting(filename, sheet_name=None):
    """
    Remove conditional formatting from an Excel file.

    Args:
        filename: Path to the Excel file
        sheet_name: Optional name of specific sheet. If None, all sheets are processed.

    Returns:
        Output filename if successful, None otherwise
    """
    print(f"Loading workbook: {filename}")

    try:
        wb = load_workbook(filename)
    except FileNotFoundError:
        print(f"Error: File '{filename}' not found.")
        return None
    except Exception as e:
        print(f"Error loading workbook: {e}")
        return None

    print(f"Workbook contains {len(wb.sheetnames)} sheet(s): {', '.join(wb.sheetnames)}\n")

    # Determine which sheets to process
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            print(f"Error: Sheet '{sheet_name}' not found in the workbook.")
            print(f"Available sheets: {', '.join(wb.sheetnames)}")
            return None
        sheets_to_process = [sheet_name]
    else:
        sheets_to_process = wb.sheetnames

    # Remove conditional formatting from specified sheets
    total_rules_removed = 0

    for sheet in sheets_to_process:
        ws = wb[sheet]

        # Count existing rules
        rule_count = sum(len(rules) for rules in ws.conditional_formatting._cf_rules.values())

        if rule_count > 0:
            print(f"Sheet '{sheet}':")
            print(f"  - Found {rule_count} conditional formatting rule(s)")

            # Clear all conditional formatting
            ws.conditional_formatting._cf_rules.clear()

            print(f"  ✓ Removed all conditional formatting rules")
            total_rules_removed += rule_count
        else:
            print(f"Sheet '{sheet}':")
            print(f"  - No conditional formatting found")

        print()

    # Save the workbook
    if total_rules_removed > 0:
        output_filename = filename.replace('.xlsx', '_no_cf.xlsx')
        wb.save(output_filename)

        print("=" * 60)
        print(f"✓ Successfully removed {total_rules_removed} rule(s)")
        print(f"✓ Saved to: {output_filename}")
        print("=" * 60)

        return output_filename
    else:
        print("=" * 60)
        print("No conditional formatting found to remove.")
        print("No output file created.")
        print("=" * 60)
        return None


def main():
    """Main entry point for the script."""
    if len(sys.argv) < 2:
        print("Usage: python3 remove_conditional_formatting.py <excel_filename> [sheet_name]")
        print("\nArguments:")
        print("  excel_filename: Path to the Excel file")
        print("  sheet_name:     (Optional) Name of the sheet to remove formatting from")
        print("                  If not specified, formatting is removed from all sheets")
        print("\nExamples:")
        print("  # Remove formatting from all sheets")
        print("  python3 remove_conditional_formatting.py my_file.xlsx")
        print("\n  # Remove formatting from specific sheet only")
        print('  python3 remove_conditional_formatting.py my_file.xlsx "Rota"')
        sys.exit(1)

    filename = sys.argv[1]
    sheet_name = sys.argv[2] if len(sys.argv) > 2 else None

    if sheet_name:
        print(f"Mode: Removing conditional formatting from sheet '{sheet_name}' only\n")
    else:
        print("Mode: Removing conditional formatting from ALL sheets\n")

    remove_conditional_formatting(filename, sheet_name)


if __name__ == '__main__':
    main()
