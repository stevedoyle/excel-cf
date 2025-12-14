#!/usr/bin/env python3
"""
Apply conditional formatting to an Excel file based on a formatting key.

Usage:
    python3 apply_conditional_formatting.py <excel_filename> [options]

    Options:
        --key-sheet NAME      Name of the formatting key sheet (default: "Legend")
        --target-sheet NAME   Name of the sheet to apply formatting to (default: "Rota")

The Excel file must have two sheets:
- Legend sheet: Column A contains the list of unique values
- Target sheet: The sheet where conditional formatting will be applied
"""

import sys
import argparse
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle


def get_color_palette():
    """Return a list of distinct colors for conditional formatting."""
    return [
        'FFB6D7A8',  # Light green
        'FFA4C2F4',  # Light blue
        'FFFFD966',  # Light yellow
        'FFFF9999',  # Light red
        'FFD5A6BD',  # Light purple
        'FFFBB4AE',  # Light coral
        'FFB3E5FC',  # Light cyan
        'FFFFE082',  # Light amber
        'FFCE93D8',  # Light lavender
        'FFC5E1A5',  # Light lime
        'FF90CAF9',  # Light sky blue
        'FFFFA726',  # Orange
        'FFEF5350',  # Red
        'FFAB47BC',  # Purple
        'FF26A69A',  # Teal
        'FFEC407A',  # Pink
        'FF42A5F5',  # Blue
        'FF66BB6A',  # Green
        'FFFFCA28',  # Amber
        'FF8D6E63',  # Brown
        'FF80CBC4',  # Teal light
        'FFA5D6A7',  # Green light
        'FFFFE0B2',  # Orange light
        'FFEF9A9A',  # Red light
        'FFCE93D8',  # Purple light
    ]


def read_formatting_key(worksheet):
    """
    Read unique values from columns A-C in the Legend sheet.

    Returns:
        Tuple of (values_list, positions_list) where positions are (row, col) tuples
    """
    values = []
    positions = []

    # Iterate through columns A-C only (columns 1-3)
    for row in worksheet.iter_rows(min_col=1, max_col=3):
        for cell in row:
            if cell.value is not None and cell.value != '':
                value = str(cell.value)
                # Only add if not already in the list (keep first occurrence)
                if value not in values:
                    values.append(value)
                    positions.append((cell.row, cell.column))

    return values, positions


def read_existing_colors(worksheet, positions):
    """
    Read existing fill colors from cells at specified positions.

    Args:
        worksheet: The worksheet to read from
        positions: List of (row, col) tuples indicating cell positions

    Returns:
        Dictionary mapping index to color hex string, or None if no color
    """
    colors_map = {}
    for idx, (row, col) in enumerate(positions):
        cell = worksheet.cell(row=row, column=col)
        if cell.fill and cell.fill.start_color:
            try:
                # Get the RGB value
                color = cell.fill.start_color.rgb
                if color is not None:
                    # Convert to string if it's not already
                    color_str = str(color) if not isinstance(color, str) else color
                    # Validate it's a proper hex color (8 characters, starts with FF or alphanumeric)
                    if (len(color_str) == 8 and
                        all(c in '0123456789ABCDEFabcdef' for c in color_str) and
                        color_str not in ['00000000', 'FFFFFFFF']):
                        colors_map[idx] = color_str.upper()
            except (AttributeError, ValueError, TypeError):
                # Skip cells with invalid color data
                continue
    return colors_map


def apply_conditional_formatting(filename, key_sheet_name='Legend', target_sheet_name='Rota',
                                use_existing_colors=False):
    """
    Apply conditional formatting to the target sheet based on values
    from the formatting key sheet.

    Args:
        filename: Path to the Excel file
        key_sheet_name: Name of the sheet containing formatting key values (default: 'Legend')
        target_sheet_name: Name of the sheet to apply formatting to (default: 'Rota')
        use_existing_colors: If True, use existing cell colors from key sheet (default: False)
    """
    print(f"Loading workbook: {filename}")
    print(f"Key sheet: '{key_sheet_name}'")
    print(f"Target sheet: '{target_sheet_name}'")
    if use_existing_colors:
        print(f"Mode: Using existing colors from '{key_sheet_name}' sheet")

    try:
        wb = load_workbook(filename)
    except FileNotFoundError:
        print(f"Error: File '{filename}' not found.")
        return None
    except Exception as e:
        print(f"Error loading workbook: {e}")
        return None

    # Check for required sheets
    if key_sheet_name not in wb.sheetnames:
        print(f"Error: '{key_sheet_name}' sheet not found in the workbook.")
        print(f"Available sheets: {wb.sheetnames}")
        return None

    if target_sheet_name not in wb.sheetnames:
        print(f"Error: '{target_sheet_name}' sheet not found in the workbook.")
        print(f"Available sheets: {wb.sheetnames}")
        return None

    # Read formatting key values and their positions
    key_sheet = wb[key_sheet_name]
    unique_values, cell_positions = read_formatting_key(key_sheet)

    if not unique_values:
        print(f"Warning: No values found in '{key_sheet_name}' sheet.")
        return None

    # Get the target sheet
    target_sheet = wb[target_sheet_name]

    # Determine which colors to use
    palette_colors = get_color_palette()
    existing_colors = {}

    if use_existing_colors:
        # Try to read existing colors from the key sheet
        existing_colors = read_existing_colors(key_sheet, cell_positions)
        if existing_colors:
            print(f"\nFound {len(existing_colors)} existing color(s) in '{key_sheet_name}' sheet")
        else:
            print(f"\nNo existing colors found in '{key_sheet_name}' sheet, using palette colors")

    # Build final color mapping
    colors_to_use = []
    print(f"\nFound {len(unique_values)} unique values in Formatting Key:")
    for i, value in enumerate(unique_values):
        if use_existing_colors and i in existing_colors:
            # Use existing color
            color = existing_colors[i]
            colors_to_use.append(color)
            print(f"  {i+1}. '{value}' -> {color} (existing)")
        else:
            # Use palette color
            color_idx = i % len(palette_colors)
            color = palette_colors[color_idx]
            colors_to_use.append(color)
            print(f"  {i+1}. '{value}' -> {color} (palette)")

    # Apply color coding to the Legend sheet (only if not using existing colors)
    if not use_existing_colors:
        print(f"\nApplying color coding to '{key_sheet_name}' sheet...")
        for i, (value, (row, col)) in enumerate(zip(unique_values, cell_positions)):
            fill = PatternFill(start_color=colors_to_use[i],
                              end_color=colors_to_use[i],
                              fill_type='solid')

            # Apply fill color to the cell at its original position
            cell = key_sheet.cell(row=row, column=col)
            cell.fill = fill
    else:
        print(f"\nPreserving existing colors in '{key_sheet_name}' sheet...")

    # Clear existing conditional formatting on target sheet
    target_sheet.conditional_formatting._cf_rules.clear()

    # Apply conditional formatting for each unique value
    print(f"Applying conditional formatting to '{target_sheet_name}' sheet...")
    print(f"Range: Entire sheet (A1:XFD1048576)")
    print(f"Note: Formatting is CASE-SENSITIVE (uses EXACT function)")
    print(f"Note: Existing data in '{target_sheet_name}' sheet will be preserved")

    for i, value in enumerate(unique_values):
        fill = PatternFill(start_color=colors_to_use[i],
                          end_color=colors_to_use[i],
                          fill_type='solid')

        # Create a case-sensitive rule using EXACT function
        # EXACT is case-sensitive, unlike regular equality
        # Need to escape double quotes in the value
        escaped_value = value.replace('"', '""')
        dxf = DifferentialStyle(fill=fill)
        rule = Rule(type='expression', dxf=dxf, stopIfTrue=False)
        # Use INDIRECT("RC",FALSE) to reference the current cell in R1C1 notation
        rule.formula = [f'EXACT(INDIRECT("RC",FALSE),"{escaped_value}")']

        # Apply the rule to the entire target sheet (Excel's maximum range)
        range_string = 'A1:XFD1048576'
        target_sheet.conditional_formatting.add(range_string, rule)

    # Save the workbook
    output_filename = filename.replace('.xlsx', '_formatted.xlsx')
    wb.save(output_filename)

    print(f"\n✓ Conditional formatting applied successfully!")
    print(f"✓ Saved to: {output_filename}")

    return output_filename


def main():
    """Main entry point for the script."""
    parser = argparse.ArgumentParser(
        description='Apply conditional formatting to an Excel file based on a formatting key.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Use default sheet names
  python3 apply_conditional_formatting.py my_file.xlsx

  # Specify custom sheet names
  python3 apply_conditional_formatting.py my_file.xlsx --key-sheet "Keys" --target-sheet "Schedule"

Notes:
  - The formatting key sheet must have values in column A
  - Conditional formatting is case-sensitive (uses EXACT function)
  - Applies to entire target sheet (A1:XFD1048576)
        """)

    parser.add_argument('filename',
                       help='Path to the Excel file')
    parser.add_argument('--key-sheet',
                       default='Legend',
                       help='Name of the sheet containing formatting key values (default: "Legend")')
    parser.add_argument('--target-sheet',
                       default='Rota',
                       help='Name of the sheet to apply formatting to (default: "Rota")')
    parser.add_argument('--use-existing-colors',
                       action='store_true',
                       help='Use existing cell colors from the key sheet instead of applying new colors')

    args = parser.parse_args()

    apply_conditional_formatting(args.filename, args.key_sheet, args.target_sheet, args.use_existing_colors)


if __name__ == '__main__':
    main()
