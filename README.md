# Excel Conditional Formatting Tools

A Python package for managing conditional formatting in Excel files.

## Installation

### From PyPI (when published)
```bash
pip install excel-cf
```

### From Source
```bash
# Clone the repository
git clone https://github.com/stephendoyle/excel-cf.git
cd excel-cf

# Install in development mode
pip install -e .

# Or install normally
pip install .
```

### Development Installation
```bash
# Install with development dependencies
pip install -e ".[dev]"
```

## Available Commands

After installation, the following commands are available:

1. **excel-cf-apply** - Apply color-coded conditional formatting based on a formatting key
2. **excel-cf-remove** - Remove conditional formatting from sheets
3. **excel-cf-create-sample** - Generate a sample Excel file for testing
4. **excel-cf-verify** - Verify formatting was applied correctly
5. **excel-cf-verify-removal** - Verify formatting was removed correctly

## Requirements

- Python 3.8 or higher
- openpyxl library (automatically installed)

## Usage

```bash
excel-cf-apply <excel_filename> [options]
```

### Command Line Options

- `--key-sheet NAME` - Name of the sheet containing formatting key values (default: "Legend")
- `--target-sheet NAME` - Name of the sheet to apply formatting to (default: "Rota")
- `--use-existing-colors` - Use existing cell colors from the key sheet instead of applying new colors from the palette

### Excel File Structure

Your Excel file must have exactly two sheets:

1. **Legend sheet** (default name: "Legend") - Contains the list of unique values in columns A-C (the script reads all non-empty cells in these columns)
2. **Target sheet** (default name: "Rota") - The sheet where conditional formatting will be applied

### Examples

```bash
# Use default sheet names ("Legend" and "Rota")
excel-cf-apply my_rota.xlsx

# Specify custom sheet names
excel-cf-apply my_file.xlsx --key-sheet "Keys" --target-sheet "Schedule"

# Use existing colors from the key sheet (preserves manual color choices)
excel-cf-apply my_file.xlsx --use-existing-colors

# Combine custom sheet names with existing colors
excel-cf-apply my_file.xlsx --key-sheet "Formatting Key" --use-existing-colors
```

This will create a new file called `<filename>_formatted.xlsx` with conditional formatting applied.

## How It Works

1. The script reads all non-empty cells from columns A-C of the Legend sheet
2. Each unique value is assigned a distinct color from a predefined palette
3. **Color coding is applied directly to the Legend sheet** - Each cell containing a unique value is filled with its assigned color, maintaining the original cell positions (within columns A-C)
4. **Case-sensitive conditional formatting rules are applied to the ENTIRE target sheet** - Uses Excel's EXACT function for case-sensitive matching. The full Excel range (A1:XFD1048576) is covered, so any cell anywhere in the sheet exactly matching a value from the Legend will be colored accordingly
5. **All existing data in the target sheet is preserved** - Only conditional formatting is added, no data is modified
6. The formatted workbook is saved as `<original_filename>_formatted.xlsx`

## Color Palette

The script uses 25 distinct colors:
- Light green, Light blue, Light yellow, Light red, Light purple
- Light coral, Light cyan, Light amber, Light lavender, Light lime
- And more...

If you have more than 25 unique values, colors will be reused.

## Creating a Sample File

A sample file generator is included:

```bash
excel-cf-create-sample
```

This creates `sample_rota.xlsx` with:
- Formatting Key sheet containing: H, LC, E, T, S
- Rota sheet with a 7-day schedule using these values

## Features

- **Case-sensitive formatting** using Excel's EXACT function
- **Flexible color management** - Use predefined palette or preserve existing custom colors
- Applies conditional formatting to the entire sheet (all 1,048,576 rows and XFD columns)
- No range limitations - formatting works anywhere in the sheet
- Clears any existing conditional formatting before applying new rules
- Provides detailed output showing which colors are assigned to which values
- Error handling for missing files or sheets

## Notes

- The original file is not modified; a new "_formatted" file is created
- **Legend sheet reads columns A-C only** - The script reads values from all non-empty cells in columns A, B, and C of the Legend sheet. You can organize your legend across these three columns in any layout
- Values in columns beyond C (D, E, F, etc.) are ignored
- Empty cells in columns A-C are ignored
- **Duplicate values** - If the same value appears in multiple cells, only the first occurrence is used (and colored)
- **Values are case-sensitive** - The formatting uses Excel's EXACT function, so "H", "h", and "H" are treated as completely different values and will get different colors
- The Legend sheet acts as a visual legend showing which color represents each value
- All existing data in both sheets is preserved
- Sheet names can be customized using command line options
- **Color behavior:**
  - By default, colors from the predefined palette are assigned to each value
  - With `--use-existing-colors`, the script preserves any colors you've manually applied to cells in the Legend sheet (columns A-C)
  - If `--use-existing-colors` is used but no colors exist, the script falls back to palette colors
  - This allows you to customize colors by manually coloring cells in the Legend sheet before running the script
  - Colors are applied to cells at their original positions in the Legend sheet

## Removing Conditional Formatting

### Script: `remove_conditional_formatting.py`

Remove conditional formatting from an Excel file while preserving all data and direct cell formatting.

**Usage:**
```bash
# Remove formatting from all sheets
excel-cf-remove <excel_filename>

# Remove formatting from specific sheet only
excel-cf-remove <excel_filename> <sheet_name>
```

**Examples:**
```bash
# Remove from all sheets
excel-cf-remove my_file.xlsx

# Remove from "Rota" sheet only
excel-cf-remove my_file.xlsx "Rota"
```

**Features:**
- Removes conditional formatting rules from specified sheet(s)
- Preserves all cell data and values
- Preserves direct cell formatting (fill colors, fonts, etc.)
- Creates output file with `_no_cf` suffix
- Provides detailed summary of rules removed
- Error handling for missing files or sheets

**Important:**
- Only conditional formatting is removed
- Direct cell fill colors (like in the Formatting Key sheet) are preserved
- All data remains intact

## Verification

Verification scripts are included to check formatting operations:

**After applying formatting:**
```bash
excel-cf-verify [filename]
```

**After removing formatting:**
```bash
excel-cf-verify-removal [filename]
```

These will show:
- Colors applied to each value in the Formatting Key sheet
- Number of conditional formatting rules in each sheet
- Sample of preserved data from the Rota sheet
