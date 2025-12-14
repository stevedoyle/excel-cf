#!/usr/bin/env python3
"""Verify that conditional formatting is using case-sensitive EXACT function."""

from openpyxl import load_workbook

def verify_case_sensitivity(filename):
    wb = load_workbook(filename)

    print(f"Verifying case-sensitive formatting in: {filename}\n")

    # Check Formatting Key sheet
    key_sheet = wb['Formatting Key']
    print("Formatting Key sheet - Values and colors:")
    print("-" * 60)

    for row_idx in range(1, 10):
        cell = key_sheet.cell(row=row_idx, column=1)
        value = cell.value
        fill_color = cell.fill.start_color.rgb if cell.fill.start_color else None

        if value and fill_color and fill_color not in ['00000000', '00FFFFFF', None]:
            print(f"  '{value}' -> {fill_color}")

    # Check Rota sheet conditional formatting rules
    rota_sheet = wb['Rota']
    print(f"\nRota sheet conditional formatting rules:")
    print("-" * 60)

    rule_count = 0
    for cf_range, rules in rota_sheet.conditional_formatting._cf_rules.items():
        print(f"Range: {cf_range}")
        for rule in rules:
            rule_count += 1
            if hasattr(rule, 'formula') and rule.formula:
                formula = rule.formula[0] if isinstance(rule.formula, list) else rule.formula
                print(f"  Rule {rule_count}: {formula}")
                if 'EXACT' in formula:
                    print(f"    ✓ Uses EXACT function (case-sensitive)")
                else:
                    print(f"    ✗ Does NOT use EXACT function")

    print(f"\nTotal rules: {rule_count}")

if __name__ == '__main__':
    verify_case_sensitivity('case_sensitivity_test_formatted.xlsx')
