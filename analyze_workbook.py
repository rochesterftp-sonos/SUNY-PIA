import openpyxl
import json
import sys

WORKBOOK_PATH = "/Users/davidchambers/ClaudeCode/SUNY-PIA/Teams Calling SUNY FMCC BUDGETARY WORKSHEET_v28_02132026.xlsx"

def analyze_workbook(path):
    # Load twice: once for values, once for formulas
    wb_values = openpyxl.load_workbook(path, data_only=True)
    wb_formulas = openpyxl.load_workbook(path, data_only=False)

    print("=" * 100)
    print(f"WORKBOOK: {path}")
    print("=" * 100)

    sheet_names = wb_values.sheetnames
    print(f"\nTotal sheets: {len(sheet_names)}")
    print(f"Sheet names: {sheet_names}")

    for idx, sheet_name in enumerate(sheet_names):
        ws_val = wb_values[sheet_name]
        ws_form = wb_formulas[sheet_name]

        print("\n" + "#" * 100)
        print(f"SHEET {idx + 1}: \"{sheet_name}\"")
        print("#" * 100)

        # Dimensions
        print(f"\n  Dimensions (used range): {ws_val.dimensions}")
        print(f"  Min row: {ws_val.min_row}, Max row: {ws_val.max_row}")
        print(f"  Min col: {ws_val.min_column}, Max col: {ws_val.max_column}")

        # Sheet properties
        print(f"  Sheet state: {ws_val.sheet_state}")
        if ws_val.sheet_properties.tabColor:
            print(f"  Tab color: {ws_val.sheet_properties.tabColor.rgb}")

        # Merged cells
        merged = list(ws_val.merged_cells.ranges)
        print(f"\n  Merged cell ranges ({len(merged)}):")
        if merged:
            for m in merged:
                print(f"    {m}")
        else:
            print("    (none)")

        # Column widths
        print(f"\n  Column dimensions:")
        for col_letter, col_dim in ws_val.column_dimensions.items():
            w = col_dim.width
            hidden = col_dim.hidden
            if w is not None or hidden:
                print(f"    Column {col_letter}: width={w}, hidden={hidden}")

        # Row heights
        print(f"\n  Row dimensions (non-default):")
        row_dim_count = 0
        for row_num, row_dim in ws_val.row_dimensions.items():
            h = row_dim.height
            hidden = row_dim.hidden
            if h is not None or hidden:
                print(f"    Row {row_num}: height={h}, hidden={hidden}")
                row_dim_count += 1
        if row_dim_count == 0:
            print("    (all default)")

        # Data validation
        if ws_val.data_validations and ws_val.data_validations.dataValidation:
            print(f"\n  Data validations ({len(ws_val.data_validations.dataValidation)}):")
            for dv in ws_val.data_validations.dataValidation:
                print(f"    Ranges: {dv.sqref}, Type: {dv.type}, Formula1: {dv.formula1}, Formula2: {dv.formula2}")
                if dv.prompt:
                    print(f"      Prompt: {dv.prompt}")
        else:
            print(f"\n  Data validations: (none)")

        # Named ranges that reference this sheet
        # (handled at workbook level, we'll do it after)

        # All non-empty cells
        print(f"\n  --- ALL NON-EMPTY CELLS ---")
        cell_count = 0
        for row in ws_form.iter_rows(min_row=ws_val.min_row, max_row=ws_val.max_row,
                                      min_col=ws_val.min_column, max_col=ws_val.max_column):
            for cell in row:
                val_cell = ws_val[cell.coordinate]
                formula_val = cell.value
                computed_val = val_cell.value

                if formula_val is None and computed_val is None:
                    continue

                cell_count += 1
                coord = cell.coordinate

                # Determine if it's a formula
                is_formula = isinstance(formula_val, str) and formula_val.startswith("=")

                # Cell formatting info
                font_bold = cell.font.bold if cell.font else None
                font_size = cell.font.size if cell.font else None
                font_color = None
                if cell.font and cell.font.color and cell.font.color.rgb:
                    font_color = str(cell.font.color.rgb)
                fill_color = None
                if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb:
                    fc = str(cell.fill.fgColor.rgb)
                    if fc != "00000000":  # skip default
                        fill_color = fc
                number_format = cell.number_format if cell.number_format != "General" else None
                alignment = None
                if cell.alignment:
                    h = cell.alignment.horizontal
                    v = cell.alignment.vertical
                    wrap = cell.alignment.wrap_text
                    if h or v or wrap:
                        alignment = f"h={h}, v={v}, wrap={wrap}"

                # Build output line
                parts = [f"  {coord}:"]
                if is_formula:
                    parts.append(f"FORMULA=\"{formula_val}\"")
                    parts.append(f"COMPUTED={repr(computed_val)}")
                else:
                    parts.append(f"VALUE={repr(formula_val)}")

                # Type
                parts.append(f"TYPE={type(formula_val).__name__}")

                # Formatting details (compact)
                fmt_parts = []
                if font_bold:
                    fmt_parts.append("bold")
                if font_size:
                    fmt_parts.append(f"size={font_size}")
                if font_color:
                    fmt_parts.append(f"fontColor={font_color}")
                if fill_color:
                    fmt_parts.append(f"fillColor={fill_color}")
                if number_format:
                    fmt_parts.append(f"numFmt=\"{number_format}\"")
                if alignment:
                    fmt_parts.append(f"align=[{alignment}]")
                if fmt_parts:
                    parts.append(f"FMT=[{', '.join(fmt_parts)}]")

                print(" ".join(parts))

        print(f"\n  Total non-empty cells: {cell_count}")

    # Defined names (named ranges)
    print("\n" + "=" * 100)
    print("DEFINED NAMES / NAMED RANGES")
    print("=" * 100)
    if wb_values.defined_names:
        for name in wb_values.defined_names.definedName:
            print(f"  Name: \"{name.name}\", Value: \"{name.attr_text}\", Scope: {name.localSheetId}")
    else:
        print("  (none)")

    wb_values.close()
    wb_formulas.close()

if __name__ == "__main__":
    analyze_workbook(WORKBOOK_PATH)
