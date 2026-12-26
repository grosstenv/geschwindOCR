import re
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def parse_numeric_value(value):
    if not isinstance(value, str):
        return value
    text = value.strip()
    if not text:
        return text
    if len(text) > 1 and text.startswith("0") and text[1] not in (".", ","):
        return value
    if re.match(r"^\d{1,4}[./-]\d{1,2}[./-]\d{1,4}$", text) or ":" in text:
        return value

    cleaned = text.replace(" ", "")
    if re.match(r"^-?\d{1,3}(\.\d{3})*,\d+$", cleaned) or re.match(r"^-?\d+,\d+$", cleaned):
        try:
            return float(cleaned.replace(".", "").replace(",", "."))
        except ValueError:
            return value
    if re.match(r"^-?\d{1,3}(,\d{3})*(\.\d+)?$", cleaned) or re.match(r"^-?\d+(\.\d+)?$", cleaned):
        try:
            return float(cleaned.replace(",", ""))
        except ValueError:
            return value
    return value


def export_to_excel(output_path, columns, rows):
    converted_rows = [[parse_numeric_value(cell) for cell in row] for row in rows]
    df = pd.DataFrame(converted_rows, columns=columns)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Geschwind_OCR")
        ws = writer.sheets["Geschwind_OCR"]

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
        thin_side = Side(border_style="thin", color="D9D9D9")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = cell_border
        ws.row_dimensions[1].height = 24

        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            ws.row_dimensions[row_idx].height = 20
            for cell in row:
                cell.border = cell_border
                horiz = "right" if isinstance(cell.value, (int, float)) else "left"
                cell.alignment = Alignment(horizontal=horiz, vertical="center")
                if row_idx % 2 == 0:
                    cell.fill = zebra_fill

        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = min(max_len + 5, 55)
