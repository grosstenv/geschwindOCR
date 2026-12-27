import re
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


DATE_RE = re.compile(r"^\d{1,4}[./-]\d{1,2}[./-]\d{1,4}$")
COMMA_DECIMAL_RE = re.compile(r"^-?\d{1,3}(\.\d{3})*,\d+$")
COMMA_DECIMAL_SIMPLE_RE = re.compile(r"^-?\d+,\d+$")
DOT_DECIMAL_RE = re.compile(r"^-?\d{1,3}(,\d{3})*(\.\d+)?$")
DOT_DECIMAL_SIMPLE_RE = re.compile(r"^-?\d+(\.\d+)?$")

CURRENCY_SYMBOLS = "₺$€£¥₹₽₴₦₱₩₫฿¢"
CURRENCY_CODES = (
    "TRY", "USD", "EUR", "GBP", "JPY", "PLN", "CHF", "CAD", "AUD",
    "SEK", "NOK", "DKK", "RUB", "INR", "BRL", "CNY", "HKD", "SGD",
    "NZD", "ZAR", "MXN", "AED", "SAR", "KRW", "TL",
)
_CURRENCY_PATTERN = re.compile(
    rf"^(?:[{re.escape(CURRENCY_SYMBOLS)}]|(?:{'|'.join(CURRENCY_CODES)}))\s*"
    rf"|\s*(?:[{re.escape(CURRENCY_SYMBOLS)}]|(?:{'|'.join(CURRENCY_CODES)}))$",
    re.IGNORECASE,
)


def _strip_currency(text):
    current = text.strip()
    previous = None
    while current and current != previous:
        previous = current
        current = _CURRENCY_PATTERN.sub("", current).strip()
    return current


def parse_numeric_value(value):
    if not isinstance(value, str):
        return value
    text = value.strip()
    if not text:
        return text

    candidate = text
    negative = False
    if candidate.startswith("(") and candidate.endswith(")"):
        negative = True
        candidate = candidate[1:-1].strip()
    candidate = _strip_currency(candidate)
    if candidate.startswith("(") and candidate.endswith(")"):
        negative = True
        candidate = candidate[1:-1].strip()
        candidate = _strip_currency(candidate)
    if not candidate:
        return value

    sign = ""
    if candidate.startswith(("+", "-")):
        sign = candidate[0]
        candidate = candidate[1:].strip()
    candidate = _strip_currency(candidate)
    if not candidate:
        return value

    if DATE_RE.match(candidate) or ":" in candidate:
        return value
    if len(candidate) > 1 and candidate.startswith("0") and candidate[1] not in ".,":
        return value

    cleaned = re.sub(r"\s+", "", candidate)
    if sign == "+":
        sign = ""
    cleaned = sign + cleaned
    if not cleaned or not re.fullmatch(r"[+-]?[\d.,]+", cleaned):
        return value

    digits = re.sub(r"\D", "", cleaned)
    if len(digits) > 15:
        return value

    number = None
    if COMMA_DECIMAL_RE.match(cleaned) or COMMA_DECIMAL_SIMPLE_RE.match(cleaned):
        try:
            number = float(cleaned.replace(".", "").replace(",", "."))
        except ValueError:
            return value
    elif DOT_DECIMAL_RE.match(cleaned) or DOT_DECIMAL_SIMPLE_RE.match(cleaned):
        try:
            number = float(cleaned.replace(",", ""))
        except ValueError:
            return value
    else:
        return value

    if negative:
        number = -abs(number)
    return number


def export_to_excel(output_path, columns, rows):
    columns = list(columns)
    if not columns:
        raise ValueError("At least one column is required for Excel export.")

    converted_rows = []
    for row in rows:
        values = list(row)[:len(columns)]
        if len(values) < len(columns):
            values.extend([""] * (len(columns) - len(values)))
        converted_rows.append([parse_numeric_value(cell) for cell in values])

    df = pd.DataFrame(converted_rows, columns=columns)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Geschwind_OCR")
        ws = writer.sheets["Geschwind_OCR"]

        # Never let OCR text starting with "=" be interpreted as a formula.
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.data_type = "s"

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
        thin_side = Side(border_style="thin", color="D9D9D9")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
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
            ws.column_dimensions[col_letter].width = min(max(max_len + 5, 10), 55)
