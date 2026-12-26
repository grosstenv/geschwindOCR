import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def excele_aktar(kayit_yolu, sutunlar, veriler):
    """Önizleme tablosundaki verileri kurumsal tasarımla Excel (.xlsx) dosyasına yazar."""
    df = pd.DataFrame(veriler, columns=sutunlar)
    with pd.ExcelWriter(kayit_yolu, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Geschwind_OCR")
        ws = writer.sheets["Geschwind_OCR"]

        header_fill = PatternFill(
            start_color="1F4E78", end_color="1F4E78", fill_type="solid"
        )
        header_font = Font(color="FFFFFF", bold=True, size=11)
        zebra_fill = PatternFill(
            start_color="F4F7FA", end_color="F4F7FA", fill_type="solid"
        )
        ince_kenar = Side(border_style="thin", color="D9D9D9")
        hucre_kenarligi = Border(
            left=ince_kenar,
            right=ince_kenar,
            top=ince_kenar,
            bottom=ince_kenar,
        )

        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = hucre_kenarligi
        ws.row_dimensions[1].height = 24

        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            ws.row_dimensions[row_idx].height = 20
            for cell in row:
                cell.border = hucre_kenarligi
                cell.alignment = Alignment(
                    horizontal="left", vertical="center"
                )
                if row_idx % 2 == 0:
                    cell.fill = zebra_fill

        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = min(max_len + 5, 55)
