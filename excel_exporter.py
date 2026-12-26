import re
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def _sayiya_cevir(deger):
    """Geçerli sayı/tutar metinlerini float'a çevirir; tarih, kod ve metinleri korur."""
    if not isinstance(deger, str):
        return deger
    s = deger.strip()
    if not s:
        return s
    # Başında 0 olan kodları/telefonları koru (ör. 0532..., 00124) — 0.50 gibi ondalıklar hariç
    if len(s) > 1 and s.startswith("0") and s[1] not in (".", ","):
        return deger
    # Tarih veya saat formatlarını koru (ör. 26.12.2026, 12/05/2025, 14:30)
    if re.match(r"^\d{1,4}[./-]\d{1,2}[./-]\d{1,4}$", s) or ":" in s:
        return deger

    temiz = s.replace(" ", "")
    # Avrupa/TR formatı: 1.250,50 veya 125,50
    if re.match(r"^-?\d{1,3}(\.\d{3})*,\d+$", temiz) or re.match(r"^-?\d+,\d+$", temiz):
        try:
            return float(temiz.replace(".", "").replace(",", "."))
        except ValueError:
            return deger
    # ABD/Standart format: 1,250.50 veya 125.50 veya tam sayı 450
    if re.match(r"^-?\d{1,3}(,\d{3})*(\.\d+)?$", temiz) or re.match(r"^-?\d+(\.\d+)?$", temiz):
        try:
            return float(temiz.replace(",", ""))
        except ValueError:
            return deger
    return deger


def excele_aktar(kayit_yolu, sutunlar, veriler):
    """Önizleme tablosundaki verileri kurumsal tasarımla Excel (.xlsx) dosyasına yazar."""
    donusturulmus = [
        [_sayiya_cevir(hucre) for hucre in satir] for satir in veriler
    ]
    df = pd.DataFrame(donusturulmus, columns=sutunlar)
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
                yatay = "right" if isinstance(cell.value, (int, float)) else "left"
                cell.alignment = Alignment(horizontal=yatay, vertical="center")
                if row_idx % 2 == 0:
                    cell.fill = zebra_fill

        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = min(max_len + 5, 55)
