import os
import tempfile
import unittest

from openpyxl import load_workbook

from excel_exporter import export_to_excel, parse_numeric_value


class ParseNumericValueTests(unittest.TestCase):
    def test_parses_common_number_formats(self):
        cases = {
            "1.250,50": 1250.5,
            "125.50": 125.5,
            "450": 450.0,
            "1,234.56": 1234.56,
            "-1.250,50": -1250.5,
            "(1.250,50)": -1250.5,
            "+1,234.50": 1234.5,
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertAlmostEqual(parse_numeric_value(raw), expected)

    def test_parses_currency_prefixed_and_suffixed_values(self):
        cases = {
            "₺1.250,50": 1250.5,
            "1.250,50 TL": 1250.5,
            "$ 125.50": 125.5,
            "USD 1,234.56": 1234.56,
            "1,234.56 EUR": 1234.56,
            "-$1,234.50": -1234.5,
            "$-1.234,50": -1234.5,
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertAlmostEqual(parse_numeric_value(raw), expected)

    def test_preserves_dates_times_codes_and_text(self):
        preserved = [
            "2026-12-27",
            "27.12.2026",
            "12/31/2026",
            "12:30",
            "00123",
            "0123",
            "12345678901234567",
            "12,5%",
            "abc",
            "TL",
            "$",
            "",
        ]
        for raw in preserved:
            with self.subTest(raw=raw):
                self.assertEqual(parse_numeric_value(raw), raw)

    def test_non_string_values_pass_through(self):
        self.assertEqual(parse_numeric_value(42), 42)
        self.assertEqual(parse_numeric_value(3.5), 3.5)
        self.assertIsNone(parse_numeric_value(None))


class ExportToExcelTests(unittest.TestCase):
    def test_export_creates_styled_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "out.xlsx")
            columns = ["Name", "Amount", "Code", "Date", "Note"]
            rows = [
                ["Coffee", "1.250,50", "00123", "2026-12-27", "=SUM(A1:A2)"],
                ["Tea", "450", "00456", "12:30", "normal"],
                ["No amount", "", "00789", "27.12.2026", "text"],
            ]
            export_to_excel(path, columns, rows)

            wb = load_workbook(path)
            ws = wb["Geschwind_OCR"]
            self.assertEqual([c.value for c in ws[1]], columns)
            self.assertEqual(ws["B2"].value, 1250.5)
            self.assertIsInstance(ws["B2"].value, float)
            self.assertEqual(ws["A2"].value, "Coffee")
            self.assertEqual(ws["C2"].value, "00123")
            self.assertEqual(ws["D2"].value, "2026-12-27")
            # OCR text starting with "=" must be stored as a literal string.
            self.assertEqual(ws["E2"].value, "=SUM(A1:A2)")
            self.assertEqual(ws["E2"].data_type, "s")
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertIsNotNone(ws.auto_filter.ref)
            self.assertIn("1F4E78", ws["A1"].fill.fgColor.rgb)
            self.assertIsNotNone(ws["A3"].fill.fgColor.rgb)
            self.assertGreaterEqual(ws.column_dimensions["A"].width, 10)

    def test_export_normalizes_short_and_long_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "out.xlsx")
            export_to_excel(path, ["A", "B", "C"], [["x"], ["1", "2", "3", "extra"]])
            ws = load_workbook(path)["Geschwind_OCR"]
            self.assertEqual(ws.max_column, 3)
            self.assertEqual(ws["A2"].value, "x")
            self.assertIn(ws["B2"].value, (None, ""))
            self.assertIn(ws["C2"].value, (None, ""))
            self.assertEqual(ws["A3"].value, 1.0)
            self.assertEqual(ws["C3"].value, 3.0)

    def test_export_requires_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):
                export_to_excel(os.path.join(tmp, "out.xlsx"), [], [])


if __name__ == "__main__":
    unittest.main()
