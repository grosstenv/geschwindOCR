import os
import tempfile
import unittest

import cv2
import numpy as np

from ocr_engine import (
    DEFAULT_COLS,
    _cluster_lines,
    boxes_to_table,
    deskew_image,
    preprocess_image,
)
from translations import TRANSLATIONS


def make_box(x1, y1, x2, y2):
    return np.array([[x1, y1], [x2, y1], [x2, y2], [x1, y2]], dtype=np.float32)


def _angle_residual(img):
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY) if img.ndim == 3 else img
    thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    dilated = cv2.dilate(
        thresh, cv2.getStructuringElement(cv2.MORPH_RECT, (25, 3)), iterations=1
    )
    raw = cv2.minAreaRect(cv2.findNonZero(dilated))[-1]
    return ((raw + 45) % 90) - 45


class ClusteringTests(unittest.TestCase):
    def test_clusters_rows_and_merges_close_horizontal_boxes(self):
        boxes = [
            make_box(10, 10, 50, 30),
            make_box(55, 12, 110, 30),
            make_box(300, 10, 360, 30),
            make_box(20, 80, 90, 100),
        ]
        lines = _cluster_lines(
            boxes, ["Hello", "World", "Right", "Second"], [0.9, 0.8, 0.95, 0.7]
        )
        self.assertEqual(len(lines), 2)
        self.assertEqual([item["text"] for item in lines[0]], ["Hello World", "Right"])
        self.assertEqual([item["text"] for item in lines[1]], ["Second"])

    def test_skips_empty_text_and_handles_empty_input(self):
        self.assertEqual(_cluster_lines([], [], []), [])
        boxes = [make_box(0, 0, 10, 10), make_box(20, 0, 30, 10)]
        lines = _cluster_lines(boxes, ["  ", "ok"], [0.5, 0.6])
        self.assertEqual(len(lines), 1)
        self.assertEqual(len(lines[0]), 1)
        self.assertEqual(lines[0][0]["text"], "ok")


class BoxesToTableTests(unittest.TestCase):
    def test_plain_text_template_uses_localized_headers(self):
        cols = TRANSLATIONS["TR"]["cols"]
        boxes = [
            make_box(10, 10, 60, 30),
            make_box(70, 10, 120, 30),
            make_box(10, 80, 80, 100),
        ]
        rows = boxes_to_table(
            "doc.png", boxes, ["Merhaba", "Dünya", "İkinci"], [0.9, 0.8, 0.7],
            template_idx=1, col_names=cols,
        )
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0][cols["file"]], "doc.png")
        self.assertEqual(rows[0][cols["line"]], 1)
        self.assertEqual(rows[0][cols["text"]], "Merhaba Dünya")
        self.assertAlmostEqual(rows[0][cols["conf"]], 0.85)
        self.assertEqual(rows[1][cols["text"]], "İkinci")

    def test_invoice_template_splits_description_details_and_amount(self):
        cols = TRANSLATIONS["EN"]["cols"]
        boxes = [
            make_box(10, 10, 100, 30),
            make_box(150, 10, 220, 30),
            make_box(350, 10, 420, 30),
            make_box(10, 70, 120, 90),
            make_box(10, 130, 80, 150),
            make_box(300, 130, 360, 150),
        ]
        txts = ["Coffee", "x2", "10,00", "Single line", "Bread", "5,50"]
        scores = [0.9] * len(boxes)
        rows = boxes_to_table("inv.png", boxes, txts, scores, 2, cols)
        self.assertEqual(len(rows), 3)
        self.assertEqual(rows[0][cols["desc"]], "Coffee")
        self.assertEqual(rows[0][cols["det"]], "x2")
        self.assertEqual(rows[0][cols["amt"]], "10,00")
        self.assertEqual(rows[1][cols["desc"]], "Single line")
        self.assertEqual(rows[1][cols["amt"]], "")
        self.assertEqual(rows[2][cols["desc"]], "Bread")
        self.assertEqual(rows[2][cols["amt"]], "5,50")

    def test_grid_template_uses_localized_file_column_and_consistent_keys(self):
        cols = TRANSLATIONS["TR"]["cols"]
        boxes = [
            make_box(50, 50, 120, 70),
            make_box(300, 50, 380, 70),
            make_box(55, 100, 130, 120),
            make_box(305, 100, 390, 120),
        ]
        rows = boxes_to_table(
            "tablo.png", boxes, ["Ürün", "Tutar", "Elma", "12,50"], [0.9] * 4, 0, cols
        )
        self.assertEqual(len(rows), 2)
        expected_keys = {cols["file"], f"{cols['col']}_1", f"{cols['col']}_2"}
        for row in rows:
            self.assertEqual(set(row.keys()), expected_keys)
            self.assertEqual(row[cols["file"]], "tablo.png")
            self.assertNotIn("File_Name", row)
        self.assertEqual(rows[0][f"{cols['col']}_1"], "Ürün")
        self.assertEqual(rows[0][f"{cols['col']}_2"], "Tutar")
        self.assertEqual(rows[1][f"{cols['col']}_1"], "Elma")
        self.assertEqual(rows[1][f"{cols['col']}_2"], "12,50")

    def test_grid_template_falls_back_to_default_columns(self):
        boxes = [make_box(10, 10, 50, 30), make_box(300, 10, 360, 30)]
        rows = boxes_to_table("x.png", boxes, ["A", "B"], [0.9, 0.9], 0)
        self.assertEqual(rows[0][DEFAULT_COLS["file"]], "x.png")
        self.assertEqual(rows[0][f"{DEFAULT_COLS['col']}_2"], "B")

    def test_empty_input_returns_empty_list(self):
        self.assertEqual(boxes_to_table("x.png", [], [], [], 0), [])


class PreprocessTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.image_path = os.path.join(self.tmp.name, "sample.png")
        image = np.full((400, 600, 3), 255, dtype=np.uint8)
        cv2.rectangle(image, (100, 150), (500, 220), (0, 0, 0), -1)
        cv2.imwrite(self.image_path, image)

    def test_preprocess_default_adds_border(self):
        out = preprocess_image(self.image_path, 0, 1, deskew_enabled=False)
        self.assertIsNotNone(out)
        self.assertEqual(out.shape, (450, 650, 3))

    def test_preprocess_invoice_returns_grayscale(self):
        out = preprocess_image(self.image_path, 2, 1, deskew_enabled=False)
        self.assertEqual(out.ndim, 2)

    def test_preprocess_small_text_upscales(self):
        out = preprocess_image(self.image_path, 3, 1, deskew_enabled=False)
        self.assertEqual(out.shape, (900, 1300, 3))

    def test_preprocess_respects_performance_limit(self):
        large_path = os.path.join(self.tmp.name, "large.png")
        large = np.full((1000, 2000, 3), 255, dtype=np.uint8)
        cv2.imwrite(large_path, large)
        fast = preprocess_image(large_path, 4, 0, deskew_enabled=False)
        self.assertLessEqual(max(fast.shape[:2]), 1024 + 50)
        quality = preprocess_image(large_path, 4, 2, deskew_enabled=False)
        self.assertEqual(quality.shape, (1050, 2050, 3))

    def test_preprocess_handles_invalid_inputs(self):
        self.assertIsNone(preprocess_image("/no/such/file.png", 0, 1, True))
        corrupt = os.path.join(self.tmp.name, "bad.png")
        with open(corrupt, "wb") as fh:
            fh.write(b"not an image")
        self.assertIsNone(preprocess_image(corrupt, 0, 1, True))
        empty = os.path.join(self.tmp.name, "empty.png")
        open(empty, "wb").close()
        self.assertIsNone(preprocess_image(empty, 0, 1, True))

    def test_preprocess_falls_back_on_out_of_range_options(self):
        out = preprocess_image(self.image_path, 99, 99, deskew_enabled=False)
        self.assertIsNotNone(out)
        self.assertEqual(out.shape, (450, 650, 3))

    def test_deskew_corrects_rotated_document(self):
        bars = np.zeros((600, 800), dtype=np.uint8)
        for i in range(10):
            cv2.rectangle(bars, (120, 100 + i * 35), (650, 115 + i * 35), 255, -1)
        rotated = cv2.warpAffine(
            bars,
            cv2.getRotationMatrix2D((400, 300), 7, 1.0),
            (800, 600),
            borderValue=0,
        )
        img = cv2.cvtColor(255 - rotated, cv2.COLOR_GRAY2BGR)
        self.assertGreater(abs(_angle_residual(img)), 4.0)
        fixed = deskew_image(img)
        self.assertEqual(fixed.shape, img.shape)
        self.assertLess(abs(_angle_residual(fixed)), 2.0)

    def test_deskew_returns_blank_image_unchanged(self):
        blank = np.full((300, 300, 3), 255, dtype=np.uint8)
        out = deskew_image(blank)
        self.assertEqual(out.shape, blank.shape)


if __name__ == "__main__":
    unittest.main()
