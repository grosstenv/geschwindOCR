import unittest

from translations import LICENSE_TEXT, TRANSLATIONS


class TranslationTests(unittest.TestCase):
    def test_all_languages_share_the_same_keys(self):
        base = TRANSLATIONS["EN"]
        base_keys = set(base.keys())
        base_col_keys = set(base["cols"].keys())
        for code, data in TRANSLATIONS.items():
            with self.subTest(language=code):
                self.assertEqual(set(data.keys()), base_keys)
                self.assertEqual(set(data["cols"].keys()), base_col_keys)
                self.assertEqual(len(data["doc_options"]), 5)
                self.assertEqual(len(data["perf_options"]), 3)
                for key, value in data.items():
                    if isinstance(value, str):
                        self.assertTrue(value.strip(), f"{code}.{key} is empty")
                    elif isinstance(value, dict):
                        for col_key, col_value in value.items():
                            self.assertTrue(
                                col_value.strip(), f"{code}.cols.{col_key} is empty"
                            )

    def test_expected_languages_are_present(self):
        self.assertTrue({"TR", "EN", "DE", "FR", "ES", "IT", "NL", "PL", "PT"} <= set(TRANSLATIONS))

    def test_license_text_lists_third_party_dependencies(self):
        for name in ("RapidOCR", "ONNX Runtime", "OpenCV", "Pandas", "OpenPyXL"):
            self.assertIn(name, LICENSE_TEXT)


if __name__ == "__main__":
    unittest.main()
