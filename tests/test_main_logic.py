import unittest
from unittest.mock import patch

import main


class DetectSystemLanguageTests(unittest.TestCase):
    def test_uses_locale_when_supported(self):
        with patch.object(main.locale, "getlocale", return_value=("tr_TR", "UTF-8")), \
                patch.dict(main.os.environ, {}, clear=True):
            self.assertEqual(main.detect_system_language(), "TR")

    def test_falls_back_to_environment_variables(self):
        with patch.object(main.locale, "getlocale", return_value=(None, None)), \
                patch.dict(main.os.environ, {"LANG": "de_DE.UTF-8"}, clear=True):
            self.assertEqual(main.detect_system_language(), "DE")

    def test_supports_dash_locale_and_portuguese(self):
        with patch.object(main.locale, "getlocale", return_value=("pt-BR", "UTF-8")), \
                patch.dict(main.os.environ, {}, clear=True):
            self.assertEqual(main.detect_system_language(), "PT")

    def test_unknown_locale_defaults_to_english(self):
        with patch.object(main.locale, "getlocale", return_value=("xx_YY", "UTF-8")), \
                patch.dict(main.os.environ, {"LANG": "C"}, clear=True):
            self.assertEqual(main.detect_system_language(), "EN")

    def test_locale_error_does_not_crash(self):
        with patch.object(main.locale, "getlocale", side_effect=ValueError("bad")), \
                patch.dict(main.os.environ, {"LANG": "fr_FR.UTF-8"}, clear=True):
            self.assertEqual(main.detect_system_language(), "FR")


class ConstantsTests(unittest.TestCase):
    def test_image_extensions_are_lowercase_and_dotted(self):
        for ext in main.IMAGE_EXTENSIONS:
            self.assertTrue(ext.startswith("."))
            self.assertEqual(ext, ext.lower())


if __name__ == "__main__":
    unittest.main()
