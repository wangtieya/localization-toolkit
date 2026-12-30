import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "03_ai_assisted_checks"))

from language_check_grok import (  # noqa: E402
    language_label,
    only_non_letters,
    parse_results,
    read_rows,
)


class LanguageCheckTests(unittest.TestCase):
    def test_language_label(self):
        self.assertEqual(language_label("zh-CN"), "Simplified Chinese")
        self.assertEqual(language_label("en"), "English")

    def test_non_letter_rows_skip_model(self):
        self.assertTrue(only_non_letters("12345"))
        self.assertTrue(only_non_letters("https://example.com"))
        self.assertFalse(only_non_letters("Start Game"))

    def test_parse_results(self):
        raw = '{"results":[{"i":1,"result":"Correct","reason":""},{"i":2,"result":"Incorrect","reason":"Chinese"}]}'
        parsed = parse_results(raw, 2)
        self.assertEqual(parsed[0], ("Correct", ""))
        self.assertEqual(parsed[1][0], "Incorrect")

    def test_sample_csv(self):
        rows = read_rows(ROOT / "examples" / "language_check" / "en.csv")
        self.assertEqual(len(rows), 5)
        self.assertEqual(rows[2]["text"], "开始游戏")


if __name__ == "__main__":
    unittest.main()
