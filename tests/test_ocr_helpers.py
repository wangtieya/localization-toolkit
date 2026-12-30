import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "03_ai_assisted_checks"))

from ocr_images_to_excel import (  # noqa: E402
    detect_locale_folder,
    extract_first_int,
    parse_ocr_output_to_lines,
)


class OcrHelperTests(unittest.TestCase):
    def test_parse_json_ocr_payload(self):
        raw = '{"primary":"Start Game","texts":["Start Game","Menu"]}'
        lines = parse_ocr_output_to_lines(raw)
        self.assertEqual(lines[0], "Start Game")
        self.assertIn("Menu", lines)

    def test_parse_fenced_json(self):
        raw = '```json\n{"primary":"Spiel starten","texts":["Spiel starten"]}\n```'
        self.assertEqual(parse_ocr_output_to_lines(raw), ["Spiel starten"])

    def test_page_number_from_filename(self):
        self.assertEqual(extract_first_int("Slide12"), 12)
        self.assertIsNone(extract_first_int("cover"))

    def test_detect_locale_folder(self):
        root = ROOT / "examples" / "grok_ocr"
        img = root / "de-DE" / "1.png"
        self.assertEqual(detect_locale_folder(root, img), "de-DE")


if __name__ == "__main__":
    unittest.main()
