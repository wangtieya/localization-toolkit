# Grok OCR sample

Synthetic UI screenshots for the OCR script. The workbook has `Global` and `LATAM` sheets, a `Page` column, and one locale column per language.

Folder layout:

```
examples/grok_ocr/
  ocr.xlsx
  en/1.png
  de-DE/1.png
  zh-CN/1.png
  pt-BR/1.png
```

Run:

```powershell
$env:XAI_API_KEY = "your_key"
python 03_ai_assisted_checks/ocr_images_to_excel.py examples/grok_ocr
```

The script writes extracted text into the matching locale cell for page 1. Raw model replies go to `_raw_xai/`. Failures go to `ocr_errors.csv`.

These images are generated placeholders, not production game assets.
