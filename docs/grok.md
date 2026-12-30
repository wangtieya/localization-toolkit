# Grok integration

This toolkit uses the Grok API for two localization jobs:

1. **Vision OCR** — read on-screen text from localized screenshots and write it back into Excel.
2. **Language check** — flag rows whose text is not in the expected language.

Both scripts call `https://api.grok.com/v1/chat/completions` with model `grok-4.7` by default. Override with `XAI_API_BASE` and `XAI_MODEL`.

## Keys

Set one of:

```powershell
$env:XAI_API_KEY = "your_key"
$env:XAI_API_KEYS = "key1,key2"
```

Keys stay in the environment. They are not stored in the repo.

## OCR

Script: `03_ai_assisted_checks/ocr_images_to_excel.py`

Input folder:

- `ocr.xlsx` with sheets `Global` and `LATAM`
- locale folders such as `en`, `de-DE`, `zh-CN`, `pt-BR`
- image filenames that contain a page number, for example `1.png`

The model is asked to return JSON only:

```json
{
  "primary": "Start Game",
  "texts": ["Start Game"]
}
```

The script then writes the cleaned lines into the Excel cell for that page and locale.

Sample: [`examples/grok_ocr`](../examples/grok_ocr)

## Language check

Script: `03_ai_assisted_checks/language_check_grok.py`

Input CSV columns: `id`, `text`, `expected_language`.

The model returns JSON:

```json
{
  "results": [
    {"i": 1, "result": "Correct", "reason": ""},
    {"i": 2, "result": "Incorrect", "reason": "text is Chinese"}
  ]
}
```

Sample: [`examples/language_check`](../examples/language_check)

## Offline checks

Parser and folder-matching logic can be tested without an API key:

```powershell
python -m unittest discover -s tests
```
