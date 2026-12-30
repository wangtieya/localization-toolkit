# Localization Toolkit

Python scripts for day-to-day localization work: Excel batch jobs, translation QA, wordcount, terminology, and media checks. Most tools run as standalone scripts and can be packaged for non-developers.

Grok is the documented AI path in this repo:

- **Vision OCR** reads localized screenshots and writes the text back into Excel.
- **Language check** flags rows that are not in the expected language.

Chinese notes: [README.zh.md](README.zh.md). Grok details: [docs/grok.md](docs/grok.md).

## Quick start with Grok

1. Install dependencies:

```powershell
pip install -r requirements.txt
```

2. Set a Grok API key from [console.x.ai](https://console.x.ai/):

```powershell
$env:XAI_API_KEY = "your_key"
```

3. Run one of the sample jobs:

```powershell
python 03_ai_assisted_checks/ocr_images_to_excel.py examples/grok_ocr
python 03_ai_assisted_checks/language_check_grok.py examples/language_check/en.csv
```

OCR writes into `examples/grok_ocr/ocr.xlsx`. Language check writes `examples/language_check/en_grok_checked.csv`.

Offline parser tests do not need a key:

```powershell
python -m unittest discover -s tests
```

## Layout

| Folder | Contents |
| --- | --- |
| `01_excel_automation` | Excel batch jobs: copy template sheets, split workbooks, merge folders, export images, compare files |
| `02_translation_qa` | Tag, spacing, punctuation, and subtitle checks, plus QA JSON cleanup |
| `03_ai_assisted_checks` | Grok OCR and language check; optional DeepSeek scripts for content / source review |
| `04_wordcount_finance` | Wordcount and TM log summaries |
| `05_media_ppt` | PPT text diff, slide archive, video-to-SRT |
| `06_terminology` | Term delivery formatting and DNT / term template fill |
| `07_people_workflow` | Name romanization, roster tracking, mail / webhook helpers |
| `08_misc` | Playwright price-monitor example |
| `examples` | Runnable Grok OCR and language-check samples |
| `docs` | Grok integration notes |

## Environment

Secrets stay in environment variables.

| Variable | Purpose | Used by |
| --- | --- | --- |
| `XAI_API_KEY` / `XAI_API_KEYS` | Grok API key; multiple keys separated by commas | `ocr_images_to_excel.py`, `language_check_grok.py` |
| `XAI_MODEL` | Optional model override, default `grok-4.7` | same |
| `XAI_API_BASE` | Optional API base, default `https://api.grok.com/v1` | same |
| `DEEPSEEK_API_KEYS` | DeepSeek API keys | `*deepseek*.py`, `language_recheck_sheets.py` |
| `POWER_AUTOMATE_WEBHOOK_URL` | Power Automate HTTP trigger | SharePoint / Teams webhook scripts |

This public copy is sanitized: API keys, webhooks, emails, internal links, and local machine paths were removed.

## Requirements

- Python 3.10+
- Scripts that use `win32com` need Windows and Microsoft Office
- Grok scripts need network access and a Grok API key

## Notes

- Most scripts prompt for a folder path; you can drag a folder into the terminal.
- Scripts that modify files usually write a backup first.
- `teams_message_webhook.py` reads recipients from `recipients.txt` next to the script. Copy `recipients.example.txt` and keep the real file out of git.

## License

MIT. See [LICENSE](LICENSE).
