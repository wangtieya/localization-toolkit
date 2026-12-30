"""Check whether spreadsheet text is in the expected language, using Grok.

Input CSV columns:
  id, text, expected_language

expected_language can be a code such as en / zh-CN / de-DE, or a language name.

Output: the same rows plus Result (Correct / Incorrect / Unknown) and Reason.

Environment:
  XAI_API_KEY or XAI_API_KEYS
  XAI_MODEL   default grok-4.7
  XAI_API_BASE default https://api.grok.com/v1
"""

from __future__ import annotations

import csv
import itertools
import json
import re
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Tuple

from grok_api import chat_completions, load_api_keys, model_name, require_keys

LANGUAGE_NAMES = {
    "en": "English",
    "zh": "Simplified Chinese",
    "zh-cn": "Simplified Chinese",
    "zh-tw": "Traditional Chinese",
    "de": "German",
    "de-de": "German",
    "fr": "French",
    "fr-fr": "French",
    "es": "Spanish",
    "es-las": "Latin American Spanish",
    "pt": "Portuguese",
    "pt-br": "Brazilian Portuguese",
    "ja": "Japanese",
    "ja-jp": "Japanese",
    "ko": "Korean",
    "it": "Italian",
    "it-it": "Italian",
    "ru": "Russian",
    "ru-ru": "Russian",
    "nl": "Dutch",
    "nl-nl": "Dutch",
    "tr": "Turkish",
    "tr-tr": "Turkish",
    "th": "Thai",
    "th-th": "Thai",
    "id": "Indonesian",
    "vi": "Vietnamese",
    "ar": "Arabic",
}


def language_label(value: str) -> str:
    key = (value or "").strip().lower().replace("_", "-")
    return LANGUAGE_NAMES.get(key, value.strip() or "the expected language")


def only_non_letters(text: str) -> bool:
    s = (text or "").strip()
    if not s:
        return True
    s = re.sub(r"https?://\S+|www\.\S+", "", s)
    s = re.sub(r"\b\S+@\S+\.\S+\b", "", s)
    return not any(ch.isalpha() for ch in s)


def build_prompt(rows: List[Dict[str, str]]) -> str:
    lines = []
    for i, row in enumerate(rows, 1):
        lang = language_label(row.get("expected_language", ""))
        text = (row.get("text") or "").replace("\n", " ").strip()
        lines.append(f"{i}. language={lang} | text={text}")
    numbered = "\n".join(lines)
    return (
        "You are a localization language checker.\n"
        "For each numbered item, decide whether the text is written in the given language.\n"
        "Mark Incorrect only when the whole string is clearly not in that language.\n"
        "Brand names, numbers, URLs, and mixed UI tokens do not make a string Incorrect "
        "if the sentence itself is in the target language.\n"
        "Return ONLY valid JSON with this schema:\n"
        '{"results":[{"i":1,"result":"Correct"|"Incorrect"|"Unknown","reason":"..."}]}\n'
        "Keep reason empty for Correct. Use a short reason for Incorrect or Unknown.\n\n"
        f"Items:\n{numbered}"
    )


def parse_results(raw: str, expected_count: int) -> List[Tuple[str, str]]:
    cleaned = (raw or "").strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    out: List[Tuple[str, str]] = [("Unknown", "parse failed")] * expected_count
    try:
        data = json.loads(cleaned)
        results = data.get("results") or []
        for item in results:
            idx = int(item.get("i", 0)) - 1
            if 0 <= idx < expected_count:
                result = str(item.get("result") or "Unknown").strip().capitalize()
                if result not in {"Correct", "Incorrect", "Unknown"}:
                    result = "Unknown"
                reason = str(item.get("reason") or "").strip()
                if result == "Correct":
                    reason = ""
                out[idx] = (result, reason)
    except Exception:
        pass
    return out


def read_rows(path: Path) -> List[Dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        if not reader.fieldnames or "text" not in reader.fieldnames:
            raise ValueError("CSV must include a 'text' column")
        rows = []
        for i, row in enumerate(reader, 1):
            rows.append(
                {
                    "id": (row.get("id") or str(i)).strip(),
                    "text": row.get("text") or "",
                    "expected_language": row.get("expected_language") or "en",
                }
            )
        return rows


def write_rows(path: Path, rows: List[Dict[str, str]]) -> None:
    fieldnames = ["id", "text", "expected_language", "Result", "Reason"]
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def check_batch(batch: List[Dict[str, str]], api_key: str) -> List[Tuple[str, str]]:
    pending = []
    local: Dict[int, Tuple[str, str]] = {}
    for i, row in enumerate(batch):
        if only_non_letters(row.get("text", "")):
            local[i] = ("Correct", "")
        else:
            pending.append(i)

    parsed_map: Dict[int, Tuple[str, str]] = dict(local)
    if pending:
        subset = [batch[i] for i in pending]
        raw, err = chat_completions(
            [
                {"role": "system", "content": "You check localization language quality."},
                {"role": "user", "content": build_prompt(subset)},
            ],
            api_key,
            temperature=0.0,
            max_tokens=1200,
        )
        if err:
            parsed = [("Unknown", err)] * len(subset)
        else:
            parsed = parse_results(raw, len(subset))
        for idx, item in zip(pending, parsed):
            parsed_map[idx] = item

    return [parsed_map[i] for i in range(len(batch))]


def resolve_input() -> Path:
    if len(sys.argv) > 1:
        path = Path(sys.argv[1].strip().strip('"'))
    else:
        path = Path(input("CSV path: ").strip().strip('"'))
    if not path.exists():
        raise FileNotFoundError(path)
    return path


def main() -> None:
    keys = require_keys()
    if not keys:
        return

    src = resolve_input()
    rows = read_rows(src)
    if not rows:
        print("No rows to check.")
        return

    print(f"Checking {len(rows)} rows with {model_name()} ({len(keys)} key(s))")
    batch_size = 12
    batches = [rows[i : i + batch_size] for i in range(0, len(rows), batch_size)]
    key_cycle = itertools.cycle(keys)
    checked: List[List[Tuple[str, str]]] = [None] * len(batches)  # type: ignore

    workers = min(5, len(keys), len(batches))
    with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
        future_map = {}
        for i, batch in enumerate(batches):
            future_map[pool.submit(check_batch, batch, next(key_cycle))] = i
        for fut in as_completed(future_map):
            checked[future_map[fut]] = fut.result()

    flat = [item for batch in checked for item in batch]
    for row, (result, reason) in zip(rows, flat):
        row["Result"] = result
        row["Reason"] = reason

    out = src.with_name(f"{src.stem}_grok_checked.csv")
    write_rows(out, rows)
    incorrect = sum(1 for row in rows if row["Result"] == "Incorrect")
    unknown = sum(1 for row in rows if row["Result"] == "Unknown")
    print(f"Wrote {out}")
    print(f"Incorrect: {incorrect} | Unknown: {unknown} | Total: {len(rows)}")


if __name__ == "__main__":
    main()
