import os
import re
import json
import base64
import time
import shutil
import datetime as dt
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from concurrent.futures import ThreadPoolExecutor, as_completed
import itertools

import requests
import pandas as pd
from tqdm import tqdm
import openpyxl
from openpyxl.styles import Alignment

# =======================
# ✅ 配置：全部从环境变量读取，密钥不要写进代码
#   XAI_API_KEYS   多个 key 用英文逗号分隔
#   XAI_API_BASE   默认 https://api.x.ai/v1
#   XAI_MODEL      视觉模型名称
#   XAI_MAX_WORKERS 并发数，默认 5
# =======================
XAI_API_KEYS = [k.strip() for k in os.environ.get("XAI_API_KEYS", "").split(",") if k.strip()]
XAI_API_BASE = os.environ.get("XAI_API_BASE", "https://api.x.ai/v1")
MODEL_NAME = os.environ.get("XAI_MODEL", "grok-vision")
TIMEOUT_SECONDS = 90
MAX_RETRIES = 3

# ✅ 并发数（最多=可用key数量）
MAX_WORKERS = int(os.environ.get("XAI_MAX_WORKERS", "5"))

# ✅ 控制换行的关键参数
MAX_LINES_PER_CELL = 2
OVERFLOW_JOIN_WITH = " | "

# ✅ 保存原始返回
SAVE_RAW = True
RAW_DIRNAME = "_raw_xai"
# =======================

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}


# =======================
# ✅ 语言 / Sheet 规则
# =======================
# 你给的完整语言代码集合（用于路径识别，避免目录层级变化导致识别错误）
KNOWN_LOCALES = {
    "de-de", "fr-fr", "it-it", "ja-jp", "nl-nl", "ru-ru", "th-th", "tr-tr", "zh-cn",
    "pt-br", "es-las", "en"
}
LATAM_LOCALES = {"pt-br", "es-las"}   # ✅ 这两个写 LATAM
GLOBAL_SHEET_NAME = "global"
LATAM_SHEET_NAME = "latam"


def normalize_key(s: str) -> str:
    s = str(s).strip().lower().replace("_", "-")
    s = re.sub(r"\s+", "", s)
    return s


def get_sheet_case_insensitive(wb: openpyxl.Workbook, wanted: str):
    """按名字大小写不敏感匹配工作表：wanted='global' 可匹配 'Global'"""
    w = normalize_key(wanted)
    for name in wb.sheetnames:
        if normalize_key(name) == w:
            return wb[name]
    raise KeyError(f"Workbook 里找不到名为 '{wanted}' 的工作表（大小写不敏感匹配）。现有：{wb.sheetnames}")


def find_excel_in_root(root: Path) -> Path:
    for name in ["ocr.xlsx", "OCR.xlsx"]:
        p = root / name
        if p.exists():
            return p
    xlsx = list(root.glob("*.xlsx"))
    if not xlsx:
        raise FileNotFoundError("根目录下找不到 ocr.xlsx / OCR.xlsx，也没有任何 xlsx。")
    return xlsx[0]


def iter_images(root: Path) -> List[Path]:
    return [p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in IMAGE_EXTS]


def extract_first_int(s: str) -> Optional[int]:
    m = re.search(r"(\d+)", str(s))
    if not m:
        return None
    try:
        return int(m.group(1))
    except Exception:
        return None


def detect_locale_folder(root: Path, img_path: Path) -> Optional[str]:
    """
    更鲁棒的语言识别：从相对路径各层目录里找第一个像语言 code 的部分
    兼容：
      root/es-LAS/1.png
      root/LATAM/es-LAS/1.png
      root/global/de-DE/1.png
    """
    try:
        rel = img_path.relative_to(root)
    except Exception:
        return None

    # 排除文件名，只看目录
    for part in rel.parts[:-1]:
        if normalize_key(part) in KNOWN_LOCALES:
            return part

    return None


def build_header_map(ws) -> Dict[str, int]:
    header_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v is not None:
            header_map[normalize_key(v)] = c
    return header_map


def build_page_row_map(ws, page_col: int) -> Dict[int, int]:
    page_to_row = {}
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, page_col).value
        if v is None or str(v).strip() == "":
            continue
        page = extract_first_int(v)  # 兼容 Slide1 / P1
        if page is not None and page not in page_to_row:
            page_to_row[page] = r
    return page_to_row


def image_to_data_url(img_path: Path) -> str:
    ext = img_path.suffix.lower().lstrip(".")
    if ext == "jpg":
        ext = "jpeg"
    mime = f"image/{ext}"
    b64 = base64.b64encode(img_path.read_bytes()).decode("utf-8")
    return f"data:{mime};base64,{b64}"


def build_prompt(locale_folder: str) -> str:
    return (
        "You are an OCR extraction engine.\n"
        "Extract ALL visible text from the image.\n"
        "Return ONLY valid JSON (no markdown, no extra words).\n"
        "JSON schema:\n"
        "{\n"
        '  "primary": string,           // best single reading of the text\n'
        '  "texts": [string, ...]       // ALL detected lines/phrases in reading order\n'
        "}\n"
        "Rules:\n"
        "- texts MUST contain complete lines/phrases. Do NOT split into single words.\n"
        "- Keep original spelling, accents, punctuation, hyphens, capitalization.\n"
        "- Do NOT translate. Do NOT invent text.\n"
        "- If no text, use primary=\"\" and texts=[].\n"
        f"Hint: UI language folder is '{locale_folder}'.\n"
    )


def _strip_code_fences(s: str) -> str:
    s = (s or "").strip()
    s = re.sub(r"^```(?:json)?\s*", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*```$", "", s)
    return s.strip()


def _collapse_spaces_keep_newlines(s: str) -> str:
    lines = []
    for ln in str(s).splitlines():
        ln2 = re.sub(r"\s+", " ", ln).strip()
        if ln2:
            lines.append(ln2)
    return "\n".join(lines)


def dedupe_keep_order(items: List[str]) -> List[str]:
    seen = set()
    out = []
    for x in items:
        x = re.sub(r"\s+", " ", (x or "")).strip()
        if not x:
            continue
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


def remove_substrings(lines: List[str]) -> List[str]:
    if len(lines) <= 1:
        return lines
    kept = []
    lowered = [x.lower() for x in lines]
    for i, x in enumerate(lines):
        xi = lowered[i]
        is_sub = False
        for j, y in enumerate(lines):
            if i == j:
                continue
            yj = lowered[j]
            if len(yj) >= len(xi) and xi != yj and xi in yj:
                is_sub = True
                break
        if not is_sub:
            kept.append(x)
    return kept


def looks_like_word_fragments(lines: List[str]) -> bool:
    if len(lines) >= 5:
        avg_len = sum(len(x) for x in lines) / max(1, len(lines))
        if avg_len <= 8:
            return True
    return False


def compress_lines(primary: str, lines: List[str]) -> List[str]:
    primary = re.sub(r"\s+", " ", (primary or "")).strip()
    lines = dedupe_keep_order(lines)

    if primary:
        lines = [primary] + [x for x in lines if x != primary]
    lines = dedupe_keep_order(lines)

    lines = remove_substrings(lines)
    lines = dedupe_keep_order(lines)

    if looks_like_word_fragments(lines):
        one_line = re.sub(r"\s+", " ", " ".join(lines)).strip()
        return [one_line] if one_line else []

    if len(lines) > MAX_LINES_PER_CELL:
        head = lines[:1]
        tail = sorted(lines[1:], key=len, reverse=True)
        keep = head + tail[: max(0, MAX_LINES_PER_CELL - 1)]
        keep = dedupe_keep_order(keep)
        return keep

    return lines


def parse_ocr_output_to_lines(raw: str) -> List[str]:
    raw = (raw or "").strip()
    if not raw:
        return []

    raw2 = _strip_code_fences(raw)

    try:
        obj = json.loads(raw2)
        primary = (obj.get("primary") or "").strip()
        texts = obj.get("texts") or []
        if isinstance(texts, str):
            texts = [texts]
        texts = [str(x) for x in texts]
        texts = [_collapse_spaces_keep_newlines(x).replace("\n", " ") for x in texts]
        primary = _collapse_spaces_keep_newlines(primary).replace("\n", " ")
        return compress_lines(primary, texts)
    except Exception:
        raw = _collapse_spaces_keep_newlines(raw)
        lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
        return compress_lines(lines[0] if lines else "", lines)


def call_xai_ocr(image_path: Path, locale_folder: str, api_key: str) -> Tuple[str, str]:
    """✅ 传入 api_key"""
    if not api_key:
        return "", "API key is empty"

    url = f"{XAI_API_BASE.rstrip('/')}/chat/completions"
    data_url = image_to_data_url(image_path)
    prompt = build_prompt(locale_folder)

    # CherryStudio 配置：temperature=0.3, top_p=1
    payload = {
        "model": MODEL_NAME,
        "temperature": 0.3,  # 设置为0.3，降低随机性
        "top_p": 1,  # 设置为1，确保使用全局采样
        "max_tokens": 250,
        "messages": [
            {"role": "system", "content": "You are a precise OCR engine."},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": data_url}},
                ],
            },
        ],
    }

    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}

    last_err = ""
    for attempt in range(MAX_RETRIES + 1):
        try:
            resp = requests.post(url, headers=headers, data=json.dumps(payload), timeout=TIMEOUT_SECONDS)

            # 429/5xx：退避重试
            if resp.status_code in (429, 500, 502, 503, 504):
                last_err = f"HTTP {resp.status_code}: {resp.text[:300]}"
                time.sleep(1.2 * (2 ** attempt))
                continue

            if resp.status_code != 200:
                return "", f"HTTP {resp.status_code}: {resp.text[:500]}"

            j = resp.json()
            if isinstance(j, dict) and j.get("choices"):
                msg = j["choices"][0].get("message", {})
                content = (msg.get("content") or "").strip()
                return content, ""

            last_err = f"Unexpected response shape: {str(j)[:300]}"
            time.sleep(1.2 * (2 ** attempt))
        except Exception as e:
            last_err = str(e)
            time.sleep(1.2 * (2 ** attempt))

    return "", last_err


def save_raw_response(root: Path, locale_folder: str, page: int, img_path: Path, raw: str) -> str:
    raw_dir = root / RAW_DIRNAME
    raw_dir.mkdir(exist_ok=True)

    safe_stem = re.sub(r"[^a-zA-Z0-9_\-\.]+", "_", img_path.stem)
    safe_locale = re.sub(r"[^a-zA-Z0-9_\-\.]+", "_", locale_folder)
    out_txt = raw_dir / f"{safe_locale}__{page}__{safe_stem}.txt"
    out_txt.write_text(raw or "", encoding="utf-8")
    return str(out_txt)


def merge_cell_text(existing: Optional[str], new_lines: List[str]) -> str:
    old_lines = []
    if existing and str(existing).strip():
        old_lines = [re.sub(r"\s+", " ", ln).strip() for ln in str(existing).splitlines() if ln.strip()]

    merged = dedupe_keep_order(old_lines + new_lines)
    merged = remove_substrings(merged)

    primary = merged[0] if merged else ""
    merged = compress_lines(primary, merged)

    if len(merged) > MAX_LINES_PER_CELL:
        head = merged[: MAX_LINES_PER_CELL - 1]
        rest = merged[MAX_LINES_PER_CELL - 1 :]
        head.append(OVERFLOW_JOIN_WITH.join(rest))
        merged = head

    return "\n".join(merged)


def pick_sheet_key_by_locale(locale_folder: str) -> str:
    """pt-BR / es-LAS -> LATAM；其它 -> Global"""
    lk = normalize_key(locale_folder)
    return LATAM_SHEET_NAME if lk in LATAM_LOCALES else GLOBAL_SHEET_NAME


def build_sheet_context(wb: openpyxl.Workbook) -> Dict[str, dict]:
    """
    构建两张表的索引信息：
      ctx['global'] / ctx['latam'] -> { ws, header_map, page_to_row }
    """
    ws_global = get_sheet_case_insensitive(wb, GLOBAL_SHEET_NAME)
    ws_latam = get_sheet_case_insensitive(wb, LATAM_SHEET_NAME)

    ctx = {}
    for key, ws in [(GLOBAL_SHEET_NAME, ws_global), (LATAM_SHEET_NAME, ws_latam)]:
        header_map = build_header_map(ws)
        if "page" not in header_map:
            raise RuntimeError(f"工作表 '{ws.title}' 第一行必须有 'Page' 列（大小写不敏感）。")
        page_col = header_map["page"]
        page_to_row = build_page_row_map(ws, page_col)
        ctx[key] = {"ws": ws, "header_map": header_map, "page_to_row": page_to_row}
    return ctx


def resolve_row_col_for_sheet(page: int, locale_key: str, sheet: dict) -> Tuple[Optional[int], Optional[int]]:
    """在指定 sheet 里解析 row/col"""
    page_to_row = sheet["page_to_row"]
    header_map = sheet["header_map"]

    row = page_to_row.get(page)
    col = header_map.get(locale_key) or header_map.get(locale_key.split("-")[0])
    return row, col


def build_tasks(root: Path, images: List[Path], sheet_ctx: Dict[str, dict]) -> Tuple[List[dict], List[dict]]:
    """
    预处理：把有效图片整理成任务列表
    - 先按规则分 sheet
    - 若目标 sheet 缺页码或缺列，则自动兜底到另一张 sheet（避免你的 Excel 结构调整导致全挂）
    """
    tasks = []
    pre_errors = []

    for img_path in images:
        locale_folder = detect_locale_folder(root, img_path)
        if not locale_folder:
            continue

        page = extract_first_int(img_path.stem)
        if page is None:
            pre_errors.append({"file": str(img_path), "reason": "Cannot parse page number from filename", "sheet": "", "raw_file": ""})
            continue

        locale_key = normalize_key(locale_folder)
        preferred_sheet_key = pick_sheet_key_by_locale(locale_folder)
        fallback_sheet_key = GLOBAL_SHEET_NAME if preferred_sheet_key == LATAM_SHEET_NAME else LATAM_SHEET_NAME

        preferred_sheet = sheet_ctx[preferred_sheet_key]
        fallback_sheet = sheet_ctx[fallback_sheet_key]

        row, col = resolve_row_col_for_sheet(page, locale_key, preferred_sheet)

        # ✅ 兜底：如果目标 sheet 没找到页或列，就去另一张 sheet 找
        used_sheet_key = preferred_sheet_key
        if row is None or col is None:
            row2, col2 = resolve_row_col_for_sheet(page, locale_key, fallback_sheet)
            if row2 is not None and col2 is not None:
                row, col = row2, col2
                used_sheet_key = fallback_sheet_key

        if row is None:
            pre_errors.append({
                "file": str(img_path),
                "reason": f"Page {page} not found in Excel Page column",
                "sheet": sheet_ctx[used_sheet_key]["ws"].title,
                "raw_file": ""
            })
            continue

        if col is None:
            pre_errors.append({
                "file": str(img_path),
                "reason": f"Excel 中找不到对应语言列：{locale_folder}",
                "sheet": sheet_ctx[used_sheet_key]["ws"].title,
                "raw_file": ""
            })
            continue

        tasks.append({
            "img_path": img_path,
            "locale": locale_folder,
            "page": page,
            "sheet_key": used_sheet_key,
            "sheet_title": sheet_ctx[used_sheet_key]["ws"].title,
            "row": row,
            "col": col,
        })

    return tasks, pre_errors


def worker(task: dict, api_key: str, root: Path) -> dict:
    """
    并发线程执行：调用API + 保存raw + 解析lines
    返回 dict，主线程负责写Excel
    """
    img_path: Path = task["img_path"]
    locale_folder = task["locale"]
    page = task["page"]

    raw, err = call_xai_ocr(img_path, locale_folder, api_key=api_key)

    raw_file = ""
    if SAVE_RAW and raw:
        raw_file = save_raw_response(root, locale_folder, page, img_path, raw)

    if err:
        return {
            "ok": False,
            "file": str(img_path),
            "reason": err,
            "raw_file": raw_file,
            "sheet_key": task["sheet_key"],
            "sheet_title": task["sheet_title"],
        }

    lines = parse_ocr_output_to_lines(raw)
    if not lines:
        return {
            "ok": False,
            "file": str(img_path),
            "reason": "OCR returned empty text",
            "raw_file": raw_file,
            "sheet_key": task["sheet_key"],
            "sheet_title": task["sheet_title"],
        }

    return {
        "ok": True,
        "file": str(img_path),
        "sheet_key": task["sheet_key"],
        "sheet_title": task["sheet_title"],
        "row": task["row"],
        "col": task["col"],
        "lines": lines,
        "raw_file": raw_file,
    }


def main():
    # 读取 key 列表（忽略空）
    keys = [k for k in XAI_API_KEYS if k]
    if not keys:
        print("❌ 环境变量 XAI_API_KEYS 没有可用 key，请先配置")
        return

    max_workers = min(MAX_WORKERS, len(keys))
    key_cycle = itertools.cycle(keys)

    root_str = input("请输入根文件夹路径（包含各语言子文件夹以及 ocr.xlsx/OCR.xlsx）：").strip().strip('"')
    root = Path(root_str)
    if not root.exists():
        print("❌ 路径不存在。")
        return

    excel_path = find_excel_in_root(root)

    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = excel_path.with_name(f"{excel_path.stem}_backup_{ts}{excel_path.suffix}")
    shutil.copy2(excel_path, backup_path)

    wb = openpyxl.load_workbook(excel_path)

    # ✅ 必须同时拿到 Global / LATAM（不能用 wb.active）
    sheet_ctx = build_sheet_context(wb)

    images = iter_images(root)
    if not images:
        print("❌ 未找到任何图片。")
        return

    # 预处理任务（按 locale 自动分配到 Global/LATAM；失败自动兜底到另一张）
    tasks, errors = build_tasks(root, images, sheet_ctx)
    if not tasks:
        print("❌ 没有任何可执行OCR的任务（检查页码/语言列是否匹配）")
        if errors:
            pd.DataFrame(errors).to_csv(root / "ocr_errors.csv", index=False, encoding="utf-8-sig")
            print(f"⚠️ 错误日志：{root/'ocr_errors.csv'}")
        return

    if SAVE_RAW:
        (root / RAW_DIRNAME).mkdir(exist_ok=True)

    # 并发 OCR
    results = []
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        futures = []
        for t in tasks:
            api_key = next(key_cycle)  # 轮换key
            futures.append(ex.submit(worker, t, api_key, root))

        for fu in tqdm(as_completed(futures), total=len(futures), desc=f"OCR (workers={max_workers})"):
            results.append(fu.result())

    # 主线程写 Excel（按 sheet_key 写入对应 tab）
    updated = 0
    for r in results:
        if not r["ok"]:
            errors.append({
                "file": r["file"],
                "reason": r["reason"],
                "sheet": r.get("sheet_title", ""),
                "raw_file": r.get("raw_file", "")
            })
            continue

        ws = sheet_ctx[r["sheet_key"]]["ws"]
        cell = ws.cell(r["row"], r["col"])
        cell.value = merge_cell_text(cell.value, r["lines"])
        cell.alignment = Alignment(wrap_text=True)
        updated += 1

    wb.save(excel_path)

    if errors:
        pd.DataFrame(errors).to_csv(root / "ocr_errors.csv", index=False, encoding="utf-8-sig")

    print("\n✅ 完成")
    print(f"📄 已写入：{excel_path}")
    print(f"🧾 备份文件：{backup_path}")
    print(f"✅ 写入/更新单元格数：{updated}")
    if SAVE_RAW:
        print(f"🧾 原始返回目录：{root / RAW_DIRNAME}")
    if errors:
        print(f"⚠️ 错误日志：{root/'ocr_errors.csv'}")


if __name__ == "__main__":
    main()
