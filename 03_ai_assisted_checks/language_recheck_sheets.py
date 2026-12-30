# -*- coding: utf-8 -*-
"""
仅重检两种语言（sheet名）：印度尼西亚语/印尼语、土耳其语/土耳其文
步骤：
  1) 打开Excel，仅对上面两个sheet，先清空 F/G 列（保留表头）
  2) 每 3 行抽检（C2、C5、C8…），用 DeepSeek 判断
  3) F=Language check（Correct/Incorrect），G=Reason（Incorrect 才写）
  4) 收尾：自适应列宽（上限60）、F列添加筛选、所有单元格左对齐
"""

import os
import re
import sys
import time
import math
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Tuple, Dict

import requests
import pandas as pd

# ========== DeepSeek API Keys ==========
# API 密钥从环境变量读取，多个 key 用英文逗号分隔，例如：
#   set DEEPSEEK_API_KEYS=key1,key2      (Windows CMD)
#   $env:DEEPSEEK_API_KEYS="key1,key2"   (PowerShell)
API_KEYS = [k.strip() for k in os.environ.get("DEEPSEEK_API_KEYS", "").split(",") if k.strip()]

# 只处理的 sheet（中文名）
TARGET_SHEETS = {
    "印度尼西亚语", "印尼语",
    "土耳其语", "土耳其文",
}

# 进度条（可选）
try:
    from tqdm import tqdm
except Exception:
    tqdm = None


# ========== 小工具 ==========
def only_non_letters(text: str) -> bool:
    """纯数字/符号/表情/空白/仅URL/邮箱/型号样式 → 我们直接判 Correct（无需调用API）"""
    if text is None:
        return True
    s = str(text).strip()
    if not s:
        return True
    s = re.sub(r'https?://\S+|www\.\S+', '', s)
    s = re.sub(r'\b\S+@\S+\.\S+\b', '', s)
    # 像 AB-123 / RTX4090 / SKU-9921 之类的型号
    tokens = re.findall(r"[A-Za-z0-9._/-]+", s)
    if tokens:
        def looks_model(tok: str) -> bool:
            return bool(re.search(r"\d", tok)) or (tok.isupper() and len(tok) <= 4)
        if all(looks_model(t) for t in tokens):
            return True
    for ch in s:
        if ch.isalpha():
            return False
    return True


def normalize_language_name(name: str) -> str:
    n = str(name).strip()
    mapping = {
        "印度尼西亚语": "印度尼西亚语（Indonesian, id）",
        "印尼语": "印度尼西亚语（Indonesian, id）",
        "土耳其语": "土耳其语（Turkish, tr）",
        "土耳其文": "土耳其语（Turkish, tr）",
    }
    return mapping.get(n, n)


def build_prompt(texts: List[str], tab_language_label: str) -> str:
    """
    让 DeepSeek 严格按规则判：
      - 只有“整句完全不是目标语言”时，才标记 Incorrect；
      - 只要出现任意目标语言字符/词/词缀，或混有其它语言/数字/符号/表情/品牌/网址/地址/电话/型号等，都判 Correct；
      - 无法判断时，给 Unknown，并写简短原因。
    """
    numbered = "\n".join(f"{i+1}. {t}" for i, t in enumerate(texts))
    rules = f"""
你将收到多条带编号的文本。目标语言：{tab_language_label}
只在“整句完全不是该语言”时标记为“Incorrect”；其余（包括包含该语言片段、夹杂其它语言、拼写变体、数字/符号/表情/品牌/网址/地址/电话/型号等）一律标记为“Correct”。
若无法判断，标为“Unknown - <原因>”。

逐条输出，与输入行数一致，允许格式（逐条一行）：
n. Correct
n. Incorrect - <简要原因>
n. Unknown - <原因>
"""
    return rules + "\n文本列表：\n" + numbered


def parse_deepseek_response(response: str, expected_count: int) -> List[Tuple[str, str]]:
    """
    解析模型响应为 [(status, reason), ...]
    status ∈ {"Correct","Incorrect","Unknown"}
    解析不到的条目标为 Unknown，避免静默当 Correct
    """
    out = [None] * expected_count
    pattern = re.compile(r'^\s*(\d+)[\.\)\-]\s*(Correct|Incorrect|Unknown)\b(?:\s*-\s*(.*))?$', re.IGNORECASE)
    lines = [l.strip() for l in response.strip().splitlines() if l.strip()]
    for line in lines:
        m = pattern.match(line)
        if not m:
            continue
        idx = int(m.group(1)) - 1
        if 0 <= idx < expected_count:
            status = m.group(2).capitalize()
            reason = (m.group(3) or "").strip()
            out[idx] = (status, reason)
    for i in range(expected_count):
        if out[i] is None:
            out[i] = ("Unknown", "解析失败或未返回该条")
    return out


# ========== DeepSeek 调用 ==========
class DeepSeekClient:
    def __init__(self, api_key: str):
        self.api_key = api_key
        self.url = "https://api.deepseek.com/v1/chat/completions"
        self.headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        }

    def check_batch(self, prompts: str, max_tokens: int = 1800, temperature: float = 0.0) -> str:
        data = {
            "model": "deepseek-chat",
            "messages": [{"role": "user", "content": prompts}],
            "temperature": temperature,
            "max_tokens": max_tokens,
        }
        resp = requests.post(self.url, headers=self.headers, json=data, timeout=120)
        resp.raise_for_status()
        j = resp.json()
        return j["choices"][0]["message"]["content"].strip()


def chunk_indices(items: List[int], size: int) -> List[List[int]]:
    return [items[i:i+size] for i in range(0, len(items), size)]


def process_sheet_with_deepseek(df: pd.DataFrame, sheet_name: str, api_keys: List[str]) -> Tuple[pd.DataFrame, Dict[str, int]]:
    """
    对一个 DataFrame 执行：清空 F/G → 每3行检查 → 写回 F/G；返回统计
    """
    # 确保至少 7 列（F=5, G=6）
    while len(df.columns) < 7:
        df[f"Column_{len(df.columns) + 1}"] = ""

    # 设置 F/G 表头
    df.columns.values[5] = "Language check"  # F列
    df.columns.values[6] = "Reason"          # G列

    # 先清空 F/G（保留表头）
    df.iloc[:, 5] = ""
    df.iloc[:, 6] = ""

    # 每 3 行抽检：C2、C5、C8...
    rows = list(range(1, len(df), 3))

    # 预处理：无字母类直接判 Correct，减少API开销
    need_call: List[int] = []
    prelim: Dict[int, Tuple[str, str]] = {}

    for r in rows:
        val = df.iloc[r, 2]
        s = "" if pd.isna(val) else str(val)
        if only_non_letters(s):
            prelim[r] = ("Correct", "")
        else:
            need_call.append(r)

    # 若全部都被本地规则放行，直接写回
    if not need_call:
        for r in rows:
            st, rsn = prelim.get(r, ("Correct", ""))
            df.iloc[r, 5] = st
            df.iloc[r, 6] = rsn if st == "Incorrect" else ""
        stats = {
            "total": len(rows),
            "correct": sum(1 for r in rows if df.iloc[r, 5] == "Correct"),
            "incorrect": sum(1 for r in rows if df.iloc[r, 5] == "Incorrect"),
        }
        return df, stats

    # DeepSeek 并发调用（轮询多 key）
    lang_label = normalize_language_name(sheet_name)
    batch_size = 40  # 单次请求的行数，避免提示/回复过长
    idx_batches = chunk_indices(need_call, batch_size)

    # 进度条/显示
    iterator = list(enumerate(idx_batches, 1))
    if tqdm:
        iterator = tqdm(iterator, total=len(idx_batches), desc=f"{sheet_name}：DeepSeek 批次", unit="batch", leave=False)

    # 轮询 keys
    key_lock = threading.Lock()
    key_cycle = list(api_keys)
    key_idx = 0

    def next_key() -> str:
        nonlocal key_idx
        with key_lock:
            key = key_cycle[key_idx % len(key_cycle)]
            key_idx += 1
            return key

    results_map: Dict[int, Tuple[str, str]] = {}

    def handle_batch(idx_list: List[int]) -> Dict[int, Tuple[str, str]]:
        # 组装批次文本
        texts = []
        for r in idx_list:
            val = df.iloc[r, 2]
            s = "" if pd.isna(val) else str(val).replace("\n", " ").replace("\\n", " ").strip()
            texts.append(s if s else "(空)")
        prompt = build_prompt(texts, lang_label)
        key = next_key()
        client = DeepSeekClient(key)
        try:
            resp = client.check_batch(prompt)
            parsed = parse_deepseek_response(resp, len(texts))
        except Exception as e:
            parsed = [("Unknown", f"API调用失败: {e}")] * len(texts)
        # 映射回原行号
        return {r: parsed[i] for i, r in enumerate(idx_list)}

    # 并发跑所有批次
    with ThreadPoolExecutor(max_workers=min(8, len(idx_batches))) as ex:
        future_map = {ex.submit(handle_batch, batch): batch for _, batch in iterator}
        # 如果用了 tqdm，这里 iterator 已经消费，为了显示我们用 leave=False 不再额外更新

        for fut in as_completed(future_map):
            batch_idx_list = future_map[fut]
            try:
                part = fut.result()
                results_map.update(part)
            except Exception as e:
                # 该批次全部 Unknown
                for r in batch_idx_list:
                    results_map[r] = ("Unknown", f"执行异常: {e}")

    # 合并本地预判 + DeepSeek结果；Unknown 记为 Incorrect（带原因）
    for r in rows:
        if r in prelim:
            st, rsn = prelim[r]
        else:
            st, rsn = results_map.get(r, ("Unknown", "缺少返回"))
        st2 = st if st in ("Correct", "Incorrect") else "Incorrect"
        rsn2 = rsn if st2 == "Incorrect" else ""
        df.iloc[r, 5] = st2
        df.iloc[r, 6] = rsn2

    stats = {
        "total": len(rows),
        "correct": sum(1 for r in rows if df.iloc[r, 5] == "Correct"),
        "incorrect": sum(1 for r in rows if df.iloc[r, 5] == "Incorrect"),
    }
    return df, stats


# ========== 收尾格式化（列宽/左对齐/F列筛选） ==========
def format_workbook_columns(file_path: str, sheet_names: List[str]):
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Alignment

    wb = load_workbook(file_path)
    for sn in sheet_names:
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]

        # 全部左对齐
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.alignment = Alignment(horizontal="left", vertical="bottom",
                                           wrap_text=cell.alignment.wrapText if cell.alignment else None)

        # 自适应列宽（最大 60）
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for cell in ws[col_letter]:
                v = cell.value
                if v is None:
                    continue
                s = str(v)
                length = 0
                for ch in s:
                    length += 2 if ord(ch) > 255 else 1
                if length > max_len:
                    max_len = length
            ws.column_dimensions[col_letter].width = max(10, min(max_len + 2, 60))

        # F 列筛选
        max_row = ws.max_row if ws.max_row else 1
        ws.auto_filter.ref = f"F1:F{max_row}"

    wb.save(file_path)


# ========== 主流程 ==========
def process_target_sheets(file_path: str, api_keys: List[str]) -> bool:
    print(f"读取文件: {file_path}", flush=True)
    try:
        xls = pd.ExcelFile(file_path)
        sheet_names = [s for s in xls.sheet_names if s in TARGET_SHEETS]
        if not sheet_names:
            print("未找到需处理的sheet（仅处理：印度尼西亚语/印尼语、土耳其语/土耳其文）。", flush=True)
            return False
        print(f"将处理的 sheet：{sheet_names}", flush=True)
    except Exception as e:
        print(f"读取Excel失败: {e}", flush=True)
        return False

    t0 = time.perf_counter()
    processed = []

    for i, sn in enumerate(sheet_names, 1):
        print("\n" + "=" * 60, flush=True)
        print(f"处理 [{i}/{len(sheet_names)}]：{sn}", flush=True)
        print("=" * 60, flush=True)

        try:
            df = pd.read_excel(file_path, sheet_name=sn)
            print(f"读取成功：{len(df)} 行，{len(df.columns)} 列", flush=True)

            df2, stats = process_sheet_with_deepseek(df, sn, api_keys)

            print("保存中...", flush=True)
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
                df2.to_excel(w, sheet_name=sn, index=False)

            print(f"✅ {sn}：Total={stats['total']} | Correct={stats['correct']} | Incorrect={stats['incorrect']}", flush=True)
            processed.append(sn)

        except Exception as e:
            print(f"处理 {sn} 出错：{e}", flush=True)
            import traceback; traceback.print_exc()
            continue

    # 收尾格式化
    try:
        if processed:
            format_workbook_columns(file_path, processed)
            print("📐 已完成：自适应列宽 + F列筛选 + 左对齐。", flush=True)
    except Exception as e:
        print(f"收尾格式化失败（不影响数据）：{e}", flush=True)

    print(f"\n全部完成，用时 {time.perf_counter()-t0:.1f}s", flush=True)
    return True


# ========== 运行入口 ==========
def get_file_path() -> str:
    while True:
        path = input("请输入要检查的Excel文件路径: ").strip().strip('"\'')
        if not path:
            print("路径不能为空，请重新输入", flush=True); continue
        if not os.path.exists(path):
            print(f"文件不存在: {path}", flush=True); continue
        if not path.lower().endswith(('.xlsx', '.xls')):
            print("请提供 Excel 文件（.xlsx / .xls）", flush=True); continue
        return path

if __name__ == "__main__":
    # 控制台按行刷新
    try:
        sys.stdout.reconfigure(line_buffering=True)
    except Exception:
        pass

    print("只重检：印度尼西亚语 / 土耳其语（清空F/G后用 DeepSeek 重跑）", flush=True)
    print("=" * 60, flush=True)
    print("规则：只有整句完全不是目标语言才判 Incorrect；其余均 Correct。", flush=True)
    print("结果列：F=Language check，G=Reason；完成后自动：列宽优化 + 左对齐 + F列筛选。", flush=True)
    print("=" * 60, flush=True)

    fp = get_file_path()
    ok = process_target_sheets(fp, API_KEYS)
    print("完成" if ok else "失败", flush=True)
