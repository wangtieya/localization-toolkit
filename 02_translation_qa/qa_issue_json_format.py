# -*- coding: utf-8 -*-
"""
修复版 - 处理空列表 [] 情况，不会消失
多条数据在 , 后换行，单条紧凑
"""

import os
import json
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# ==================== 超级完整标点集合 ====================
PUNCTUATION_SET = set(
    r'''. , ? ! ; : ' " ` ~ @ # $ % ^ & * ( ) _ + - = [ ] { } \ | / < > … • · ▪ ▫ – — ― † ‡ © ® ™ °'''
    r'''，。！？；：＂＃￥％＆（）＊＋－＝［］｛｝｜＜＞「」『』《》【】＠＃＄％＾＆＊＿＋｜～｀｟｠｡｢｣､･'''
    r'''· • ※ ★ ☆ ▪ ▫ ━ │ ┏ ┓ ┗ ┛ ╭ ╮ ╰ ╯ ◇ ◆ ■ □ ● ○ ◎ ⊙ ⋆'''
)

def is_punctuation(text):
    if not isinstance(text, str):
        return False
    s = text.strip()
    return bool(s) and all(ch in PUNCTUATION_SET for ch in s)

def deduplicate_punctuation_issues(issues):
    if not issues:
        return []
    result = []
    seen = set()
    for item in issues:
        span = item.get("span", "").strip()
        if is_punctuation(span):
            if span in seen:
                continue
            seen.add(span)
        result.append(item)
    return result

def json_with_newline(data):
    """单条紧凑，多条在 , 后换行"""
    if not data:
        return "[]"  # 关键修复：空列表返回 "[]"
    dumped = json.dumps(data, ensure_ascii=False)
    if len(data) == 1:
        return dumped
    else:
        return dumped.replace("}, {", "},\n{")

def process_single_file(file_path):
    print(f"正在处理: {file_path}")

    df = pd.read_excel(file_path, dtype=str, keep_default_na=False).fillna("")

    # 保留 A~J 列，插入 Note
    df = df.iloc[:, :10].copy()
    df.insert(10, "Note", "")

    for idx in df.index:
        e_val = str(df.iloc[idx, 4]).strip()

        if e_val == "Source completely wrong language":
            df.at[idx, "Note"] = "Source completely wrong language"
            df.iloc[idx, 5:10] = ""

        elif e_val == "Target completely wrong language":
            df.at[idx, "Note"] = "Target completely wrong language"
            d_val = str(df.iloc[idx, 3]).strip()
            new_issue = [{"span": d_val, "severity": "Major", "category": "Other"}]
            df.iat[idx, 5] = json.dumps(new_issue, ensure_ascii=False)

        # 核心处理
        f_val = df.iat[idx, 5]
        if f_val:
            try:
                issues = json.loads(f_val.replace("'", '"'))
                clean_issues = deduplicate_punctuation_issues(issues)

                major = [x for x in clean_issues if x.get("severity") == "Major"]
                minor = [x for x in clean_issues if x.get("severity") == "Minor"]

                df.iat[idx, 5] = json_with_newline(clean_issues)
                df.iat[idx, 6] = len(major) if clean_issues else 0
                df.iat[idx, 7] = len(minor) if clean_issues else 0
                df.iat[idx, 8] = json_with_newline(major) if major else ""
                df.iat[idx, 9] = json_with_newline(minor) if minor else ""

            except:
                df.iat[idx, 6] = 0
                df.iat[idx, 7] = 0
                df.iat[idx, 8] = ""
                df.iat[idx, 9] = ""
                if f_val.strip() == "[]":
                    df.iat[idx, 5] = "[]"  # 保留原 []

    # 删除 E 列
    df = df.drop(columns=df.columns[4])

    # 保存
    with pd.ExcelWriter(file_path, engine='openpyxl', mode='w') as writer:
        df.to_excel(writer, index=False, header=True)

    # 美化格式
    wb = load_workbook(file_path)
    ws = wb.active
    for col in ws.columns:
        col_letter = col[0].column_letter
        max_len = 0
        for cell in col:
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if cell.value:
                lines = str(cell.value).split('\n')
                max_len = max(max_len, max(len(line) for line in lines if line.strip()))
        adjusted_width = min(max_len + 5, 80)
        ws.column_dimensions[col_letter].width = adjusted_width
    wb.save(file_path)

    print(f"完成: {file_path}\n")

# ==================== 主程序 ====================
def main():
    folder = input("请输入要处理的文件夹路径: ").strip().strip('"\'')
    if not os.path.isdir(folder):
        print("路径不存在！")
        return

    files = [f for f in Path(folder).rglob("*.xlsx") if not f.name.startswith("~$")]
    if not files:
        print("未找到 xlsx 文件")
        return

    print(f"共找到 {len(files)} 个文件，开始处理...\n")

    for f in files:
        try:
            process_single_file(f)
        except Exception as e:
            print(f"处理失败 {f} → {e}")

    print("全部处理完成！")

if __name__ == "__main__":
    main()