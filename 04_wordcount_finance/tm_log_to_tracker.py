# -*- coding: utf-8 -*-
"""
批量处理 .log 文件并填充到 xlsx 的 Financial Tracker sheet（追加模式）
"""

import os
import re
import openpyxl
from pathlib import Path

# 每字单价，按实际合同修改
RATE_A = 0.0003
RATE_B = 0.0002


def parse_log(file_path, at_value):
    with open(file_path, 'r', encoding='utf-8') as f:
        content = f.read()

    # 提取语言 ( > 后的部分 )
    lang_match = re.search(r'Language direction:\s*en_us\s*>\s*(\w+_\w+)', content)
    language = lang_match.group(1) if lang_match else 'Unknown'

    # 使用正则匹配每个 File 块 (忽略 Total 总结)
    file_matches = list(re.finditer(
        r'File:\s+(.*?)\nDate:\s+.*?\nProject:\s+.*?\nLanguage direction:\s+.*?\n\nMatch Types\s+Segments\s+Words\s+Percent\n(.*?)\nTotal\s+.*?\nChars/word\s+.*?(?=\nFile:|$)',
        content, re.DOTALL
    ))

    data = []

    match_types = {
        'Repetitions': 'Q',
        'Context Match': 'R',
        '100%': 'S',
        '95% - 99%': 'T',
        '85% - 94%': 'U',
        '75% - 84%': 'V',
        '50% - 74%': 'W',
        'No Match': 'Y'
    }

    for match in file_matches:
        full_filename = match.group(1).strip()

        # 提取短文件名 (: 后 - 前的内容)
        short_match = re.match(r'(.*?)\s*-\s*Loc file\.xlsx$', full_filename)
        short_filename = short_match.group(1).strip() if short_match else full_filename.replace('- Loc file.xlsx',
                                                                                                '').replace(
            ' - Loc file.xlsx', '').strip()

        table = match.group(2)
        words = {k: 0 for k in match_types}

        for line in table.splitlines():
            if not line.strip() or 'Translated' in line or 'Format Change' in line:
                continue
            parts = re.split(r'\s{2,}', line.strip())
            if len(parts) >= 4:
                mt = parts[0]
                if mt in match_types:
                    try:
                        words[mt] = int(parts[2])  # Words 列
                    except ValueError:
                        pass

        row = {
            'M': language,
            'F': short_filename,
            'I': full_filename,
        }
        row.update({match_types[mt]: words[mt] for mt in match_types})

        # Z = Q + R + S + T + U + V + W + Y
        z = sum(row.get(col, 0) for col in list(match_types.values()))
        row['Z'] = z

        # X = Z - R - S, AA = X
        x = z - row.get('R', 0) - row.get('S', 0)
        row['X'] = x
        row['AA'] = x

        # 根据用户选择的模式动态设置 AT 列的值
        row['AT'] = at_value
        row['BD'] = row['AT'] * x

        data.append(row)

    return data


def main():
    folder = input("请输入文件夹路径: ").strip().strip('"\'')
    folder_path = Path(folder)
    if not folder_path.is_dir():
        print("路径不存在！")
        return

    # 新增：让用户输入模式并设定 AT 的值
    at_value = 0
    while True:
        mode = input("请输入费率模式 (A 或 B): ").strip().upper()
        if mode == 'A':
            at_value = RATE_A
            break
        elif mode == 'B':
            at_value = RATE_B
            break
        else:
            print("输入无效，请重新输入 'A' 或 'B'。")

    # 找所有 .log 文件
    log_files = list(folder_path.glob("*.log"))
    if not log_files:
        print("未找到 .log 文件！")
        return

    # 找唯一 xlsx 文件
    xlsx_files = list(folder_path.glob("*.xlsx"))
    if len(xlsx_files) != 1:
        print("文件夹下必须有且只有一个 .xlsx 文件！")
        return
    xlsx_path = xlsx_files[0]

    all_data = []
    for log in log_files:
        print(f"处理 {log.name} ...")
        # 将确定的 at_value 传入解析函数
        all_data.extend(parse_log(log, at_value))

    if not all_data:
        print("未提取到任何数据！")
        return

    # 打开 xlsx，Financial Tracker sheet
    wb = openpyxl.load_workbook(xlsx_path)
    if 'Financial Tracker' not in wb.sheetnames:
        print("未找到 'Financial Tracker' sheet！")
        return
    ws = wb['Financial Tracker']

    # 自动找起始行：从当前最大行的下一行开始（追加模式）
    start_row = ws.max_row + 1 if ws.max_row > 1 else 2  # 如果有表头，从第2行开始；否则追加

    col_map = {
        'F': 'F',
        'I': 'I',
        'M': 'M',
        'Q': 'Q',
        'R': 'R',
        'S': 'S',
        'T': 'T',
        'U': 'U',
        'V': 'V',
        'W': 'W',
        'Y': 'Y',
        'Z': 'Z',
        'X': 'X',
        'AA': 'AA',
        'AT': 'AT',
        'BD': 'BD'
    }

    for idx, row_data in enumerate(all_data, start=start_row):
        for key, col in col_map.items():
            ws[f"{col}{idx}"] = row_data.get(key, 0)

    wb.save(xlsx_path)
    print(f"数据已追加到 {xlsx_path} 的 Financial Tracker sheet（从行 {start_row} 开始）！")


if __name__ == "__main__":
    main()