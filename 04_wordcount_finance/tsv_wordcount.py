from __future__ import annotations

import csv
import re
import sys
from pathlib import Path

import openpyxl  # 新增：用于读取输入扩展名为 .xlsx 的文件
import xlsxwriter  # 用于写入输出的 .xlsx 文件

SCRIPT_VERSION = "v3"  # 升级版本号
TAG_PATTERN = re.compile(r"<[^>]*>")
WORD_COUNT_HEADER = "Word_Count"
CJK_LANGUAGE_PREFIXES = ("chinese", "japanese", "korean")


def read_file(file_path: Path) -> list[list[str]]:
    """根据文件后缀自动选择读取 TSV 或 XLSX，并统一转换为二维字符串列表"""
    suffix = file_path.suffix.lower()

    if suffix == ".tsv":
        with file_path.open("r", encoding="utf-8-sig", newline="") as file:
            return list(csv.reader(file, delimiter="\t"))

    elif suffix == ".xlsx":
        wb = openpyxl.load_workbook(file_path, data_only=True)
        sheet = wb.active
        rows = []
        for row in sheet.iter_rows(values_only=True):
            # 将所有单元格转换为字符串，None 转换为空字符串
            row_cells = [str(cell) if cell is not None else "" for cell in row]
            rows.append(row_cells)
        wb.close()

        # 核心优化：过滤 Excel 末尾可能存在的完全空白行，避免影响句段（Segment）统计
        while rows and all(cell.strip() == "" for cell in rows[-1]):
            rows.pop()

        return rows
    else:
        raise ValueError(f"不支持的文件格式: {suffix}")


def strip_tags(value: str) -> str:
    return TAG_PATTERN.sub("", value)


def is_cjk_language_header(header: str) -> bool:
    normalized_header = header.strip().casefold()
    return normalized_header.startswith(CJK_LANGUAGE_PREFIXES)


def is_cjk_character(character: str) -> bool:
    code_point = ord(character)
    return (
            0x3400 <= code_point <= 0x4DBF
            or 0x4E00 <= code_point <= 0x9FFF
            or 0xF900 <= code_point <= 0xFAFF
            or 0x20000 <= code_point <= 0x2A6DF
            or 0x2A700 <= code_point <= 0x2B73F
            or 0x2B740 <= code_point <= 0x2B81F
            or 0x2B820 <= code_point <= 0x2CEAF
            or 0x30000 <= code_point <= 0x323AF
            or 0x3040 <= code_point <= 0x30FF
            or 0xAC00 <= code_point <= 0xD7AF
    )


def is_latin_digit_token_character(character: str) -> bool:
    return (character.isalpha() or character.isdigit()) and not is_cjk_character(character)


def count_words_latin(value: str) -> int:
    return sum(
        1
        for token in value.split()
        if any(character.isalpha() or character.isdigit() for character in token)
    )


def count_words_cjk(value: str) -> int:
    count = 0
    in_latin_digit_token = False
    for character in value:
        if is_cjk_character(character):
            in_latin_digit_token = False
            count += 1
        elif is_latin_digit_token_character(character):
            if not in_latin_digit_token:
                count += 1
                in_latin_digit_token = True
        else:
            in_latin_digit_token = False
    return count


def count_words(value: str, is_cjk_language: bool) -> int:
    if is_cjk_language:
        return count_words_cjk(value)
    return count_words_latin(value)


def normalize_row(row: list[str], width: int) -> list[str]:
    return row + [""] * (width - len(row))


def create_formats(workbook: xlsxwriter.Workbook) -> dict[str, xlsxwriter.format.Format]:
    return {
        "header": workbook.add_format(
            {"bold": True, "bg_color": "#D9EAF7", "text_wrap": True, "valign": "top"}
        ),
        "text": workbook.add_format({"text_wrap": True, "valign": "top"}),
        "number": workbook.add_format({"num_format": "0", "valign": "top"}),
    }


def write_text_table(
        worksheet: xlsxwriter.worksheet.Worksheet,
        rows: list[list[str]],
        formats: dict[str, xlsxwriter.format.Format],
) -> None:
    for row_index, row in enumerate(rows):
        row_format = formats["header"] if row_index == 0 else formats["text"]
        for column_index, value in enumerate(row):
            worksheet.write_string(row_index, column_index, value, row_format)


def set_column_widths(
        worksheet: xlsxwriter.worksheet.Worksheet,
        rows: list[list[str]],
        overrides: dict[int, int] | None = None,
) -> None:
    overrides = overrides or {}
    column_count = max((len(row) for row in rows), default=0)
    for column_index in range(column_count):
        if column_index in overrides:
            width = overrides[column_index]
        else:
            max_length = max(
                (len(row[column_index]) for row in rows if column_index < len(row)),
                default=0,
            )
            width = min(max(max_length + 2, 12), 60)
        worksheet.set_column(column_index, column_index, width)


def apply_sheet_view(
        worksheet: xlsxwriter.worksheet.Worksheet,
        row_count: int,
        column_count: int,
) -> None:
    worksheet.freeze_panes(1, 0)
    if row_count and column_count:
        worksheet.autofilter(0, 0, row_count - 1, column_count - 1)


def build_workbook(file_path: Path, output_path: Path) -> tuple[int, int]:
    rows = read_file(file_path)
    if not rows:
        raise ValueError(f"文件为空或无有效数据: {file_path}")

    column_count = max(len(row) for row in rows)
    normalized_rows = [normalize_row(row, column_count) for row in rows]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(output_path)
    workbook.set_calc_mode("auto")
    formats = create_formats(workbook)

    raw_sheet = workbook.add_worksheet("Original")
    write_text_table(raw_sheet, normalized_rows, formats)
    set_column_widths(raw_sheet, normalized_rows)
    apply_sheet_view(raw_sheet, len(normalized_rows), column_count)

    wc_sheet = workbook.add_worksheet("WC")
    header = normalized_rows[0]

    # 确保第二列有表头数据
    is_cjk_language = is_cjk_language_header(header[1]) if len(header) > 1 else False
    wc_header = header[:2] + [WORD_COUNT_HEADER] + header[2:]
    for column_index, value in enumerate(wc_header):
        wc_sheet.write_string(0, column_index, value, formats["header"])

    total_words = 0
    segment_count = max(len(normalized_rows) - 1, 0)
    wc_rows_for_width = [wc_header]
    for zero_based_row_index, row in enumerate(normalized_rows[1:], start=1):
        cleaned_text = strip_tags(row[1]) if len(row) > 1 else ""
        word_count = count_words(cleaned_text, is_cjk_language)
        wc_text_row = [row[0], cleaned_text, str(word_count)] + row[2:]
        wc_rows_for_width.append(wc_text_row)

        wc_sheet.write_string(zero_based_row_index, 0, row[0], formats["text"])
        if len(row) > 1:
            wc_sheet.write_string(zero_based_row_index, 1, cleaned_text, formats["text"])
        wc_sheet.write_number(zero_based_row_index, 2, word_count, formats["number"])
        for column_index, value in enumerate(row[2:], start=3):
            wc_sheet.write_string(zero_based_row_index, column_index, value, formats["text"])
        total_words += word_count

    set_column_widths(wc_sheet, wc_rows_for_width, overrides={1: 60, 2: 14})
    apply_sheet_view(wc_sheet, len(wc_rows_for_width), column_count + 1)

    workbook.close()
    return segment_count, total_words


def build_summary(summary_rows: list[tuple[str, int, int]], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(output_path)
    workbook.set_calc_mode("auto")
    formats = create_formats(workbook)

    sheet = workbook.add_worksheet("Summary")
    header = ["File", "Segments", "Total_Words"]
    for column_index, value in enumerate(header):
        sheet.write_string(0, column_index, value, formats["header"])

    rows_for_width = [header]
    for zero_based_row_index, (file_name, segment_count, total_words) in enumerate(summary_rows, start=1):
        sheet.write_string(zero_based_row_index, 0, file_name, formats["text"])
        sheet.write_number(zero_based_row_index, 1, segment_count, formats["number"])
        sheet.write_number(zero_based_row_index, 2, total_words, formats["number"])
        rows_for_width.append([file_name, str(segment_count), str(total_words)])

    total_row = len(summary_rows) + 2
    zero_based_total_row = total_row - 1
    sheet.write_string(zero_based_total_row, 0, "Grand Total", formats["header"])
    sheet.write_formula(zero_based_total_row, 1, f"=SUM(B2:B{total_row - 1})", formats["number"])
    sheet.write_formula(zero_based_total_row, 2, f"=SUM(C2:C{total_row - 1})", formats["number"])
    rows_for_width.append(["Grand Total", "", ""])

    set_column_widths(sheet, rows_for_width, overrides={0: 45, 1: 14, 2: 16})
    apply_sheet_view(sheet, len(rows_for_width), 3)

    workbook.close()


def main() -> None:
    print(f"tsv_wordcount {SCRIPT_VERSION}")

    # 1. 运行时要求用户输入文件夹路径
    while True:
        user_input = input("请输入包含 TSV 或 XLSX 文件的文件夹路径: ").strip(' "\'')
        if not user_input:
            print("路径不能为空，请重新输入。")
            continue

        input_folder = Path(user_input)
        if not input_folder.is_dir():
            print(f"错误：找不到文件夹 '{input_folder}'，请检查路径后重新输入。")
            continue

        break

    output_folder = input_folder / "wordcount_output"

    # 2. 同时检索 .tsv 和 .xlsx 文件
    tsv_files = list(input_folder.glob("*.tsv"))
    # 检索 .xlsx 时排除掉可能由于多次运行产生的汇总文件自身
    xlsx_files = [f for f in input_folder.glob("*.xlsx") if f.name != "total_wordcount_summary.xlsx"]

    # 合并并排序所有待处理文件
    all_files = sorted(tsv_files + xlsx_files, key=lambda x: x.name.lower())

    if not all_files:
        print(f"提示：在文件夹 '{input_folder}' 中没有找到任何 .tsv 或 .xlsx 文件。")
        return

    summary_rows: list[tuple[str, int, int]] = []
    for file_path in all_files:
        # 输出依然会统一存放在 wordcount_output 文件夹内，不会覆盖原来的 xlsx 输入文件
        output_path = output_folder / f"{file_path.stem}.xlsx"
        try:
            segment_count, total_words = build_workbook(file_path, output_path)
            summary_rows.append((file_path.name, segment_count, total_words))
            print(f"Created {output_path} ({segment_count} segments, {total_words} words)")
        except Exception as e:
            print(f"处理文件 {file_path.name} 时出错: {e}")

    if summary_rows:
        summary_path = output_folder / "total_wordcount_summary.xlsx"
        build_summary(summary_rows, summary_path)
        print(f"Created {summary_path}")


if __name__ == "__main__":
    main()