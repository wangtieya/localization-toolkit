from pathlib import Path
import re
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


INDEX_PATTERN = re.compile(r'^\d+\s*$')
TIME_PATTERN = re.compile(
    r'^\d{2}:\d{2}:\d{2},\d{3}\s*-->\s*\d{2}:\d{2}:\d{2},\d{3}(?:.*)?$'
)


def read_text_with_fallback(file_path: Path):
    """
    尝试用多种常见编码读取 srt
    """
    encodings = [
        "utf-8-sig",
        "utf-8",
        "cp932",
        "shift_jis",
        "utf-16",
        "utf-16-le",
        "utf-16-be",
        "gb18030"
    ]

    last_error = None
    for enc in encodings:
        try:
            text = file_path.read_text(encoding=enc)
            return text, enc
        except Exception as e:
            last_error = e

    raise UnicodeDecodeError(
        "unknown", b"", 0, 1,
        f"无法读取文件 {file_path}，最后一次错误：{last_error}"
    )


def is_blank(line: str) -> bool:
    return line.strip() == ""


def analyze_srt(file_path: Path):
    """
    返回两个列表：
    1) extra_blank_issues: 多余换行问题
    2) over_3_lines_issues: 字幕超过3行问题
    """
    text, encoding_used = read_text_with_fallback(file_path)
    lines = text.splitlines()

    extra_blank_issues = []
    over_3_lines_issues = []

    # ========== 1. 检查“序号前多余换行” ==========
    # 规则：如果某个序号行前面连续空行数 > 1，则记为问题
    # 只在该序号不是文件开头第一个有效内容时判断
    for i, line in enumerate(lines):
        if INDEX_PATTERN.match(line):
            blank_count = 0
            j = i - 1
            while j >= 0 and is_blank(lines[j]):
                blank_count += 1
                j -= 1

            # j >= 0 说明前面确实有上一个有效内容，才有“块之间空行”的概念
            if j >= 0 and blank_count > 1:
                seq = line.strip()
                timecode = ""
                if i + 1 < len(lines) and TIME_PATTERN.match(lines[i + 1].strip()):
                    timecode = lines[i + 1].strip()

                extra_blank_issues.append({
                    "srt文件": str(file_path),
                    "文件名": file_path.name,
                    "序号": seq,
                    "时间轴": timecode,
                    "序号行号": i + 1,
                    "前置空行数": blank_count,
                    "问题说明": f"序号 {seq} 之前有 {blank_count} 个空行，应只有 1 个空行"
                })

    # ========== 2. 检查“每个时间轴下文字是否超过3行” ==========
    i = 0
    while i < len(lines):
        line = lines[i].strip()

        if INDEX_PATTERN.match(line):
            seq = line
            if i + 1 < len(lines) and TIME_PATTERN.match(lines[i + 1].strip()):
                timecode = lines[i + 1].strip()

                # 从时间轴下一行开始收集字幕正文，直到遇到空行
                text_lines = []
                text_start_line_no = i + 3  # Excel中展示用，1-based

                j = i + 2
                while j < len(lines) and not is_blank(lines[j]):
                    text_lines.append(lines[j])
                    j += 1

                # 统计非空正文行
                non_empty_text_lines = [x for x in text_lines if x.strip() != ""]

                if len(non_empty_text_lines) >= 3:
                    over_3_lines_issues.append({
                        "srt文件": str(file_path),
                        "文件名": file_path.name,
                        "序号": seq,
                        "时间轴": timecode,
                        "正文起始行号": text_start_line_no,
                        "正文行数": len(non_empty_text_lines),
                        "问题说明": f"序号 {seq} 的字幕正文有 {len(non_empty_text_lines)} 行，超过 3 行",
                        "正文内容": "\n".join(non_empty_text_lines)
                    })

                i = j
            else:
                i += 1
        else:
            i += 1

    return extra_blank_issues, over_3_lines_issues, encoding_used


def auto_adjust_column_width(ws):
    for col_cells in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            value = "" if cell.value is None else str(cell.value)
            length = max(len(x) for x in value.split("\n")) if "\n" in value else len(value)
            if length > max_len:
                max_len = length
        ws.column_dimensions[col_letter].width = min(max_len + 2, 60)


def style_worksheet(ws):
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True)
    wrap_alignment = Alignment(wrap_text=True, vertical="top")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = wrap_alignment

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = wrap_alignment

    ws.freeze_panes = "A2"
    auto_adjust_column_width(ws)


def save_to_excel(output_path: Path, extra_blank_all, over_3_lines_all, file_summary):
    wb = Workbook()

    # Sheet 1: 多余换行
    ws1 = wb.active
    ws1.title = "多余换行"

    headers1 = [
        "srt文件", "文件名", "序号", "时间轴",
        "序号行号", "前置空行数", "问题说明"
    ]
    ws1.append(headers1)
    for item in extra_blank_all:
        ws1.append([
            item["srt文件"],
            item["文件名"],
            item["序号"],
            item["时间轴"],
            item["序号行号"],
            item["前置空行数"],
            item["问题说明"],
        ])
    style_worksheet(ws1)

    # Sheet 2: 超过3行
    ws2 = wb.create_sheet("字幕超过3行")

    headers2 = [
        "srt文件", "文件名", "序号", "时间轴",
        "正文起始行号", "正文行数", "问题说明", "正文内容"
    ]
    ws2.append(headers2)
    for item in over_3_lines_all:
        ws2.append([
            item["srt文件"],
            item["文件名"],
            item["序号"],
            item["时间轴"],
            item["正文起始行号"],
            item["正文行数"],
            item["问题说明"],
            item["正文内容"],
        ])
    style_worksheet(ws2)

    # Sheet 3: 汇总
    ws3 = wb.create_sheet("汇总")
    headers3 = ["srt文件", "文件名", "编码", "多余换行问题数", "超过3行问题数"]
    ws3.append(headers3)
    for item in file_summary:
        ws3.append([
            item["srt文件"],
            item["文件名"],
            item["编码"],
            item["多余换行问题数"],
            item["超过3行问题数"],
        ])
    style_worksheet(ws3)

    wb.save(output_path)


def main():
    print("=== SRT 检查工具 ===")
    folder_input = input("请输入要检查的文件夹路径：").strip().strip('"')

    target_folder = Path(folder_input)
    if not target_folder.exists():
        print(f"路径不存在：{target_folder}")
        return

    if not target_folder.is_dir():
        print(f"这不是文件夹：{target_folder}")
        return

    srt_files = list(target_folder.rglob("*.srt"))
    if not srt_files:
        print("该路径下没有找到任何 .srt 文件。")
        return

    extra_blank_all = []
    over_3_lines_all = []
    file_summary = []

    print(f"共找到 {len(srt_files)} 个 srt 文件，开始检查...\n")

    for srt_file in srt_files:
        try:
            extra_blank_issues, over_3_lines_issues, encoding_used = analyze_srt(srt_file)

            extra_blank_all.extend(extra_blank_issues)
            over_3_lines_all.extend(over_3_lines_issues)

            file_summary.append({
                "srt文件": str(srt_file),
                "文件名": srt_file.name,
                "编码": encoding_used,
                "多余换行问题数": len(extra_blank_issues),
                "超过3行问题数": len(over_3_lines_issues),
            })

            print(
                f"[完成] {srt_file.name} | 多余换行: {len(extra_blank_issues)} | "
                f"超过3行: {len(over_3_lines_issues)} | 编码: {encoding_used}"
            )

        except Exception as e:
            file_summary.append({
                "srt文件": str(srt_file),
                "文件名": srt_file.name,
                "编码": "读取失败",
                "多余换行问题数": "读取失败",
                "超过3行问题数": "读取失败",
            })
            print(f"[失败] {srt_file.name} | 错误：{e}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = target_folder / f"srt检查结果_{timestamp}.xlsx"

    save_to_excel(output_path, extra_blank_all, over_3_lines_all, file_summary)

    print("\n=== 检查完成 ===")
    print(f"Excel 已保存到：{output_path}")
    print(f"多余换行问题总数：{len(extra_blank_all)}")
    print(f"超过3行问题总数：{len(over_3_lines_all)}")


if __name__ == "__main__":
    main()