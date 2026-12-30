import re
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment

YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFF200")

# 统一样式
DEFAULT_FONT = Font(name="Calibri", size=11)
DEFAULT_ALIGNMENT = Alignment(horizontal="left", vertical="center")


def normalize_value(value):
    if value is None:
        return ""
    return str(value).strip().replace("\r\n", "\n").replace("\r", "\n")


def parse_filename(filename):
    pattern = r"^Spelling Error Correction Evaluation_([^_]+)_(.+)\.xlsx$"
    match = re.match(pattern, filename, re.IGNORECASE)
    if not match:
        return None, None
    language_code = match.group(1).strip()
    tag = match.group(2).strip()
    return language_code, tag


def find_excel_files(folder_path):
    folder = Path(folder_path)
    if not folder.exists() or not folder.is_dir():
        raise FileNotFoundError(f"路径不存在或不是文件夹：{folder_path}")

    print("正在扫描文件夹中的 Excel 文件...")
    files = []
    for file in folder.iterdir():
        if file.is_file() and file.suffix.lower() == ".xlsx" and not file.name.startswith("~$"):
            lang, tag = parse_filename(file.name)
            if lang and tag:
                files.append(file)

    files = sorted(files, key=lambda x: x.name.lower())
    return files


def choose_two_files(files):
    if len(files) < 2:
        raise ValueError("符合命名规则的 Excel 文件少于 2 个，无法比较。")

    if len(files) == 2:
        print("检测到正好 2 个符合规则的文件，自动比较。")
        return files[0], files[1]

    print("\n检测到多个符合规则的 Excel 文件，请选择要比较的两个文件：")
    for i, f in enumerate(files, start=1):
        print(f"{i}. {f.name}")

    while True:
        choice = input("\n请输入两个序号，用英文逗号分隔，例如 1,2：").strip()
        try:
            idx1, idx2 = [int(x.strip()) for x in choice.split(",")]
            if idx1 == idx2:
                print("两个序号不能相同，请重新输入。")
                continue
            if not (1 <= idx1 <= len(files) and 1 <= idx2 <= len(files)):
                print("序号超出范围，请重新输入。")
                continue
            return files[idx1 - 1], files[idx2 - 1]
        except Exception:
            print("输入格式错误，请重新输入，例如：1,2")


def safe_cell_value(ws, row, col):
    if row > ws.max_row or col > ws.max_column:
        return ""
    return ws.cell(row=row, column=col).value


def apply_cell_style(cell):
    """给单元格应用统一样式"""
    cell.font = DEFAULT_FONT
    cell.alignment = DEFAULT_ALIGNMENT


def auto_adjust_width(ws, min_width=12, max_width=40):
    print("正在调整列宽...")
    for col_cells in ws.columns:
        col_letter = col_cells[0].column_letter
        max_len = 0
        for cell in col_cells:
            val = "" if cell.value is None else str(cell.value)
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 2, max_width))


def format_all_cells(ws):
    """统一设置整个工作表的字体和对齐方式"""
    print("正在统一设置样式（Calibri, 11, 左对齐）...")
    for row in ws.iter_rows():
        for cell in row:
            apply_cell_style(cell)


def build_compare_report(file1, file2, output_folder):
    file1_lang, file1_tag = parse_filename(file1.name)
    file2_lang, file2_tag = parse_filename(file2.name)

    if file1_lang != file2_lang:
        print(f"警告：两个文件的 language code 不一致：{file1_lang} vs {file2_lang}")
        print("仍继续比较，并使用第一个文件的 language code 作为报告名。")

    print(f"\n正在读取文件 1：{file1.name}")
    wb1 = load_workbook(file1, data_only=True)
    ws1 = wb1.worksheets[0]

    print(f"正在读取文件 2：{file2.name}")
    wb2 = load_workbook(file2, data_only=True)
    ws2 = wb2.worksheets[0]

    print(f"文件1最大行数: {ws1.max_row}, 最大列数: {ws1.max_column}")
    print(f"文件2最大行数: {ws2.max_row}, 最大列数: {ws2.max_column}")

    report_wb = Workbook()
    report_ws = report_wb.active
    report_ws.title = "compare"

    max_rows = max(ws1.max_row, ws2.max_row)
    print(f"将处理总行数: {max_rows}")

    # 表头
    for col in range(1, 4):
        cell = report_ws.cell(row=1, column=col, value=safe_cell_value(ws1, 1, col))
        apply_cell_style(cell)

    cell = report_ws.cell(row=1, column=4, value=f"{normalize_value(safe_cell_value(ws1, 1, 4))}_{file1_tag}")
    apply_cell_style(cell)

    cell = report_ws.cell(row=1, column=5, value=f"{normalize_value(safe_cell_value(ws1, 1, 5))}_{file1_tag}")
    apply_cell_style(cell)

    cell = report_ws.cell(row=1, column=6, value=f"{normalize_value(safe_cell_value(ws1, 1, 6))}_{file1_tag}")
    apply_cell_style(cell)

    cell = report_ws.cell(row=1, column=7, value=f"{normalize_value(safe_cell_value(ws2, 1, 4))}_{file2_tag}")
    apply_cell_style(cell)

    cell = report_ws.cell(row=1, column=8, value=f"{normalize_value(safe_cell_value(ws2, 1, 5))}_{file2_tag}")
    apply_cell_style(cell)

    cell = report_ws.cell(row=1, column=9, value=f"{normalize_value(safe_cell_value(ws2, 1, 6))}_{file2_tag}")
    apply_cell_style(cell)

    mismatch_count = 0

    print("开始逐行比较...")
    for row in range(2, max_rows + 1):
        if row % 500 == 0:
            print(f"已处理到第 {row} 行...")

        # A-C
        for col in range(1, 4):
            cell = report_ws.cell(row=row, column=col, value=safe_cell_value(ws1, row, col))
            apply_cell_style(cell)

        # 文件1 D/E/F -> 报告 D/E/F
        for src_col, dst_col in zip([4, 5, 6], [4, 5, 6]):
            cell = report_ws.cell(row=row, column=dst_col, value=safe_cell_value(ws1, row, src_col))
            apply_cell_style(cell)

        # 文件2 D/E/F -> 报告 G/H/I
        for src_col, dst_col in zip([4, 5, 6], [7, 8, 9]):
            cell = report_ws.cell(row=row, column=dst_col, value=safe_cell_value(ws2, row, src_col))
            apply_cell_style(cell)

        d_val = normalize_value(report_ws.cell(row=row, column=4).value)
        e_val = normalize_value(report_ws.cell(row=row, column=5).value)
        g_val = normalize_value(report_ws.cell(row=row, column=7).value)
        h_val = normalize_value(report_ws.cell(row=row, column=8).value)

        if d_val != g_val or e_val != h_val:
            mismatch_count += 1
            for col in range(1, 10):
                report_ws.cell(row=row, column=col).fill = YELLOW_FILL

    # 再统一全表样式一次，防止遗漏
    format_all_cells(report_ws)

    auto_adjust_width(report_ws)

    output_name = f"compare report_{file1_lang}.xlsx"
    output_path = Path(output_folder) / output_name

    print(f"正在保存报告：{output_path}")
    report_wb.save(output_path)

    return output_path, mismatch_count


def main():
    print("=== Excel 合并检查工具 ===")
    folder_path = input("请输入 Excel 文件夹路径：").strip().strip('"')

    try:
        files = find_excel_files(folder_path)

        if not files:
            print("没有找到符合命名规则的 Excel 文件。")
            print("命名示例：Spelling Error Correction Evaluation_en_1.xlsx")
            return

        print(f"\n共找到 {len(files)} 个符合规则的文件：")
        for f in files:
            print(f"- {f.name}")

        file1, file2 = choose_two_files(files)

        print("\n本次比较文件：")
        print(f"1) {file1.name}")
        print(f"2) {file2.name}")

        output_path, mismatch_count = build_compare_report(file1, file2, folder_path)

        print("\n比较完成。")
        print(f"输出报告：{output_path}")
        print(f"标黄行数：{mismatch_count}")

    except Exception as e:
        print(f"\n运行出错：{e}")


if __name__ == "__main__":
    main()