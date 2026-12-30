import sys
import pythoncom
from pathlib import Path

from openpyxl import load_workbook, Workbook
import win32com.client as win32


def to_number(value):
    """尽量把单元格值转成数字，失败返回 0"""
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if text == "":
            return 0.0
        try:
            return float(text)
        except ValueError:
            return 0.0
    return 0.0


def build_report_b_cells():
    """构造 C2 所需的所有单元格地址"""
    cols = ["G", "J", "M", "P", "S", "V", "Y", "AB", "AE", "AH", "AK"]
    cells = []
    for col in cols:
        for row in range(3, 9):  # 3~8
            cells.append(f"{col}{row}")
    cells.append("D15")
    return cells


def refresh_excel_file_with_com(excel_app, file_path):
    """
    用本机 Excel 打开文件、刷新公式、保存、关闭
    返回: (success: bool, error_message: str | None)
    """
    wb = None
    try:
        wb = excel_app.Workbooks.Open(str(file_path), UpdateLinks=0, ReadOnly=False)

        # 强制刷新计算
        excel_app.CalculateFullRebuild()

        # 某些文件需要触发工作簿级计算
        try:
            wb.RefreshAll()
        except Exception:
            pass

        excel_app.CalculateUntilAsyncQueriesDone()
        excel_app.CalculateFullRebuild()

        wb.Save()
        wb.Close(SaveChanges=True)
        wb = None
        return True, None

    except Exception as e:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        return False, str(e)


def sum_cells(ws, cell_refs):
    total = 0.0
    for ref in cell_refs:
        total += to_number(ws[ref].value)
    return total


def sum_row_9_numbers(ws):
    """第二个 tab 第9行所有数字求和"""
    total = 0.0
    for cell in ws[9]:
        total += to_number(cell.value)
    return total


def main():
    folder_input = input("请输入存放 xlsx 文件的文件夹路径：").strip().strip('"').strip("'")
    folder = Path(folder_input)

    if not folder.exists() or not folder.is_dir():
        print("路径无效：不是有效文件夹。")
        sys.exit(1)

    support_h8_sum = 0.0   # 写入 A2
    support_j8_sum = 0.0   # 写入 B2
    report_b_c2_sum = 0.0     # 写入 C2
    report_b_d2_sum = 0.0     # 写入 D2

    warnings = []
    report_b_cells = build_report_b_cells()

    files = sorted([f for f in folder.iterdir() if f.suffix.lower() == ".xlsx"])

    if not files:
        print("该文件夹下没有找到 xlsx 文件。")
        sys.exit(0)

    # 初始化 COM
    pythoncom.CoInitialize()
    excel = None

    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.EnableEvents = False
        excel.Interactive = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3  # 禁用宏

        for file_path in files:
            file_name = file_path.name

            # 跳过临时文件
            if file_name.startswith("~$"):
                continue

            # 跳过结果文件本身
            if file_name.lower() == "result.xlsx":
                continue

            print(f"正在处理: {file_name}")

            # 先用 Excel 刷新公式并保存
            ok, err = refresh_excel_file_with_com(excel, file_path)
            if not ok:
                warnings.append(f"{file_name}: Excel刷新/保存失败 -> {err}")
                continue

            # 再用 openpyxl 读取刷新后的结果
            try:
                wb = load_workbook(file_path, data_only=True)

                if len(wb.worksheets) < 2:
                    warnings.append(f"{file_name}: 没有第二个tab，已跳过")
                    continue

                ws = wb.worksheets[1]

                # Report A -> A2 / B2
                if "Report A" in file_name:
                    support_h8_sum += to_number(ws["H8"].value)
                    support_j8_sum += to_number(ws["J8"].value)

                # Report B -> C2 / D2
                if "Report B" in file_name:
                    report_b_c2_sum += sum_cells(ws, report_b_cells)
                    report_b_d2_sum += sum_row_9_numbers(ws) + to_number(ws["F15"].value)

            except Exception as e:
                warnings.append(f"{file_name}: 读取计算结果失败 -> {e}")

        # 写入结果
        result_path = folder / "result.xlsx"

        if result_path.exists():
            try:
                result_wb = load_workbook(result_path)
                result_ws = result_wb.active
            except Exception:
                result_wb = Workbook()
                result_ws = result_wb.active
        else:
            result_wb = Workbook()
            result_ws = result_wb.active

        result_ws["A1"] = "Report A - H8 Sum"
        result_ws["B1"] = "Report A - J8 Sum"
        result_ws["C1"] = "Report B - Specified Cells Sum"
        result_ws["D1"] = "Report B - Row 9 Numbers + F15 Sum"

        result_ws["A2"] = support_h8_sum
        result_ws["B2"] = support_j8_sum
        result_ws["C2"] = report_b_c2_sum
        result_ws["D2"] = report_b_d2_sum

        result_ws["F1"] = "Warnings / Errors"
        for idx, msg in enumerate(warnings, start=2):
            result_ws[f"F{idx}"] = msg

        result_wb.save(result_path)

        print("\n处理完成。")
        print(f"结果文件: {result_path}")
        print(f"A2 = {support_h8_sum}")
        print(f"B2 = {support_j8_sum}")
        print(f"C2 = {report_b_c2_sum}")
        print(f"D2 = {report_b_d2_sum}")

        if warnings:
            print("\n以下文件存在警告或错误：")
            for msg in warnings:
                print("-", msg)

    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()