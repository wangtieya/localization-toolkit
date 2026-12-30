import os
import re
from pathlib import Path

import win32com.client as win32


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    name = name.strip().rstrip(".")
    return name or "Sheet"


def split_one_file(excel, xlsx_path: Path, out_dir: Path):
    wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=False)

    base = xlsx_path.stem
    sheet_count = wb.Worksheets.Count

    for i in range(1, sheet_count + 1):
        ws = wb.Worksheets(i)
        tab_name = ws.Name
        safe_tab = sanitize_filename(tab_name)

        out_path = out_dir / f"{base}_{safe_tab}.xlsx"
        if out_path.exists():
            k = 2
            while True:
                candidate = out_dir / f"{base}_{safe_tab}_{k}.xlsx"
                if not candidate.exists():
                    out_path = candidate
                    break
                k += 1

        # 新建工作簿（默认会带 Sheet1/2/3，等会删除）
        new_wb = excel.Workbooks.Add()

        # 复制当前工作表到新工作簿（Excel 原生复制，最完整）
        ws.Copy(Before=new_wb.Worksheets(1))

        # 删除新工作簿里多余的默认 sheet（保留刚复制过来的那张）
        # 复制后，目标sheet通常会成为 Worksheets(1)，其余是默认sheet
        while new_wb.Worksheets.Count > 1:
            new_wb.Worksheets(2).Delete()

        # 保存
        # 51 = xlOpenXMLWorkbook (.xlsx)
        new_wb.SaveAs(str(out_path), FileFormat=51)
        new_wb.Close(SaveChanges=False)

    wb.Close(SaveChanges=False)


def main():
    folder = input("请输入包含xlsx的文件夹路径：").strip().strip('"')
    in_dir = Path(folder)
    if not in_dir.exists() or not in_dir.is_dir():
        print("路径不存在或不是文件夹。")
        return

    xlsx_files = sorted(in_dir.glob("*.xlsx"))
    xlsx_files = [p for p in xlsx_files if not p.name.startswith("~$")]
    if not xlsx_files:
        print("该文件夹下没有找到 .xlsx 文件。")
        return

    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        for p in xlsx_files:
            try:
                split_one_file(excel, p, in_dir)
                print(f"已拆分：{p.name}")
            except Exception as e:
                print(f"拆分失败：{p.name} -> {e}")
    finally:
        excel.Quit()


if __name__ == "__main__":
    main()
