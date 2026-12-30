import os
import re
import traceback
import win32com.client


TEMPLATE_NAME = "Summary & Analysis template.xlsx"
TABS_TO_COPY = ["Summary", "Analysis"]


def clean_external_links(target_wb, template_path, template_name, tabs_to_copy):
    """清除并重定向指向模板文件的外部链接（覆盖单元格公式与图表数据源）"""
    # 1. 优先用 Excel 原生 ChangeLink 将外部链接重定向到目标工作簿自身
    try:
        links = target_wb.LinkSources(1)  # 1 = xlExcelLinks
        if links:
            if isinstance(links, str):
                links = (links,)
            for link in links:
                if os.path.basename(link).lower() == template_name.lower():
                    try:
                        target_wb.ChangeLink(
                            Name=link,
                            NewName=target_wb.FullName,
                            Type=1,
                        )
                    except Exception:
                        pass
    except Exception:
        pass

    # 2. 清理单元格公式与图表数据源中残留的 [模板文件名]（含路径前缀或 OneDrive URL 前缀）
    folder_dir = os.path.dirname(template_path)
    patterns_to_remove = [
        f"{folder_dir}\\[{template_name}]",
        f"[{template_name}]",
    ]

    quoted_pattern = re.compile(
        r"'[^']*\[" + re.escape(template_name) + r"\]([^']+)'!",
        re.IGNORECASE,
    )
    unquoted_pattern = re.compile(
        r"\[" + re.escape(template_name) + r"\]",
        re.IGNORECASE,
    )

    for tab in tabs_to_copy:
        ws = target_wb.Sheets(tab)

        # 快速批量替换（Excel 原生 Replace）
        for pat in patterns_to_remove:
            try:
                ws.Cells.Replace(
                    What=pat,
                    Replacement="",
                    LookAt=2,       # xlPart
                    SearchOrder=1,  # xlByRows
                    MatchCase=False,
                )
            except Exception:
                pass

        # 兜底扫描：防止存在 OneDrive URL 或路径大小写差异导致 Replace 未命中的公式
        try:
            formula_cells = ws.UsedRange.SpecialCells(-4123)  # -4123 = xlCellTypeFormulas
            for cell in formula_cells:
                try:
                    f = cell.Formula2
                    use_f2 = True
                except Exception:
                    f = cell.Formula
                    use_f2 = False

                if isinstance(f, str) and template_name.lower() in f.lower():
                    new_f = quoted_pattern.sub(r"'\1'!", f)
                    new_f = unquoted_pattern.sub("", new_f)
                    if new_f != f:
                        if use_f2:
                            cell.Formula2 = new_f
                        else:
                            cell.Formula = new_f
        except Exception:
            pass

        # 清理图表数据源中的外部链接前缀
        try:
            for chart_obj in ws.ChartObjects():
                for series in chart_obj.Chart.SeriesCollection():
                    formula_str = series.Formula
                    if isinstance(formula_str, str) and template_name.lower() in formula_str.lower():
                        updated = quoted_pattern.sub(r"'\1'!", formula_str)
                        updated = unquoted_pattern.sub("", updated)
                        if updated != formula_str:
                            series.Formula = updated
        except Exception:
            pass


def copy_tabs_to_all_excels():
    folder_input = input("请输入文件夹路径: ").strip().strip('"').strip("'")
    folder_path = os.path.abspath(folder_input)

    if not os.path.isdir(folder_path):
        print(f"❌ 找不到文件夹：{folder_path}")
        return

    template_path = os.path.join(folder_path, TEMPLATE_NAME)
    if not os.path.isfile(template_path):
        print(f"❌ 该路径下未找到模板文件：{TEMPLATE_NAME}")
        return

    target_files = [
        f
        for f in os.listdir(folder_path)
        if f.lower().endswith(".xlsx")
        and f.lower() != TEMPLATE_NAME.lower()
        and not f.startswith("~$")
    ]

    if not target_files:
        print("⚠️ 该路径下没有找到其他需要处理的 .xlsx 文件。")
        return

    print(f"\n📂 找到模板文件：{TEMPLATE_NAME}")
    print(f"📄 找到 {len(target_files)} 个目标 Excel 文件，开始批量处理...\n")

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    excel.ScreenUpdating = False

    template_wb = None
    success_count = 0

    try:
        template_wb = excel.Workbooks.Open(template_path, UpdateLinks=0, ReadOnly=True)

        template_sheet_names = [s.Name for s in template_wb.Sheets]
        missing_tabs = [t for t in TABS_TO_COPY if t not in template_sheet_names]
        if missing_tabs:
            print(f"❌ 模板文件中缺少以下工作表：{missing_tabs}（现有工作表：{template_sheet_names}）")
            return

        for idx, filename in enumerate(target_files, start=1):
            target_path = os.path.join(folder_path, filename)
            print(f"[{idx}/{len(target_files)}] 正在处理: {filename} ...")

            target_wb = None
            try:
                target_wb = excel.Workbooks.Open(target_path, UpdateLinks=0)

                # 若目标文件已存在同名 Tab，先删除旧的（避免出现 Summary (2)）
                existing_names = [s.Name for s in target_wb.Sheets]
                for tab in TABS_TO_COPY:
                    if tab in existing_names and target_wb.Sheets.Count > 1:
                        target_wb.Sheets(tab).Delete()

                # 逐个复制工作表到目标文件末尾：Copy(None, last_sheet) 确保传给 After 参数
                for tab in TABS_TO_COPY:
                    last_sheet = target_wb.Sheets(target_wb.Sheets.Count)
                    template_wb.Sheets(tab).Copy(None, last_sheet)

                # 校验是否已成功复制到目标工作簿
                new_names = [s.Name for s in target_wb.Sheets]
                not_copied = [t for t in TABS_TO_COPY if t not in new_names]
                if not_copied:
                    raise RuntimeError(f"工作表未成功复制到目标文件，当前工作表列表: {new_names}")

                # 清除公式与图表中的模板外部链接前缀
                clean_external_links(target_wb, template_path, TEMPLATE_NAME, TABS_TO_COPY)

                # 重新计算并保存
                try:
                    excel.Calculate()
                except Exception:
                    pass
                target_wb.Save()
                print(f"   ✅ 完成：{filename}")
                success_count += 1

            except Exception as e:
                print(f"   ❌ 处理失败 ({filename}): {e}")
                print(traceback.format_exc())
            finally:
                if target_wb is not None:
                    target_wb.Close(SaveChanges=False)

    finally:
        if template_wb is not None:
            template_wb.Close(SaveChanges=False)
        excel.ScreenUpdating = True
        excel.DisplayAlerts = True
        excel.Quit()

    print(f"\n🎉 处理完成：成功 {success_count}/{len(target_files)} 个文件。")


if __name__ == "__main__":
    copy_tabs_to_all_excels()