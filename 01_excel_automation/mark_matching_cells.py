import os
import sys

try:
    import win32com.client as win32

    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False
    print("警告: 未安装 pywin32 (pip install pywin32)，将使用 openpyxl 备用方案")

try:
    from openpyxl import load_workbook
except ImportError:
    print("错误: 未安装 openpyxl (pip install openpyxl)")
    sys.exit(1)

# 获取用户输入的文件夹路径
folder_path = input("请输入文件夹路径: ").strip()
if not os.path.exists(folder_path):
    print("错误: 文件夹路径不存在!")
    exit()

print("开始处理文件夹中的所有 .xlsx 文件（新逻辑: D优先 > C备用 + 同名日志）...")

processed_count = 0
skipped_count = 0

for filename in os.listdir(folder_path):
    if filename.lower().endswith('.xlsx'):
        filepath = os.path.join(folder_path, filename)

        # 生成新文件名
        name_without_ext = filename.rsplit('.', 1)[0]
        new_filename = f"{name_without_ext}_fixed.xlsx"
        new_filepath = os.path.join(folder_path, new_filename)
        log_filename = f"{name_without_ext}_fixed.log"
        log_filepath = os.path.join(folder_path, log_filename)

        # 检查是否已存在_fixed文件
        if os.path.exists(new_filepath):
            print(f"跳过 {filename}: {new_filename} 已存在")
            continue

        details = [f"处理文件: {filename} (第一个 Sheet)"]
        details.append("=" * 70)
        details.append("逻辑: D列有内容时 → 只比F==D (忽略C) | D列为空时 → 比F==C")
        details.append("=" * 70)
        modified_rows = 0
        success = False

        if HAS_WIN32:
            try:
                # Excel COM 自动化（新逻辑）
                xl = win32.Dispatch("Excel.Application")
                xl.Visible = False
                xl.DisplayAlerts = False

                wb = xl.Workbooks.Open(os.path.abspath(filepath))
                ws = wb.ActiveSheet
                max_row = ws.UsedRange.Rows.Count

                for row_num in range(1, max_row + 1):
                    f_cell = ws.Cells(row_num, 6)
                    f_val = str(f_cell.Value).strip() if f_cell.Value is not None else ''
                    if not f_val:
                        continue

                    d_cell = ws.Cells(row_num, 4)
                    d_val = str(d_cell.Value).strip() if d_cell.Value is not None else ''

                    if d_val:  # D 有内容 → 只比 D（以D为准，忽略C）
                        if f_val == d_val:
                            details.append(f"第{row_num}行 (D优先匹配): F='{f_val}' == D='{d_val}' → 清空F, E=Yes")
                            f_cell.Value = None
                            ws.Cells(row_num, 5).Value = 'Yes'
                            modified_rows += 1
                        # 无 else：D非空但不匹配 → 跳过，不查C
                    else:  # D 为空 → 才比 C
                        c_cell = ws.Cells(row_num, 3)
                        c_val = str(c_cell.Value).strip() if c_cell.Value is not None else ''
                        if f_val == c_val:
                            details.append(
                                f"第{row_num}行 (C备用匹配): F='{f_val}' == C='{c_val}' (D空) → 清空F, E=Yes")
                            f_cell.Value = None
                            ws.Cells(row_num, 5).Value = 'Yes'
                            modified_rows += 1

                wb.SaveAs(os.path.abspath(new_filepath))
                wb.Close(SaveChanges=False)
                xl.Quit()
                success = True

            except Exception as e:
                details.append(f"Excel COM 错误: {str(e)}")
                print(f"✗ Excel COM 处理 {filename} 出错: {str(e)}，尝试备用")

        if not success:
            try:
                # openpyxl 备用（新逻辑）
                wb = load_workbook(filepath, data_only=False, keep_vba=False)
                ws = wb.active

                if ws.max_column < 6:
                    details.append("警告: 列数不足6列 (无F列)，跳过修改")
                else:
                    for row_num in range(1, ws.max_row + 1):
                        f_cell = ws.cell(row=row_num, column=6)
                        f_val = str(f_cell.value).strip() if f_cell.value is not None else ''
                        if not f_val:
                            continue

                        d_cell = ws.cell(row=row_num, column=4)
                        d_val = str(d_cell.value).strip() if d_cell.value is not None else ''

                        if d_val:  # D 有内容 → 只比 D（忽略C）
                            if f_val == d_val:
                                details.append(f"第{row_num}行 (D优先匹配): F='{f_val}' == D='{d_val}' → 清空F, E=Yes")
                                f_cell.value = None
                                ws.cell(row=row_num, column=5).value = 'Yes'
                                modified_rows += 1
                            # 无 else：不查C
                        else:  # D 为空 → 比 C
                            c_cell = ws.cell(row=row_num, column=3)
                            c_val = str(c_cell.value).strip() if c_cell.value is not None else ''
                            if f_val == c_val:
                                details.append(
                                    f"第{row_num}行 (C备用匹配): F='{f_val}' == C='{c_val}' (D空) → 清空F, E=Yes")
                                f_cell.value = None
                                ws.cell(row=row_num, column=5).value = 'Yes'
                                modified_rows += 1

                    wb.save(new_filepath)
                    wb.close()
                    success = True

            except Exception as e:
                details.append(f"openpyxl 错误: {str(e)}")

        # 写入日志
        details.insert(1, f"总修改行数: {modified_rows}")
        if modified_rows == 0:
            details.append("无匹配行，无修改")
        details.append("=" * 70)
        details.append(
            f"生成时间: {os.path.getctime(new_filepath) if success and os.path.exists(new_filepath) else '失败'}")

        with open(log_filepath, 'w', encoding='utf-8') as f:
            f.write('\n'.join(details))

        if success:
            print(f"✓ {filename} -> {new_filename} + {log_filename} (修改 {modified_rows} 行)")
            processed_count += 1
        else:
            print(f"✗ {filename} 处理失败，查看 {log_filename}")
            skipped_count += 1

print(f"\n完成! 处理 {processed_count} 个，失败/跳过 {skipped_count} 个。日志详尽记录每行逻辑!")
