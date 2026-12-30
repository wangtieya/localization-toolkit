import os
import openpyxl


def main():
    folder_path = input("请输入包含这两个 Excel 文件的文件夹路径: ").strip().strip('"').strip("'")

    if not os.path.exists(folder_path):
        print(f"❌ 错误：找不到路径 {folder_path}")
        return

    target_filename = "Resources_QA.xlsx"
    target_path = os.path.join(folder_path, target_filename)

    if not os.path.exists(target_path):
        print(f"❌ 错误：在文件夹中未找到目标文件 '{target_filename}'！")
        return

    # 查找另一个 Excel 文件
    excel_files = [
        f for f in os.listdir(folder_path)
        if f.endswith(('.xlsx', '.xlsm'))
           and not f.startswith('~$')
           and f != target_filename
           and f != "new_entries.xlsx"
    ]

    if not excel_files:
        print("❌ 错误：未找到另一个用于对比的 Excel 文件！")
        return
    elif len(excel_files) > 1:
        print(f"⚠️ 发现多个其他 Excel 文件：{excel_files}")
        source_filename = input("请指定要对比的文件名: ").strip().strip('"').strip("'")
        source_path = os.path.join(folder_path, source_filename)
    else:
        source_filename = excel_files[0]
        source_path = os.path.join(folder_path, source_filename)
        print(f"📁 自动找到源数据文件: {source_filename}")

    target_sheet_name = "QA List"

    # 1. 以只读流式模式快速获取 Resources_QA.xlsx 的 A 列已有数据
    print(f"\n[1/3] 正在读取 {target_filename} 中的 '{target_sheet_name}' A 列...")
    wb_read = openpyxl.load_workbook(target_path, read_only=True, data_only=True)

    if target_sheet_name not in wb_read.sheetnames:
        print(f"❌ 错误：在 {target_filename} 中未找到名为 '{target_sheet_name}' 的工作表！")
        wb_read.close()
        return

    ws_read = wb_read[target_sheet_name]
    existing_values_set = set()

    for row in ws_read.iter_rows(min_col=1, max_col=1, values_only=True):
        cell_val = row[0]
        if cell_val is not None and str(cell_val).strip() != "":
            existing_values_set.add(str(cell_val).strip())

    wb_read.close()
    print(f"ℹ️  '{target_sheet_name}' A 列已有 {len(existing_values_set)} 条数据。")

    # 2. 读取源文件数据并筛选出缺失值
    print(f"\n[2/3] 正在对比源文件 {source_filename} ...")
    wb_source = openpyxl.load_workbook(source_path, read_only=True, data_only=True)

    new_values = []
    seen_in_source = set()

    for sheet in wb_source.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for cell_val in row:
                if cell_val is not None:
                    val_str = str(cell_val).strip()
                    if val_str and (val_str not in existing_values_set) and (val_str not in seen_in_source):
                        new_values.append(val_str)
                        seen_in_source.add(val_str)
    wb_source.close()

    if not new_values:
        print("✅ 对比完成：没有发现新数据，无需生成文件。")
        return

    print(f"ℹ️  共筛选出 {len(new_values)} 条新数据。")

    # 3. 新建独立文件 new_entries.xlsx 并写入
    print(f"\n[3/3] 正在导出到新文件...")
    wb_new = openpyxl.Workbook()
    ws_new = wb_new.active
    ws_new.title = "New_QAer"

    # 从 A1 往下顺序写入
    for row_idx, val in enumerate(new_values, start=1):
        ws_new.cell(row=row_idx, column=1, value=val)

    output_path = os.path.join(folder_path, "new_entries.xlsx")
    wb_new.save(output_path)
    wb_new.close()

    print(f"\n🎉 成功！已将 {len(new_values)} 条新数据保存至：")
    print(f"📄 {output_path}")


if __name__ == "__main__":
    main()