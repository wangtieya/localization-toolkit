import os
import openpyxl
from openpyxl.styles import PatternFill


def process_excels():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入要检查的文件夹路径: ").strip()

    # 去除路径两端可能存在的引号（Windows复制路径时常见）
    folder_path = folder_path.strip('"').strip("'")

    if not os.path.exists(folder_path):
        print("❌ 错误：找不到该文件夹，请检查路径是否正确。")
        return

    # 2. 定义标黄的填充样式 (FFFF00 是标准的纯黄色)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 3. 遍历文件夹下的所有文件
    for filename in os.listdir(folder_path):
        # 只处理 .xlsx 文件，且排除以 ~$ 开头的临时隐藏文件
        if filename.endswith(".xlsx") and not filename.startswith("~$"):
            filepath = os.path.join(folder_path, filename)
            print(f"\n正在处理文件: {filename} ...")

            try:
                # 加载工作簿
                wb = openpyxl.load_workbook(filepath)
                is_modified = False  # 标记该文件是否有被修改过

                # 遍历工作簿中的所有工作表
                for sheet in wb.worksheets:
                    # 遍历每一行 (从第1行到最后一行)
                    for row in range(1, sheet.max_row + 1):

                        # 获取 D, F, H, J 列的单元格对象 (A=1, B=2... D=4, F=6, H=8, J=10)
                        cell_d = sheet.cell(row=row, column=4)
                        cell_f = sheet.cell(row=row, column=6)
                        cell_h = sheet.cell(row=row, column=8)
                        cell_j = sheet.cell(row=row, column=10)

                        # --- 检查 F 列 和 D 列 ---
                        if cell_f.value and cell_d.value:
                            str_f = str(cell_f.value)
                            str_d = str(cell_d.value)

                            # 逻辑：F包含<NE:name> 且 F剔除<NE:name>后不包含<NE> 且 D包含<NE>
                            if "<NE:name>" in str_f and "<NE>" not in str_f.replace("<NE:name>",
                                                                                    "") and "<NE>" in str_d:
                                cell_f.fill = yellow_fill
                                is_modified = True

                        # --- 检查 J 列 和 H 列 ---
                        if cell_j.value and cell_h.value:
                            str_j = str(cell_j.value)
                            str_h = str(cell_h.value)

                            # 逻辑：J包含<NE:name> 且 J剔除<NE:name>后不包含<NE> 且 H包含<NE>
                            if "<NE:name>" in str_j and "<NE>" not in str_j.replace("<NE:name>",
                                                                                    "") and "<NE>" in str_h:
                                cell_j.fill = yellow_fill
                                is_modified = True

                # 4. 如果文件被修改过，则另存为新文件
                if is_modified:
                    new_filename = filename.replace(".xlsx", "_已标记.xlsx")
                    new_filepath = os.path.join(folder_path, new_filename)
                    wb.save(new_filepath)
                    print(f"  ✅ 发现符合条件的单元格，已高亮并保存为: {new_filename}")
                else:
                    print("  ➖ 未发现符合条件的单元格，跳过。")

            except Exception as e:
                print(f"  ❌ 处理文件 {filename} 时发生错误: {e}")

    print("\n🎉 所有文件处理完毕！")


if __name__ == "__main__":
    process_excels()