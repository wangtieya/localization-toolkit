import os
import re
import openpyxl


def clean_excel_text_modified_only():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径 (例如 D:\\Data\\Excel): ").strip()

    # 检查路径是否存在
    if not os.path.exists(folder_path):
        print("错误：找不到该文件夹，请检查路径是否正确。")
        return

    # 2. 遍历文件夹下的所有文件
    excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx')]

    if not excel_files:
        print("该文件夹下没有找到 .xlsx 格式的Excel文件。")
        return

    print(f"共找到 {len(excel_files)} 个 Excel 文件，开始处理...\n")

    # 定义正则表达式：匹配一个或多个空格(\s+)紧跟逗号或句号([,.])
    pattern = re.compile(r'\s+([,.])')

    # 3. 逐个处理 Excel 文件
    for filename in excel_files:
        file_path = os.path.join(folder_path, filename)

        try:
            # 加载 Excel 文件
            wb = openpyxl.load_workbook(file_path)
            ws = wb.active

            # 记录当前文件修改了多少处，用于最后的数据统计
            modified_count_c = 0
            modified_count_d = 0

            # 遍历每一行 (从第1行到最后一行)
            for row in range(1, ws.max_row + 1):
                # 获取 C列(第3列) 和 D列(第4列) 的值
                cell_c_value = ws.cell(row=row, column=3).value
                cell_d_value = ws.cell(row=row, column=4).value

                # 处理 C 列 -> 结果放入 E 列 (第5列)
                if cell_c_value is not None and isinstance(cell_c_value, str):
                    # 使用 subn 返回：(替换后的字符串, 替换次数)
                    cleaned_c, count_c = pattern.subn(r'\1', cell_c_value)
                    # 只有当替换次数 > 0 时（即确实存在错误并被修改了），才写入 E 列
                    if count_c > 0:
                        ws.cell(row=row, column=5).value = cleaned_c
                        modified_count_c += 1

                # 处理 D 列 -> 结果放入 F 列 (第6列)
                if cell_d_value is not None and isinstance(cell_d_value, str):
                    cleaned_d, count_d = pattern.subn(r'\1', cell_d_value)
                    # 只有当替换次数 > 0 时，才写入 F 列
                    if count_d > 0:
                        ws.cell(row=row, column=6).value = cleaned_d
                        modified_count_d += 1

            # 保存修改后的文件
            wb.save(file_path)
            print(f"✅ 成功处理: {filename} (C列修复 {modified_count_c} 处, D列修复 {modified_count_d} 处)")

        except Exception as e:
            print(f"❌ 处理 {filename} 时发生错误: {e}")

    print("\n🎉 所有文件处理完毕！请打开Excel检查，现在 E列 和 F列 只显示被修复过的内容了。")


# 运行主程序
if __name__ == "__main__":
    clean_excel_text_modified_only()
