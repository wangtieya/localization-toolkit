import os
import openpyxl
import pandas as pd


def check_empty_h_cells(folder_path, output_filename="H列空值检查结果.xlsx"):
    """
    检查指定目录下所有Excel文件中H列为空的单元格，并忽略无数据的空行。
    """
    print(f"\n========================================")
    print(f"开始扫描文件夹: {folder_path}")
    print(f"========================================\n")

    # 用于存储结果的列表
    results = []

    # 遍历文件夹下的所有文件
    for filename in os.listdir(folder_path):
        # 只处理 .xlsx 文件，且排除可能已经生成的输出文件，防止死循环
        if filename.endswith(".xlsx") and filename != output_filename:
            file_path = os.path.join(folder_path, filename)
            print(f"正在检查文件: {filename} ...")

            try:
                # data_only=True 表示读取公式计算后的值，而不是公式本身
                wb = openpyxl.load_workbook(file_path, data_only=True)

                # 遍历文件中的每一个工作表 (Sheet)
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]

                    # 遍历工作表中的每一行 (从第1行到有数据的最后一行)
                    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
                        # 1. 检查这一行是否为“完全没有数据的空行”
                        is_empty_row = True
                        for cell in row:
                            if cell.value is not None and str(cell.value).strip() != "":
                                is_empty_row = False
                                break

                        # 如果是整行无数据的空行，直接跳过，不统计H列
                        if is_empty_row:
                            continue

                        # 2. 如果该行有数据，则检查 H 列 (H列是第8列，索引为7)
                        row_idx = row[0].row
                        h_cell = ws.cell(row=row_idx, column=8)  # column=8 即 H 列

                        # 判断 H 列单元格是否为空
                        if h_cell.value is None or str(h_cell.value).strip() == "":
                            results.append({
                                "文件名": filename,
                                "工作表名": sheet_name,
                                "H列空值位置": f"H{row_idx}"
                            })

            except Exception as e:
                print(f"读取文件 {filename} 时发生错误: {e}")

    # 将结果导出为新的 Excel
    if results:
        df = pd.DataFrame(results)
        output_path = os.path.join(folder_path, output_filename)
        df.to_excel(output_path, index=False)
        print(f"\n✅ 检查完成！共发现 {len(results)} 个符合条件的空单元格。")
        print(f"📁 结果已保存至: {output_path}")
    else:
        print("\n🎉 检查完成！所有包含数据的行中，H列均没有空值，数据质量很好！")


if __name__ == "__main__":
    # 交互式提示用户输入路径
    user_input = input("请输入要检查的Excel文件夹路径 (可以直接将文件夹拖拽到此处): ").strip()

    # 清洗输入：去除拖拽文件夹时可能产生的首尾双引号或单引号
    if (user_input.startswith('"') and user_input.endswith('"')) or \
            (user_input.startswith("'") and user_input.endswith("'")):
        user_input = user_input[1:-1]

    # 验证路径是否有效
    if os.path.exists(user_input) and os.path.isdir(user_input):
        check_empty_h_cells(user_input)
    else:
        print("\n❌ 错误：您输入的路径不存在或不是一个有效的文件夹，请检查后重新运行程序！")

    # 防止程序运行完直接闪退（如果是双击运行的话）
    input("\n按回车键 (Enter) 退出程序...")
