import os
import shutil
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def replicate_columns(folder_path):
    # 1. 找到第一个 zh-CN 开头的 xlsx 文件作为源
    source_file = None
    for fn in os.listdir(folder_path):
        if fn.startswith("zh-CN") and fn.endswith(".xlsx"):
            source_file = fn
            break
    if not source_file:
        print("错误：未找到以 zh-CN 开头的 Excel 文件！")
        return

    source_path = os.path.join(folder_path, source_file)
    print(f"源文件: {source_file}")

    # 2. 读取源文件的 C, F, G, H 列数据（从第2行开始，跳过标题）
    wb_src = load_workbook(source_path)
    ws_src = wb_src.active  # 第一个工作表
    col_data = {}
    for col_letter in ['C', 'F', 'G', 'H']:
        col_index = ord(col_letter) - ord('A') + 1
        values = []
        for row in ws_src.iter_rows(min_row=2, max_row=ws_src.max_row,
                                    min_col=col_index, max_col=col_index, values_only=True):
            values.append(row[0])
        col_data[col_letter] = values
    wb_src.close()

    # 3. 创建备份目录
    backup_dir = os.path.join(folder_path, "backup")
    os.makedirs(backup_dir, exist_ok=True)

    # 定义黄色填充样式
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 4. 处理所有其他 xlsx 文件（排除源文件及_tagged文件）
    for fn in os.listdir(folder_path):
        if fn.endswith('.xlsx') and not fn.startswith("zh-CN") and not fn.endswith('_tagged.xlsx'):
            target_path = os.path.join(folder_path, fn)
            print(f"处理目标: {fn}")

            # 备份原文件
            shutil.copy2(target_path, os.path.join(backup_dir, fn))

            # 加载目标工作簿
            wb_dst = load_workbook(target_path)
            ws_dst = wb_dst.active   # 仅处理第一个工作表

            # 新增功能：将 D, E, J, K, L, M 列的列名（第1行）背景标黄
            columns_to_highlight = [4, 5, 10, 11, 12, 13]  # D,E,J,K,L,M 的列号
            for col in columns_to_highlight:
                ws_dst.cell(row=1, column=col).fill = yellow_fill

            # 将源 C, F, G, H 列数据写入对应列（从第2行开始）
            max_len = len(col_data['C'])
            target_columns = {'C': 3, 'F': 6, 'G': 7, 'H': 8}
            for col_letter, col_index in target_columns.items():
                for i, val in enumerate(col_data[col_letter]):
                    ws_dst.cell(row=i+2, column=col_index).value = val

            # 保存并关闭
            wb_dst.save(target_path)
            wb_dst.close()
            print(f"  已完成（原文件已备份至 backup）")

    print("全部处理完成！")

if __name__ == "__main__":
    folder = input("请输入文件夹路径: ").strip()
    if os.path.isdir(folder):
        replicate_columns(folder)
    else:
        print("路径无效，请检查。")