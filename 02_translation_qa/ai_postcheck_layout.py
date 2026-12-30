import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


def process_excels():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip()

    # 检查路径是否存在
    if not os.path.exists(folder_path):
        print("错误：找不到该文件夹，请检查路径是否正确。")
        return

    # 创建输出文件夹
    output_folder = os.path.join(folder_path, "Processed_Files")
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    # 定义需要标黄的新列名称
    new_columns = [
        'AI tag post check(Source)',
        'AI translation post check',
        'AI tag post check(Translation)'
    ]

    # 2. 定义列的提取和插入顺序
    # Excel列对应的索引: A=0, B=1, C=2, D=3, E=4, G=6, H=7, L=11, M=12, R=17
    sequence = [
        ('ORIGINAL', 0),  # A
        ('ORIGINAL', 1),  # B
        ('ORIGINAL', 2),  # C
        ('ORIGINAL', 3),  # D
        ('ORIGINAL', 4),  # E
        ('ORIGINAL', 11),  # L
        ('NEW', new_columns[0]),  # L后面插入
        ('ORIGINAL', 6),  # G
        ('ORIGINAL', 17),  # R
        ('ORIGINAL', 7),  # H
        ('NEW', new_columns[1]),  # H后面插入
        ('ORIGINAL', 12),  # M
        ('NEW', new_columns[2])  # M后面插入
    ]

    # 定义黄色填充样式 (纯黄色)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 3. 遍历文件夹下的所有 Excel 文件
    processed_count = 0
    for filename in os.listdir(folder_path):
        # 过滤出 excel 文件，并排除临时文件（~$开头的）
        if filename.endswith(('.xlsx', '.xls')) and not filename.startswith('~$'):
            file_path = os.path.join(folder_path, filename)
            print(f"正在处理: {filename} ...")

            try:
                # --- 第一步：使用 pandas 处理数据 ---
                df = pd.read_excel(file_path)
                cols_to_concat = []

                for item_type, val in sequence:
                    if item_type == 'NEW':
                        empty_col = pd.Series(name=val, dtype='object')
                        cols_to_concat.append(empty_col)
                    else:
                        col_idx = val
                        if col_idx < len(df.columns):
                            cols_to_concat.append(df.iloc[:, col_idx])
                        else:
                            print(f"  -> 警告: {filename} 中不存在索引为 {col_idx} 的列，已用空列代替。")
                            missing_col = pd.Series(name=f"Missing_Col_{col_idx}", dtype='object')
                            cols_to_concat.append(missing_col)

                new_df = pd.concat(cols_to_concat, axis=1)
                output_path = os.path.join(output_folder, f"Processed_{filename}")

                # 保存为新的 Excel 文件
                new_df.to_excel(output_path, index=False)

                # --- 第二步：使用 openpyxl 修改表头颜色 ---
                # 加载刚刚保存的 Excel 文件
                wb = load_workbook(output_path)
                ws = wb.active

                # 遍历第一行（表头），如果列名在我们的新列名单中，则标黄
                for cell in ws[1]:
                    if cell.value in new_columns:
                        cell.fill = yellow_fill

                # 保存样式修改
                wb.save(output_path)

                processed_count += 1

            except Exception as e:
                print(f"处理 {filename} 时发生错误: {e}")

    print("-" * 30)
    print(f"处理完成！共成功处理 {processed_count} 个文件。")
    print(f"新文件已保存在: {output_folder}")


if __name__ == "__main__":
    process_excels()

