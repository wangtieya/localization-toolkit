import os
import pandas as pd
import numpy as np

def process_excel_files():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip()
    # 去除路径两端可能存在的引号（防止拖拽文件夹带来的引号）
    folder_path = folder_path.strip('"').strip("'")

    if not os.path.isdir(folder_path):
        print("❌ 输入的路径不存在或不是一个有效的文件夹！")
        return

    # 2. 创建输出文件夹，避免覆盖原文件
    output_folder = os.path.join(folder_path, "处理后的结果")
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    # 3. 查找所有 Excel 文件 (排除临时文件 ~$)
    files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls')) and not f.startswith('~')]

    if not files:
        print("⚠️ 该文件夹下没有找到 Excel 文件！")
        return

    print(f"🔍 共找到 {len(files)} 个 Excel 文件，开始处理...\n")

    # 4. 遍历处理每个文件
    for file in files:
        file_path = os.path.join(folder_path, file)
        print(f"⏳ 正在处理: {file} ...")

        try:
            # 读取 Excel 文件
            df = pd.read_excel(file_path)

            # 确保数据至少有14列 (G列索引为6，N列索引为13)
            while len(df.columns) < 14:
                df[f'Unnamed_{len(df.columns)}'] = np.nan

            new_rows = []

            # 遍历每一行数据
            for index, row in df.iterrows():
                # 获取 G列(索引6) 和 N列(索引13) 的值，处理空值
                val_g = str(row.iloc[6]) if pd.notna(row.iloc[6]) else ""
                val_n = str(row.iloc[13]) if pd.notna(row.iloc[13]) else ""

                # 按照换行符拆分（兼容 Windows \r\n 和 Mac/Linux \n）
                lines_g = val_g.replace('\r\n', '\n').split('\n') if val_g else []
                lines_n = val_n.replace('\r\n', '\n').split('\n') if val_n else []

                # 计算拆分后需要的最大行数
                max_lines = max(len(lines_g), len(lines_n), 1)

                # 生成新的行
                for i in range(max_lines):
                    if i == 0:
                        # 第 1 行：复制原行的所有数据
                        new_row = row.copy()
                    else:
                        # 第 2 行及以后：创建一个全为空值(NaN)的新行
                        new_row = pd.Series(index=df.columns, dtype=object)

                    # 将拆分后的内容填入对应的 G列 和 N列
                    # 如果某列内容已经分完，则填入空值(NaN)
                    new_row.iloc[6] = lines_g[i] if i < len(lines_g) else np.nan
                    new_row.iloc[13] = lines_n[i] if i < len(lines_n) else np.nan

                    new_rows.append(new_row)

            # 将处理后的数据转换为新的 DataFrame
            result_df = pd.DataFrame(new_rows)

            # 保存到输出文件夹
            output_path = os.path.join(output_folder, file)
            result_df.to_excel(output_path, index=False)
            print(f"✅ 处理完成 -> {output_path}")

        except Exception as e:
            print(f"❌ 处理文件 {file} 时出错: {e}")

    print("\n🎉 所有文件处理完毕！")

if __name__ == "__main__":
    process_excel_files()
