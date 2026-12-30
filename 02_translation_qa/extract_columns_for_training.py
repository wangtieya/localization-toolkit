import pandas as pd
from pathlib import Path


def process_excel_files(folder_path):
    # 1. 定义目标列的顺序 (Excel字母对应的数字索引，A=0, B=1...)
    # 目标顺序: A, B, C, D, E, G, R, H, J, K, L, M
    target_indices = [0, 1, 2, 3, 4, 6, 17, 7, 9, 10, 11, 12]

    directory = Path(folder_path)

    # 2. 遍历目录下所有的 Excel 文件 (.xlsx 和 .xls)
    # 使用列表推导式同时匹配 .xlsx 和 .xls
    excel_files = [f for f in directory.iterdir() if f.is_file() and f.suffix in ['.xlsx', '.xls']]

    if not excel_files:
        print(f"\n[提示] 在路径 '{folder_path}' 下没有找到 Excel 文件。")
        return

    print(f"\n开始扫描，共找到 {len(excel_files)} 个 Excel 文件 (包含可能需要跳过的文件)...")
    processed_count = 0

    for file_path in excel_files:
        filename = file_path.name

        # 3. 过滤掉临时文件(~$开头)和已经处理过的文件(_For AI learning)
        if filename.startswith('~$') or '_For AI learning' in filename:
            continue

        print(f"正在处理: {filename} ...")

        try:
            # 读取原始 Excel 文件
            df = pd.read_excel(file_path)

            # 获取当前 Excel 的总列数
            total_columns = len(df.columns)

            # 检查是否所有需要的列都存在 (最大索引是 17，即 R 列)
            valid_indices = []
            for idx in target_indices:
                if idx < total_columns:
                    valid_indices.append(idx)
                else:
                    print(f"  -> [警告] {filename} 列数不足，缺少索引为 {idx} 的列，已自动跳过。")

            # 4. 按照指定的索引和顺序提取数据
            new_df = df.iloc[:, valid_indices]

            # 5. 生成新的文件名和保存路径
            new_filename = f"{file_path.stem}_For AI learning{file_path.suffix}"
            new_file_path = directory / new_filename

            # 将提取后的数据保存为新的 Excel 文件
            new_df.to_excel(new_file_path, index=False)
            print(f"  -> [成功] 生成: {new_filename}")
            processed_count += 1

        except Exception as e:
            print(f"  -> [错误] 处理 {filename} 时发生异常: {e}")

    print(f"\n========================================")
    print(f"处理完成！共成功生成 {processed_count} 个新文件。")
    print(f"========================================\n")


if __name__ == "__main__":
    print("欢迎使用 Excel 指定列提取工具 (AI 训练数据准备)")
    print("-" * 50)

    while True:
        # 提示用户输入路径
        user_input = input("请输入包含 Excel 文件的文件夹路径 (或输入 'q' 退出): ")

        # 检查是否退出
        if user_input.strip().lower() == 'q':
            print("已退出程序。")
            break

        # 清洗输入的路径：去除首尾的空格以及可能存在的单双引号 (方便用户直接拖拽文件夹到终端)
        folder_path = user_input.strip().strip('\'"')

        # 检查路径是否存在且为文件夹
        if Path(folder_path).is_dir():
            process_excel_files(folder_path)
            # 处理完成后，可以选择继续输入新路径，或者退出
            # 如果你想处理完一个文件夹就自动退出，可以把下面的 pass 换成 break
            pass
        else:
            print(f"\n[错误] 输入的路径无效或不是一个文件夹，请检查后重新输入！\n")
