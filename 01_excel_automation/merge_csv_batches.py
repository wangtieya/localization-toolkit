from pathlib import Path
import pandas as pd


def get_root_directory():
    """获取并校验输入的总文件夹路径"""
    while True:
        raw_input = input("请输入总文件夹的完整路径（可直接拖拽文件夹到终端窗口）: ").strip()
        # 去除拖拽文件可能产生的首尾引号
        cleaned_path = raw_input.strip('"').strip("'")

        if not cleaned_path:
            print("输入为空，请重新输入。\n")
            continue

        path_obj = Path(cleaned_path)
        if path_obj.exists() and path_obj.is_dir():
            return path_obj
        else:
            print(f"路径无效或不存在: '{cleaned_path}'，请重新输入。\n")


def read_csv_safe(file_path):
    """自动尝试常见编码格式读取 CSV，防止报错"""
    encodings = ["utf-8-sig", "utf-8", "gbk", "gb18030", "latin1"]
    for enc in encodings:
        try:
            return pd.read_csv(file_path, encoding=enc)
        except Exception:
            continue
    raise ValueError(f"无法正确读取文件编码: {file_path}")


def merge_and_deduplicate(root_dir, time_subdirs, category_name):
    print(f"\n{'=' * 25} 正在处理: {category_name} {'=' * 25}")

    # 建立保存输出目录：Merged_QA_result 或 Merged_Pro_result
    safe_folder_name = category_name.replace(" ", "_")
    output_dir = root_dir / f"Merged_{safe_folder_name}"
    output_dir.mkdir(exist_ok=True)

    # 按同名收集 CSV 文件路径: { "demo.csv": [path_t1, path_t2, ...], ... }
    file_map = {}
    for d in time_subdirs:
        cat_dir = d / category_name
        if not cat_dir.is_dir():
            continue

        for csv_file in cat_dir.glob("*.csv"):
            file_map.setdefault(csv_file.name, []).append(csv_file)

    if not file_map:
        print(f"未找到任何 {category_name} 分类下的 CSV 文件。")
        return

    # 针对每一个同名 CSV 文件进行累加并去重
    for csv_name, file_paths in file_map.items():
        dfs = []
        total_raw_rows = 0

        for p in file_paths:
            try:
                df = read_csv_safe(p)
                dfs.append(df)
                total_raw_rows += len(df)
            except Exception as e:
                print(f"  [读取跳过] {p}: {e}")

        if dfs:
            # 1. 累加垂直堆叠
            combined_df = pd.concat(dfs, ignore_index=True)

            # 2. 核心去重：整行完全相同则去重
            final_df = combined_df.drop_duplicates().reset_index(drop=True)

            # 3. 输出保存
            output_file = output_dir / csv_name
            final_df.to_csv(output_file, index=False, encoding="utf-8-sig")

            print(f"  [已完成] {csv_name}")
            print(
                f"          累计整合: {len(file_paths)} 个文件 | 原始累加行数: {total_raw_rows} -> 去重后保留: {len(final_df)} 行")

    print(f"--> {category_name} 所有同名 CSV 已处理完毕，保存在: {output_dir}")


def main():
    root_dir = get_root_directory()

    # 扫描所有子文件夹，自动跳过以前生成的 Merged_* 目录
    time_subdirs = sorted([
        d for d in root_dir.iterdir()
        if d.is_dir() and not d.name.startswith("Merged_")
    ])

    if not time_subdirs:
        print("未在目标路径下找到任何时间子文件夹。")
        return

    print(f"\n成功扫描到 {len(time_subdirs)} 个时间批次文件夹，开始去重累加...")

    # QA result 与 Pro result 严格隔离
    merge_and_deduplicate(root_dir, time_subdirs, "QA result")
    merge_and_deduplicate(root_dir, time_subdirs, "Pro result")

    print("\n" + "=" * 60)
    print("全部合并及去重处理已顺利完成！")
    print("=" * 60)


if __name__ == "__main__":
    main()