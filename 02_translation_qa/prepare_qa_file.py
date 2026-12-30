import os
import pandas as pd
from pathlib import Path


def process_excel_pairs():
    # 1. 获取用户输入的文件夹路径
    base_path = input("请输入主文件夹路径: ").strip()

    # 去除路径两端可能存在的引号（防止直接拖拽文件夹到终端带来的引号）
    if base_path.startswith(('"', "'")) and base_path.endswith(('"', "'")):
        base_path = base_path[1:-1]

    base_dir = Path(base_path)

    # 2. 检查路径及子文件夹是否存在
    if not base_dir.exists():
        print(f"❌ 错误: 找不到主文件夹路径 '{base_path}'")
        return

    dir_ai = base_dir / "From AI"
    dir_original = base_dir / "Original"

    if not dir_ai.exists() or not dir_original.exists():
        print("❌ 错误: 主文件夹下必须同时包含 'From AI' 和 'Original' 两个子文件夹！")
        return

    print("✅ 成功找到 'From AI' 和 'Original' 子文件夹，开始处理数据...\n")

    # 3. 获取两个文件夹下的所有 Excel 文件，并提取前缀数字作为匹配键
    def get_files_dict(directory):
        files_dict = {}
        # 支持 .xlsx 和 .xls
        for file_path in directory.glob("*.xls*"):
            # 忽略临时隐藏文件 (如 ~$xxx.xlsx)
            if file_path.name.startswith("~$"):
                continue
            # 提取第一个 '_' 之前的字符串
            prefix = file_path.name.split('_')[0]
            if prefix.isdigit():  # 确保前缀是数字
                files_dict[prefix] = file_path
        return files_dict

    ai_files = get_files_dict(dir_ai)
    original_files = get_files_dict(dir_original)

    # 4. 遍历匹配的文件对
    processed_count = 0
    for prefix, ai_file in ai_files.items():
        if prefix in original_files:
            original_file = original_files[prefix]
            print(f"🔄 正在处理配对: [{prefix}]")
            print(f"   - AI文件: {ai_file.name}")
            print(f"   - 原文件: {original_file.name}")

            try:
                # --- 处理 From AI 文件 ---
                # 读取 AI 文件
                df_ai = pd.read_excel(ai_file)

                # 确保文件至少有5列 (A到E列)
                if len(df_ai.columns) < 5:
                    print(f"   ⚠️ 警告: {ai_file.name} 列数不足5列，跳过。")
                    continue

                # 获取 A列(索引0) 和 E列(索引4) 的列名
                col_a_name = df_ai.columns[0]
                col_e_name = df_ai.columns[4]

                # 过滤 E 列为 'Yes' 的行 (忽略大小写和前后空格，提高鲁棒性)
                # 提取对应的 A 列 (ID)
                mask = df_ai[col_e_name].astype(str).str.strip().str.lower() == 'yes'
                target_ids = df_ai.loc[mask, col_a_name].dropna().tolist()

                # 将 ID 统一转换为字符串格式，防止数字和文本格式不匹配导致漏标
                target_ids = [str(int(i)) if isinstance(i, float) and i.is_integer() else str(i).strip() for i in
                              target_ids]

                if not target_ids:
                    print("   ℹ️ AI文件中没有找到 E 列为 'Yes' 的数据，跳过更新。")
                    continue

                # --- 处理 Original 文件 ---
                df_orig = pd.read_excel(original_file)

                # 检查是否存在 'ID' 列
                if 'ID' not in df_orig.columns:
                    print(f"   ⚠️ 警告: {original_file.name} 中找不到名为 'ID' 的列，跳过。")
                    continue

                # 如果不存在 'To QA' 列，则创建它
                if 'To QA' not in df_orig.columns:
                    df_orig['To QA'] = None

                # 将 Original 中的 ID 也转换为字符串格式进行安全匹配
                orig_ids_str = df_orig['ID'].apply(
                    lambda x: str(int(x)) if isinstance(x, float) and x.is_integer() else str(x).strip())

                # 找到匹配的行，并在 'To QA' 列标上 'Yes'
                match_mask = orig_ids_str.isin(target_ids)
                matched_count = match_mask.sum()

                if matched_count > 0:
                    df_orig.loc[match_mask, 'To QA'] = 'Yes'
                    # 保存回 Original 文件夹
                    df_orig.to_excel(original_file, index=False)
                    print(f"   ✅ 成功更新 {matched_count} 条记录到 {original_file.name}")
                else:
                    print("   ℹ️ 在 Original 文件中未找到匹配的 ID。")

                processed_count += 1
                print("-" * 40)

            except Exception as e:
                print(f"   ❌ 处理文件对 [{prefix}] 时发生错误: {e}")

    print(f"\n🎉 处理完成！共成功处理 {processed_count} 对 Excel 文件。")


if __name__ == "__main__":
    process_excel_pairs()