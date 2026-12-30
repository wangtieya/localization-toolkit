import os
import re
from pathlib import Path
import pandas as pd


def get_month_prefix(folder_name: str) -> str:
    """提取文件夹开头的月份名称（支持英文全称、缩写或中文月份/数字月份）"""
    # 匹配英文月份缩写或全称，如 Aug, August, Sep, September 等
    m = re.match(
        r"^(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\b",
        folder_name,
        re.IGNORECASE,
    )
    if m:
        # 统一转为标准首字母大写简写（如 Aug）或原匹配词
        return m.group(1).capitalize()

    # 兼容支持：若有类似 08月、8月、2026-08 等前缀情况
    m_num = re.match(r"^(\d{1,2}月|\d{4}[-_]\d{2})", folder_name)
    if m_num:
        return m_num.group(1)

    # 兜底：若无规则匹配，直接取文件夹名称的第一个单词
    return folder_name.split()[0]


def clean_cell_value(val):
    """清理单元格内容格式，确保去重比对准确"""
    if pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def merge_folder_excels(subfolder_path: Path, output_file: Path):
    """合并单个子文件夹下的所有 Excel 并去重"""
    # 收集该子文件夹下的所有 Excel（排除临时文件 ~$ 和已生成的汇总文件）
    excel_files = []
    for root, _, files in os.walk(subfolder_path):
        for f in files:
            if not f.startswith("~$") and f.lower().endswith((".xlsx", ".xls")):
                excel_files.append(Path(root) / f)

    if not excel_files:
        print(f"   ⚠️ 跳过：子文件夹 [{subfolder_path.name}] 下未找到任何 Excel 文件。")
        return

    print(f"\n📂 正在处理文件夹: {subfolder_path.name}")
    print(f"   共找到 {len(excel_files)} 个 Excel 文件，开始读取并合并...")

    all_dfs = []
    for f in excel_files:
        try:
            # 统一按 object（文本）读取，防止同一列不同文件被识别成不同数据类型导致合并混乱
            df = pd.read_excel(f, dtype=object)
            df = df.dropna(how="all")  # 剔除全空行
            if not df.empty:
                all_dfs.append(df)
        except Exception as e:
            print(f"   ❌ 读取文件失败跳过 [{f.name}]: {e}")

    if not all_dfs:
        print(f"   ⚠️ 子文件夹 [{subfolder_path.name}] 内无有效数据行。")
        return

    # 1. 垂直堆叠合并所有数据
    combined_df = pd.concat(all_dfs, ignore_index=True)
    raw_row_count = len(combined_df)

    # 2. 规范化处理去重（避免因为首尾空格、1 与 1.0 的解析差异导致去重失败）
    temp_df = combined_df.copy()
    for col in temp_df.columns:
        temp_df[col] = temp_df[col].apply(clean_cell_value)

    # 找到不重复的行索引（drop_duplicates 保留首次出现的行）
    dedup_indices = temp_df.drop_duplicates().index
    final_df = combined_df.loc[dedup_indices]

    # 3. 输出并保存
    final_df.to_excel(output_file, index=False)

    print(f"   ✅ 合并完成！")
    print(f"      - 原始合并总行数: {raw_row_count}")
    print(f"      - 去重后并集行数: {len(final_df)} (剔除重复行: {raw_row_count - len(final_df)})")
    print(f"      - 保存至: {output_file.name}")


def main():
    print("=" * 65)
    print("   月份子文件夹 Excel 并集合并与去重工具")
    print("=" * 65)

    folder_input = input("👉 请输入总文件夹路径: ").strip().strip('"').strip("'")
    base_folder = Path(folder_input)

    if not base_folder.is_dir():
        print(f"❌ 错误：文件夹路径不存在: {folder_input}")
        return

    # 获取输入路径下的所有第一层子文件夹
    subfolders = [p for p in base_folder.iterdir() if p.is_dir()]

    if not subfolders:
        print(f"❌ 未在 [{base_folder.name}] 下检测到任何子文件夹！")
        return

    processed_count = 0
    for subfolder in subfolders:
        # 获取月份前缀，拼接目标文件名，如 Aug All.xlsx
        month_prefix = get_month_prefix(subfolder.name)
        output_filename = f"{month_prefix} All.xlsx"
        output_file_path = base_folder / output_filename

        merge_folder_excels(subfolder, output_file_path)
        processed_count += 1

    print("\n" + "=" * 65)
    print(f"🎉 全部处理完毕！共处理了 {processed_count} 个月份子文件夹。")
    print(f"📁 汇总生成的 Excel 均保存在总路径下: {base_folder}")
    print("=" * 65)


if __name__ == "__main__":
    main()