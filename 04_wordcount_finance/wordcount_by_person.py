import os
import re
import pandas as pd
import concurrent.futures
from openpyxl.styles import Font, Alignment

# 语言全称与短代码的映射字典
LANGUAGE_MAP = {
    'portuguese': 'PTB',
    'spanish': 'ES',
    'chinese': 'CN',
    'french': 'FR',
    'german': 'DE',
    'italian': 'IT',
    'english': 'EN',
    'japanese': 'JP',
    'korean': 'KO'
}


def extract_language(filename):
    """从文件名中提取并转换语言代码"""
    lang_pattern = '|'.join(LANGUAGE_MAP.keys())
    full_name_match = re.search(fr'(?i)({lang_pattern})_({lang_pattern})', filename)
    if full_name_match:
        src = LANGUAGE_MAP[full_name_match.group(1).lower()]
        tgt = LANGUAGE_MAP[full_name_match.group(2).lower()]
        return f"{src}>{tgt}"

    short_code_match = re.search(r'([A-Z]{2,3})-([A-Z]{2,3})', filename)
    if short_code_match:
        return f"{short_code_match.group(1)}>{short_code_match.group(2)}"

    return ""


# ================== 字数统计与 Tag 清理核心逻辑 ==================

TAG_PATTERN = re.compile(r"<[^>]*>")


def strip_tags(value: str) -> str:
    if not isinstance(value, str):
        return ""
    return TAG_PATTERN.sub("", value)


def is_cjk_character(character: str) -> bool:
    code_point = ord(character)
    return (
            0x3400 <= code_point <= 0x4DBF
            or 0x4E00 <= code_point <= 0x9FFF
            or 0xF900 <= code_point <= 0xFAFF
            or 0x20000 <= code_point <= 0x2A6DF
            or 0x2A700 <= code_point <= 0x2B73F
            or 0x2B740 <= code_point <= 0x2B81F
            or 0x2B820 <= code_point <= 0x2CEAF
            or 0x30000 <= code_point <= 0x323AF
            or 0x3040 <= code_point <= 0x30FF
            or 0xAC00 <= code_point <= 0xD7AF
    )


def is_latin_digit_token_character(character: str) -> bool:
    return (character.isalpha() or character.isdigit()) and not is_cjk_character(character)


def count_words_latin(value: str) -> int:
    return sum(
        1
        for token in value.split()
        if any(character.isalpha() or character.isdigit() for character in token)
    )


def count_words_cjk(value: str) -> int:
    count = 0
    in_latin_digit_token = False
    for character in value:
        if is_cjk_character(character):
            in_latin_digit_token = False
            count += 1
        elif is_latin_digit_token_character(character):
            if not in_latin_digit_token:
                count += 1
                in_latin_digit_token = True
        else:
            in_latin_digit_token = False
    return count


def count_words(value: str, is_cjk_language: bool) -> int:
    if not value.strip():
        return 0
    if is_cjk_language:
        return count_words_cjk(value)
    return count_words_latin(value)


# ====================================================================================


def process_folder(task_info):
    """
    子线程任务：处理单个文件夹下的所有 Excel 文件。
    """
    root, files_list, folder_name, name_col, target_word_col = task_info
    folder_results = []

    for file in files_list:
        excel_path = os.path.join(root, file)
        lang_code = extract_language(file)

        is_cjk = False
        if lang_code and '>' in lang_code:
            src_lang = lang_code.split('>')[0]
            if src_lang in ['CN', 'JP', 'KO']:
                is_cjk = True

        try:
            df = pd.read_excel(excel_path, sheet_name=0, engine='openpyxl')
        except Exception as e:
            print(f"读取文件失败: {file}, 错误: {e}")
            continue

        if name_col not in df.columns or 'Original Source' not in df.columns:
            continue

        if target_word_col == 'SO Word':
            # 【SO 文件夹核心逻辑】：区分是否与 P 相同
            p_col = 'Production Resouce name'
            has_p_col = p_col in df.columns

            so_df = df[df[name_col].notna()].copy()
            unique_names = so_df[name_col].unique()

            for name in unique_names:
                user_rows = so_df[so_df[name_col] == name]

                if has_p_col:
                    same_rows = user_rows[user_rows[name_col] == user_rows[p_col]]
                    diff_rows = user_rows[user_rows[name_col] != user_rows[p_col]]
                else:
                    same_rows = df.iloc[0:0]
                    diff_rows = user_rows

                # 针对 "Yes" (与P相同) 统计字数
                if not same_rows.empty:
                    sources_same = same_rows['Original Source'].dropna().astype(str).tolist()
                    # 【关键修复】：逐行清理并统计，防止未闭合的标签跨行吞噬数据
                    words_same = sum(count_words(strip_tags(src), is_cjk) for src in sources_same)
                    if words_same > 0:
                        folder_results.append({
                            'Batch': folder_name, 'Language': lang_code, 'Name': name,
                            'P Word': 0, 'SO Word': words_same, 'Same as P?': 'Yes', 'QA Word': 0
                        })

                # 针对 "No" (与P不同) 统计字数
                if not diff_rows.empty:
                    sources_diff = diff_rows['Original Source'].dropna().astype(str).tolist()
                    # 【关键修复】：逐行清理并统计
                    words_diff = sum(count_words(strip_tags(src), is_cjk) for src in sources_diff)
                    if words_diff > 0:
                        folder_results.append({
                            'Batch': folder_name, 'Language': lang_code, 'Name': name,
                            'P Word': 0, 'SO Word': words_diff, 'Same as P?': 'No', 'QA Word': 0
                        })
                print(f"[SO完成] 文件夹[{folder_name}] | 名字[{name}]已拆分完成")

        else:
            # 【P 或 QA 文件夹原始逻辑】
            unique_names = df[name_col].dropna().unique()
            for name in unique_names:
                user_rows = df[df[name_col] == name]
                sources = user_rows['Original Source'].dropna().astype(str).tolist()

                # 【关键修复】：逐行清理并统计，完全对齐 tsv_wordcount_v2 的运行模式
                total_words = sum(count_words(strip_tags(src), is_cjk) for src in sources)

                row_data = {
                    'Batch': folder_name,
                    'Language': lang_code,
                    'Name': name,
                    'P Word': total_words if target_word_col == 'P Word' else 0,
                    'SO Word': total_words if target_word_col == 'SO Word' else 0,
                    'Same as P?': 'N/A',
                    'QA Word': total_words if target_word_col == 'QA Word' else 0
                }
                folder_results.append(row_data)
                print(f"[线程完成] 文件夹[{folder_name}] | 名字[{name}] | 字数[{total_words}]")

    return folder_results


def main():
    target_dir = input("请输入包含文件夹的所在路径: ").strip()
    if target_dir.startswith(('"', "'")) and target_dir.endswith(('"', "'")):
        target_dir = target_dir[1:-1]

    if not os.path.exists(target_dir):
        print("您输入的路径不存在，请检查后重试。")
        return

    print("正在扫描目标路径下的文件结构...")
    folder_tasks = []

    for root, dirs, files in os.walk(target_dir):
        folder_name = os.path.basename(root)

        if 'QA' in folder_name:
            col_info = ('QAer name', 'QA Word')
        elif 'SO' in folder_name:
            col_info = ('SO fixing Resouce name', 'SO Word')
        elif 'P' in folder_name:
            col_info = ('Production Resouce name', 'P Word')
        else:
            continue

        valid_files = [f for f in files if f.endswith('.xlsx') and not f.startswith('~')]
        if valid_files:
            folder_tasks.append((root, valid_files, folder_name, col_info[0], col_info[1]))

    if not folder_tasks:
        print("未找到任何符合条件的文件夹（需带有P/SO/QA）或Excel文件。")
        return

    print(f"开始多线程并行处理 (包含SO人员交叉一致性判定)...")

    results = []
    max_workers = min(8, os.cpu_count() or 4)

    with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = [executor.submit(process_folder, task) for task in folder_tasks]
        for future in concurrent.futures.as_completed(futures):
            try:
                task_results = future.result()
                results.extend(task_results)
            except Exception as e:
                print(f"线程执行异常: {e}")

    if not results:
        print("没有提取到任何有效数据。")
        return

    print("\n数据处理完毕，正在生成单 Sheet 的 data.xlsx...")
    new_data_df = pd.DataFrame(results)

    desired_columns = ['Batch', 'Language', 'Name', 'P Word', 'SO Word', 'Same as P?', 'QA Word']
    new_data_df = new_data_df.reindex(columns=desired_columns)

    data_output_path = os.path.join(target_dir, "data.xlsx")

    try:
        if os.path.exists(data_output_path):
            existing_df = pd.read_excel(data_output_path, sheet_name=0)
            final_df = pd.concat([existing_df, new_data_df], ignore_index=True)
            print(f"已在原有的明细中追加了 {len(new_data_df)} 条新纪录。")
        else:
            final_df = new_data_df
            print(f"生成了全新的 data.xlsx。")

        for col in ['P Word', 'SO Word', 'QA Word']:
            final_df[col] = pd.to_numeric(final_df[col], errors='coerce').fillna(0)

        final_df = final_df.reindex(columns=desired_columns)

        with pd.ExcelWriter(data_output_path, engine='openpyxl') as writer:
            final_df.to_excel(writer, sheet_name='Raw Data', index=False)

            workbook = writer.book
            ws = workbook['Raw Data']
            calibri_font = Font(name='Calibri', size=11)
            left_alignment = Alignment(horizontal='left', vertical='center')

            for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                for cell in row:
                    cell.font = calibri_font
                    cell.alignment = left_alignment

        print(f"\n✅ 全部完成！明细数据已保存至: {os.path.abspath(data_output_path)}")

    except Exception as e:
        print(f"保存 Excel 时出错: {e}")
        if "Permission denied" in str(e) or "无权限" in str(e):
            print(">>> 提示：请检查 data.xlsx 是否被打开，请关闭后再试。")


if __name__ == "__main__":
    main()