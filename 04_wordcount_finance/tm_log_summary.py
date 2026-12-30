import os
import re
import csv
import pandas as pd
from collections import defaultdict


def extract_log_data(folder_path, calc_100_wwc):
    results = []

    for filename in os.listdir(folder_path):
        if filename.endswith('.log'):
            file_path = os.path.join(folder_path, filename)

            try:
                with open(file_path, 'r', encoding='utf-8') as file:
                    content = file.read()

                    # 提取最后的语言方向（汇总部分）
                    lang_matches = re.findall(r'Language direction:\s*([^>\n]+)\s*>\s*([^\n]+)', content)
                    if lang_matches:
                        # 取最后一个匹配的语言方向
                        last_lang = lang_matches[-1]
                        lang_direction = f"{last_lang[0].strip()} > {last_lang[1].strip()}"
                    else:
                        lang_direction = "Unknown"

                    # 提取最后的Total行（汇总部分）
                    total_matches = re.findall(r'Total\s+(\d+)\s+(\d+)\s+(\d+)', content)
                    if total_matches:
                        # 取最后一个匹配的Total行
                        last_total = total_matches[-1]
                        total_value = last_total[1]  # 中间的Words数字
                    else:
                        total_value = "0"

                    # 提取最后的100%行（汇总部分）
                    hundred_matches = re.findall(r'100%\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if hundred_matches:
                        # 取最后一个匹配的100%行
                        last_hundred = hundred_matches[-1]
                        hundred_value = last_hundred[1]  # 中间的Words数字
                    else:
                        hundred_value = "0"

                    # 提取最后的Context Match行（汇总部分）
                    context_matches = re.findall(r'Context Match\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if context_matches:
                        # 取最后一个匹配的Context Match行
                        last_context = context_matches[-1]
                        context_value = last_context[1]  # 中间的Words数字
                    else:
                        context_value = "0"

                    # 提取最后的Repetitions行（汇总部分）
                    repetitions_matches = re.findall(r'Repetitions\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if repetitions_matches:
                        # 取最后一个匹配的Repetitions行
                        last_repetitions = repetitions_matches[-1]
                        repetitions_value = last_repetitions[1]  # 中间的Words数字
                    else:
                        repetitions_value = "0"

                    # 提取95% - 99%行
                    p95_99_matches = re.findall(r'95% - 99%\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if p95_99_matches:
                        last_p95_99 = p95_99_matches[-1]
                        p95_99_value = last_p95_99[1]
                    else:
                        p95_99_value = "0"

                    # 提取85% - 94%行
                    p85_94_matches = re.findall(r'85% - 94%\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if p85_94_matches:
                        last_p85_94 = p85_94_matches[-1]
                        p85_94_value = last_p85_94[1]
                    else:
                        p85_94_value = "0"

                    # 提取75% - 84%行
                    p75_84_matches = re.findall(r'75% - 84%\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if p75_84_matches:
                        last_p75_84 = p75_84_matches[-1]
                        p75_84_value = last_p75_84[1]
                    else:
                        p75_84_value = "0"

                    # 提取50% - 74%行
                    p50_74_matches = re.findall(r'50% - 74%\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if p50_74_matches:
                        last_p50_74 = p50_74_matches[-1]
                        p50_74_value = last_p50_74[1]
                    else:
                        p50_74_value = "0"

                    # 提取No Match行
                    no_match_matches = re.findall(r'No Match\s+(\d+)\s+(\d+)\s+([\d.]+)', content)
                    if no_match_matches:
                        last_no_match = no_match_matches[-1]
                        no_match_value = last_no_match[1]
                    else:
                        no_match_value = "0"

                    results.append([
                        lang_direction,
                        total_value,
                        hundred_value,
                        context_value,
                        repetitions_value,
                        p95_99_value,
                        p85_94_value,
                        p75_84_value,
                        p50_74_value,
                        no_match_value
                    ])

                    print(f"处理文件: {filename}")
                    print(f"  语言方向: {lang_direction}")
                    print(f"  Total Words: {total_value}")
                    print(f"  100% Words: {hundred_value}")
                    print(f"  Context Match Words: {context_value}")
                    print(f"  Repetitions Words: {repetitions_value}")
                    print(f"  95% - 99% Words: {p95_99_value}")
                    print(f"  85% - 94% Words: {p85_94_value}")
                    print(f"  75% - 84% Words: {p75_84_value}")
                    print(f"  50% - 74% Words: {p50_74_value}")
                    print(f"  No Match Words: {no_match_value}")

            except Exception as e:
                print(f"处理文件 {filename} 时出错: {e}")

    # 创建第一个tab的数据DataFrame
    first_tab_data = []
    for row in results:
        first_tab_data.append({
            'Language direction': row[0],
            'Total Words': int(row[1]),
            '100% Words': int(row[2]),
            'Context Match Words': int(row[3]),
            'Repetitions Words': int(row[4]),
            '95% - 99% Words': int(row[5]),
            '85% - 94% Words': int(row[6]),
            '75% - 84% Words': int(row[7]),
            '50% - 74% Words': int(row[8]),
            'No Match Words': int(row[9])
        })

    first_tab_df = pd.DataFrame(first_tab_data)

    # 创建第二个tab的统计数据
    summary_df = create_summary_tab(results, calc_100_wwc)

    # 使用ExcelWriter保存多个sheet到一个Excel文件
    excel_output_path = os.path.join(folder_path, 'result.xlsx')
    with pd.ExcelWriter(excel_output_path, engine='openpyxl') as writer:
        first_tab_df.to_excel(writer, sheet_name='word count', index=False)
        summary_df.to_excel(writer, sheet_name='summary', index=False)

    print(f"\nExcel文件已保存到: {excel_output_path}")
    print(f"共处理了 {len(results)} 个文件")

    return results


def create_summary_tab(results, calc_100_wwc):
    """创建第二个tab的汇总统计数据，横向排列"""

    # 按语言方向分组数据
    language_data = defaultdict(list)

    for row in results:
        lang_direction = row[0]
        language_data[lang_direction].append(row)

    # 定义类别 (加入WWC)
    categories = [
        'Context Match',
        'Repetitions',
        '100%',
        '95%~99%',
        '75%-94%',
        '0%~74%',
        'WWC'
    ]

    # 创建汇总数据的字典
    summary_dict = {'Category': categories}

    # 为每个语言方向计算汇总数据
    for lang in language_data:
        lang_rows = language_data[lang]

        # 计算每个类别的总和
        context_total = sum(int(row[3]) for row in lang_rows)  # Context Match Words
        repetitions_total = sum(int(row[4]) for row in lang_rows)  # Repetitions Words
        hundred_total = sum(int(row[2]) for row in lang_rows)  # 100% Words
        p95_99_total = sum(int(row[5]) for row in lang_rows)  # 95% - 99% Words
        p85_94_total = sum(int(row[6]) for row in lang_rows)  # 85% - 94% Words
        p75_84_total = sum(int(row[7]) for row in lang_rows)  # 75% - 84% Words
        p50_74_total = sum(int(row[8]) for row in lang_rows)  # 50% - 74% Words
        no_match_total = sum(int(row[9]) for row in lang_rows)  # No Match Words

        # 计算组合类别
        p75_94_total = p85_94_total + p75_84_total  # 75%-94%
        p0_74_total = p50_74_total + no_match_total  # 0%~74%

        # 计算WWC
        wwc = (p0_74_total * 1) + (p75_94_total * 0.6) + (p95_99_total * 0.3) + (repetitions_total * 0.2)

        # 判断是否需要加入 100% 字数的计算
        if calc_100_wwc == 'Y':
            wwc += (hundred_total * 0.2)

        # 为每个语言方向添加数据列
        summary_dict[lang] = [
            context_total,
            repetitions_total,
            hundred_total,
            p95_99_total,
            p75_94_total,
            p0_74_total,
            round(wwc, 2)  # 考虑到相乘可能产生多位小数，这里做了保留2位小数的处理
        ]

    # 创建DataFrame
    summary_df = pd.DataFrame(summary_dict)

    return summary_df


if __name__ == "__main__":
    folder_path = input("请输入文件夹路径: ")

    # 增加询问是否将100%算入WWC的输入逻辑
    calc_100_wwc = input("是否将100%字数算入WWC中 (输入Y或N): ").strip().upper()
    while calc_100_wwc not in ['Y', 'N']:
        calc_100_wwc = input("输入无效，请重新输入Y或N: ").strip().upper()

    extract_log_data(folder_path, calc_100_wwc)