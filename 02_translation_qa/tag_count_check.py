import os
import pandas as pd
import re
import warnings

warnings.filterwarnings('ignore')


def extract_meeting_type(value):
    """提取第二个_和第二个-之前的内容"""
    try:
        # 分割下划线
        parts = value.split('_')
        if len(parts) < 3:
            return None

        # 获取第三个部分（索引2），也就是第二个_之后的部分
        third_part = parts[2]

        # 在第三个部分中分割连字符
        hyphen_parts = third_part.split('-')
        if len(hyphen_parts) < 2:
            return None

        # 返回第二个连字符之前的部分
        return hyphen_parts[0]
    except:
        return None


def check_excel_files(folder_path):
    """检查指定文件夹下所有Excel文件"""

    # 收集所有结果
    all_results = []
    file_summary = []

    # 查找所有xlsx文件
    excel_files = [f for f in os.listdir(folder_path)
                   if f.lower().endswith(('.xlsx', '.xls'))]

    if not excel_files:
        print(f"在路径 {folder_path} 中没有找到Excel文件")
        return None

    print(f"找到 {len(excel_files)} 个Excel文件")

    # 处理每个Excel文件
    for file_name in excel_files:
        file_path = os.path.join(folder_path, file_name)
        print(f"正在处理: {file_name}")

        try:
            # 读取Excel文件
            df = pd.read_excel(file_path)

            # 检查列是否存在
            if 'A' not in df.columns and len(df.columns) > 0:
                # 如果列名不是A，取第一列为A列
                df = df.rename(columns={df.columns[0]: 'A'})
            if 'B' not in df.columns and len(df.columns) > 1:
                # 如果列名不是B，取第二列为B列
                df = df.rename(columns={df.columns[1]: 'B'})

            # 确保A列和B列存在
            if 'A' not in df.columns or 'B' not in df.columns:
                print(f"文件 {file_name} 缺少必要的列，跳过")
                continue

            # 任务1: 提取A列数据并统计种类
            meeting_types = []
            for value in df['A'].astype(str):
                meeting_type = extract_meeting_type(value)
                if meeting_type:
                    meeting_types.append(meeting_type)

            # 统计种类和数量
            type_counts = pd.Series(meeting_types).value_counts()

            # 任务2: 当B列包含<PName>时，检查A列对应的内容是否为onlinemeeting
            pname_rows = df[df['B'].astype(str).str.contains('<PName>', na=False)]

            non_onlinemeeting_types = []
            for idx, row in pname_rows.iterrows():
                meeting_type = extract_meeting_type(str(row['A']))
                if meeting_type and meeting_type != 'onlinemeeting':
                    non_onlinemeeting_types.append(meeting_type)

            # 任务3: 当A列提取的内容是onlinemeeting时，检查B列是否包含<NE>或<NE:name>
            onlinemeeting_rows = []
            missing_ne_rows = []

            for idx, row in df.iterrows():
                if pd.notna(row['A']):
                    meeting_type = extract_meeting_type(str(row['A']))
                    if meeting_type == 'onlinemeeting':
                        onlinemeeting_rows.append(idx)

                        # 检查B列是否包含<NE>或<NE:name>
                        b_value = str(row['B']) if pd.notna(row['B']) else ''
                        if '<NE>' not in b_value and '<NE:name>' not in b_value:
                            missing_ne_rows.append(idx)

            # 去重并统计
            unique_non_types = list(set(non_onlinemeeting_types))
            non_type_counts = pd.Series(non_onlinemeeting_types).value_counts()

            # 添加文件摘要
            file_summary.append({
                '文件名': file_name,
                '总行数': len(df),
                'A列提取的种类数': len(type_counts),
                '提取的种类': ', '.join(type_counts.index.tolist()),
                'B列包含<PName>的行数': len(pname_rows),
                '非onlinemeeting的种类数': len(unique_non_types),
                '非onlinemeeting的内容': ', '.join(unique_non_types) if unique_non_types else '无',
                'A列为onlinemeeting的行数': len(onlinemeeting_rows),
                '缺少<NE>或<NE:name>的行数': len(missing_ne_rows),
                'onlinemeeting行中缺少NE的比例': f"{len(missing_ne_rows) / len(onlinemeeting_rows) * 100:.2f}%"
                if len(onlinemeeting_rows) > 0 else "N/A"
            })

            # 收集详细结果
            for idx, row in df.iterrows():
                if pd.notna(row['A']):
                    meeting_type = extract_meeting_type(str(row['A']))
                    b_contains_pname = '<PName>' in str(row['B']) if pd.notna(row['B']) else False
                    b_value = str(row['B']) if pd.notna(row['B']) else ''
                    b_contains_ne = '<NE>' in b_value or '<NE:name>' in b_value

                    # 规则1: 当B列有<PName>时，A列必须是onlinemeeting
                    rule1_passed = not b_contains_pname or (b_contains_pname and meeting_type == 'onlinemeeting')

                    # 规则2: 当A列是onlinemeeting时，B列必须有<NE>或<NE:name>
                    rule2_passed = meeting_type != 'onlinemeeting' or b_contains_ne

                    all_results.append({
                        '文件名': file_name,
                        '行号': idx + 2,  # Excel行号从1开始，表头占1行
                        'A列原始值': str(row['A']),
                        '提取的内容': meeting_type if meeting_type else '提取失败',
                        'B列值': b_value if len(b_value) < 100 else b_value[:100] + '...',
                        'B列包含<PName>': '是' if b_contains_pname else '否',
                        'B列包含<NE>或<NE:name>': '是' if b_contains_ne else '否',
                        '规则1检查(PName规则)': '通过' if rule1_passed else '不通过',
                        '规则2检查(NE规则)': '通过' if rule2_passed else '不通过',
                        '整体状态': '正常' if (rule1_passed and rule2_passed) else '异常'
                    })

        except Exception as e:
            print(f"处理文件 {file_name} 时出错: {str(e)}")

    return file_summary, all_results


def main():
    """主函数"""
    print("=== Excel文件批量检查工具 ===")
    print("功能说明:")
    print("1. 检查A列第二个_和第二个-之前的内容")
    print("2. 检查当B列出现<PName>时，A列对应的内容是否为onlinemeeting")
    print("3. 检查当A列提取的内容是onlinemeeting时，B列是否包含<NE>或<NE:name>")
    print("4. 输出结果到新的Excel文件\n")

    # 获取用户输入的路径
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip()

    # 验证路径是否存在
    if not os.path.exists(folder_path):
        print(f"错误: 路径 '{folder_path}' 不存在")
        return

    # 检查Excel文件
    results = check_excel_files(folder_path)

    if not results:
        return

    file_summary, all_results = results

    # 创建输出文件路径
    output_path = os.path.join(folder_path, '检查结果.xlsx')

    # 写入Excel文件
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # 写入文件摘要
        if file_summary:
            summary_df = pd.DataFrame(file_summary)
            summary_df.to_excel(writer, sheet_name='文件摘要', index=False)

        # 写入详细结果
        if all_results:
            detail_df = pd.DataFrame(all_results)
            detail_df.to_excel(writer, sheet_name='详细结果', index=False)

        # 创建统计表
        if all_results:
            # 统计提取内容的种类
            type_stats = pd.DataFrame(all_results)['提取的内容'].value_counts().reset_index()
            type_stats.columns = ['提取的内容', '出现次数']

            # 统计规则1不符合的行
            rule1_fail = detail_df[detail_df['规则1检查(PName规则)'] == '不通过']
            if len(rule1_fail) > 0:
                rule1_stats = rule1_fail.groupby(['文件名', '提取的内容']).size().reset_index()
                rule1_stats.columns = ['文件名', '提取的内容', '违反PName规则次数']
            else:
                rule1_stats = pd.DataFrame(columns=['文件名', '提取的内容', '违反PName规则次数'])

            # 统计规则2不符合的行（A列是onlinemeeting但B列缺少NE）
            rule2_fail = detail_df[detail_df['规则2检查(NE规则)'] == '不通过']
            if len(rule2_fail) > 0:
                rule2_stats = rule2_fail.groupby(['文件名']).size().reset_index()
                rule2_stats.columns = ['文件名', '违反NE规则次数']

                # 添加详细信息
                rule2_detail = detail_df[detail_df['规则2检查(NE规则)'] == '不通过'][
                    ['文件名', '行号', 'A列原始值', 'B列值']]
                rule2_detail.columns = ['文件名', '行号', 'A列值', 'B列值']
            else:
                rule2_stats = pd.DataFrame(columns=['文件名', '违反NE规则次数'])
                rule2_detail = pd.DataFrame(columns=['文件名', '行号', 'A列值', 'B列值'])

            # 写入统计表
            type_stats.to_excel(writer, sheet_name='内容统计', index=False)
            rule1_stats.to_excel(writer, sheet_name='违反PName规则统计', index=False)
            rule2_stats.to_excel(writer, sheet_name='违反NE规则统计', index=False)
            rule2_detail.to_excel(writer, sheet_name='违反NE规则详情', index=False)

            # 创建规则通过率统计
            total_rows = len(detail_df)
            rule1_pass_rate = 100 - (len(rule1_fail) / total_rows * 100) if total_rows > 0 else 0
            rule2_pass_rate = 100 - (len(rule2_fail) / total_rows * 100) if total_rows > 0 else 0

            pass_rate_df = pd.DataFrame({
                '规则': ['规则1 (PName规则)', '规则2 (NE规则)', '整体'],
                '检查项': [
                    '当B列包含<PName>时，A列必须是onlinemeeting',
                    '当A列是onlinemeeting时，B列必须包含<NE>或<NE:name>',
                    '所有规则'
                ],
                '总检查行数': [total_rows, total_rows, total_rows],
                '不通过行数': [len(rule1_fail), len(rule2_fail), len(rule1_fail) + len(rule2_fail)],
                '通过率': [f"{rule1_pass_rate:.2f}%", f"{rule2_pass_rate:.2f}%",
                           f"{(100 - (len(rule1_fail) + len(rule2_fail)) / total_rows * 100):.2f}%" if total_rows > 0 else "0%"]
            })
            pass_rate_df.to_excel(writer, sheet_name='规则通过率统计', index=False)

    print(f"\n处理完成！结果已保存到: {output_path}")

    # 显示关键统计信息
    if file_summary:
        print(f"\n=== 关键统计信息 ===")
        print(f"处理文件数: {len(file_summary)}")

        # 统计PName规则违反情况
        total_pname_fail = sum(len(item['非onlinemeeting的内容'].split(', '))
                               for item in file_summary
                               if item['非onlinemeeting的内容'] != '无' and item['非onlinemeeting的内容'] != '')

        # 统计NE规则违反情况
        total_ne_fail = sum(item['缺少<NE>或<NE:name>的行数'] for item in file_summary)

        print(f"违反PName规则的情况: {total_pname_fail} 处")
        print(f"违反NE规则的情况: {total_ne_fail} 行")

        if total_pname_fail > 0:
            print("\n=== 违反PName规则的文件 ===")
            for summary in file_summary:
                if summary['非onlinemeeting的内容'] not in ['无', '']:
                    print(f"{summary['文件名']}: {summary['非onlinemeeting的内容']}")

        if total_ne_fail > 0:
            print("\n=== 违反NE规则的文件 ===")
            for summary in file_summary:
                if summary['缺少<NE>或<NE:name>的行数'] > 0:
                    print(f"{summary['文件名']}: {summary['缺少<NE>或<NE:name>的行数']} 行缺少NE")


if __name__ == "__main__":
    main()
