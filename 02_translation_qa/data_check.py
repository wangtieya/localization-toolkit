import os
import pandas as pd
import json
from openpyxl import load_workbook
from openpyxl.styles import Alignment
import re


def process_excel_files(folder_path):
    excel_files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls'))]

    for file_name in excel_files:
        file_path = os.path.join(folder_path, file_name)
        df = pd.read_excel(file_path)

        # 清空G列和H列（第6、7列）
        if len(df.columns) > 6:
            df.iloc[:, 6] = ''
        if len(df.columns) > 7:
            df.iloc[:, 7] = ''

        # 清空I列和J列（第8、9列）
        if len(df.columns) > 8:
            df.iloc[:, 8] = ''
        if len(df.columns) > 9:
            df.iloc[:, 9] = ''

        major_counts = []
        minor_counts = []
        major_data = []
        minor_data = []

        for idx in range(len(df)):
            f_value = df.iloc[idx, 5] if len(df.columns) > 5 else ''
            major_count = 0
            minor_count = 0
            majors = []
            minors = []

            if pd.notna(f_value) and isinstance(f_value, str) and f_value.startswith('['):
                try:
                    data = json.loads(f_value)
                    if isinstance(data, list):
                        for item in data:
                            if isinstance(item, dict) and 'severity' in item:
                                if item['severity'].lower() == 'major':
                                    major_count += 1
                                    majors.append(item)
                                elif item['severity'].lower() == 'minor':
                                    minor_count += 1
                                    minors.append(item)
                except:
                    pass

            major_counts.append(major_count)
            minor_counts.append(minor_count)
            major_data.append(format_json_array(majors) if majors else '')
            minor_data.append(format_json_array(minors) if minors else '')

        # 填充G列和H列（第6、7列）
        if len(df.columns) > 6:
            df.iloc[:, 6] = major_counts
        if len(df.columns) > 7:
            df.iloc[:, 7] = minor_counts

        # 填充I列和J列（第8、9列）
        if len(df.columns) > 8:
            df.iloc[:, 8] = major_data
        if len(df.columns) > 9:
            df.iloc[:, 9] = minor_data

        # 删除E、K、L、M列（第4、10、11、12列）
        cols_to_drop = []
        if len(df.columns) > 4:
            cols_to_drop.append(df.columns[4])
        if len(df.columns) > 10:
            cols_to_drop.append(df.columns[10])
        if len(df.columns) > 11:
            cols_to_drop.append(df.columns[11])
        if len(df.columns) > 12:
            cols_to_drop.append(df.columns[12])

        df = df.drop(columns=cols_to_drop, errors='ignore')

        # 保存为xlsx文件
        temp_file_path = os.path.join(folder_path, f"temp_{file_name}")
        df.to_excel(temp_file_path, index=False)

        # 设置单元格左对齐和自动调整列宽
        set_cell_alignment_and_width(temp_file_path)

        # 重命名文件
        new_file_name = generate_new_filename(file_name)
        new_file_path = os.path.join(folder_path, new_file_name)

        # 删除原文件，重命名临时文件
        if os.path.exists(file_path):
            os.remove(file_path)
        os.rename(temp_file_path, new_file_path)

        print(f"处理完成: {file_name} -> {new_file_name}")


def format_json_array(data):
    """格式化JSON数组，保持原始格式"""
    if not data:
        return ''

    items = []
    for item in data:
        item_str = '{'
        first = True
        for key, value in item.items():
            if not first:
                item_str += ','
            item_str += f'"{key}":"{value}"'
            first = False
        item_str += '}'
        items.append(item_str)

    return '[' + ',\n'.join(items) + ']'


def set_cell_alignment_and_width(file_path):
    """设置单元格左对齐和自动调整列宽"""
    workbook = load_workbook(file_path)
    worksheet = workbook.active

    # 设置所有单元格左对齐
    for row in worksheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal='left', vertical='center')

    # 自动调整列宽
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)  # 最大宽度限制为50
        worksheet.column_dimensions[column_letter].width = adjusted_width

    workbook.save(file_path)


def generate_new_filename(old_filename):
    """生成新的文件名"""
    # 提取.csv前的5个字符
    match = re.search(r'(.{5})\.csv', old_filename)
    if match:
        prefix = match.group(1)
    else:
        # 如果没有找到.csv，使用原文件名前5个字符
        prefix = old_filename[:5]

    return f"{prefix}.xlsx"


if __name__ == "__main__":
    folder_path = input("请输入文件夹路径: ").strip().strip('"\'')
    process_excel_files(folder_path)
    print("所有文件处理完成！")
