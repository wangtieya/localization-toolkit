import os
import pandas as pd
import json
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def process_severity_data(text):
    """
    处理G列数据，将major和minor数据分别提取到J列和K列
    """
    if not text or text == '[]' or text.strip() == '':
        return '', ''

    # 清理数据，确保是有效的JSON数组格式
    cleaned_text = text.strip()
    if not cleaned_text.startswith('['):
        cleaned_text = '[' + cleaned_text
    if not cleaned_text.endswith(']'):
        cleaned_text = cleaned_text + ']'

    try:
        # 尝试解析JSON
        data = json.loads(cleaned_text)
    except:
        try:
            # 如果JSON解析失败，尝试手动分割
            # 使用正则表达式匹配每个对象
            pattern = r'\{[^}]+\}'
            matches = re.findall(pattern, cleaned_text)
            data = []
            for match in matches:
                try:
                    # 清理每个对象字符串并尝试解析
                    obj_str = match.replace("'", '"')  # 将单引号转为双引号
                    obj = json.loads(obj_str)
                    data.append(obj)
                except:
                    continue
        except:
            return '', ''

    if not data:
        return '', ''

    # 分离major和minor数据
    major_data = []
    minor_data = []

    for item in data:
        if isinstance(item, dict) and 'severity' in item:
            if item['severity'] == 'major':
                major_data.append(item)
            elif item['severity'] == 'minor':
                minor_data.append(item)

    # 构建结果字符串
    j_result = json.dumps(major_data, ensure_ascii=False) if major_data else ''
    k_result = json.dumps(minor_data, ensure_ascii=False) if minor_data else ''

    return j_result, k_result


def find_column_by_position(df, target_position):
    """
    根据列的位置（字母位置）找到对应的列名
    target_position: 列的字母，如 'G', 'J', 'K'
    """
    # 将字母转换为列索引（A=0, B=1, ..., G=6, J=9, K=10）
    target_index = ord(target_position.upper()) - ord('A')

    if target_index < len(df.columns):
        return df.columns[target_index]
    else:
        return None


def auto_adjust_column_width(file_path):
    """
    自动调整Excel文件的列宽
    """
    try:
        # 使用openpyxl加载工作簿
        workbook = load_workbook(file_path)
        worksheet = workbook.active

        # 遍历所有列，自动调整列宽
        for column in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)

            # 遍历列中的每个单元格，找到最长的内容
            for cell in column:
                try:
                    if cell.value:
                        # 计算单元格内容的长度
                        cell_length = len(str(cell.value))
                        if cell_length > max_length:
                            max_length = cell_length
                except:
                    pass

            # 设置列宽，留一些边距
            adjusted_width = min(max_length + 2, 50)  # 最大宽度限制为50
            worksheet.column_dimensions[column_letter].width = adjusted_width

        # 保存调整后的文件
        workbook.save(file_path)
        print(f"  ✅ 已自动调整列宽")

    except Exception as e:
        print(f"  ⚠️  调整列宽时出错: {str(e)}")


def process_excel_files(folder_path):
    """
    处理文件夹中的所有Excel文件
    """
    # 获取文件夹中的所有Excel文件
    excel_files = [f for f in os.listdir(folder_path)
                   if f.endswith(('.xlsx', '.xls')) and not f.startswith('~')]

    if not excel_files:
        print("在指定文件夹中未找到Excel文件")
        return

    print(f"找到 {len(excel_files)} 个Excel文件:")
    for file in excel_files:
        print(f"  - {file}")

    for file_name in excel_files:
        file_path = os.path.join(folder_path, file_name)
        print(f"\n正在处理文件: {file_name}")

        try:
            # 读取Excel文件
            df = pd.read_excel(file_path)

            # 调试信息：显示所有列名
            print(f"  文件列名: {list(df.columns)}")

            # 根据位置找到G、J、K列的实际列名
            g_column_name = find_column_by_position(df, 'G')
            j_column_name = find_column_by_position(df, 'J')
            k_column_name = find_column_by_position(df, 'K')

            print(f"  G列位置对应的列名: {g_column_name}")
            print(f"  J列位置对应的列名: {j_column_name}")
            print(f"  K列位置对应的列名: {k_column_name}")

            if not g_column_name:
                print(f"  ⚠️  文件 {file_name} 中没有找到G列位置，跳过处理")
                continue

            # 处理每一行数据
            j_data = []
            k_data = []

            for index, row in df.iterrows():
                g_value = row[g_column_name] if pd.notna(row[g_column_name]) else ''
                j_result, k_result = process_severity_data(str(g_value))
                j_data.append(j_result)
                k_data.append(k_result)

            # 更新原有的J列和K列数据
            if j_column_name:
                df[j_column_name] = j_data
                print(f"  ✅ 已更新J列数据: {j_column_name}")
            else:
                print(f"  ⚠️  没有找到J列位置，跳过J列更新")

            if k_column_name:
                df[k_column_name] = k_data
                print(f"  ✅ 已更新K列数据: {k_column_name}")
            else:
                print(f"  ⚠️  没有找到K列位置，跳过K列更新")

            # 保存文件（覆盖原文件）
            df.to_excel(file_path, index=False)
            print(f"  ✅  文件 {file_name} 处理完成")
            print(f"  处理了 {len(df)} 行数据")

            # 显示前几行的处理结果示例
            if len(df) > 0:
                print(f"  第一行G列数据: {df.iloc[0][g_column_name]}")
                if j_column_name:
                    print(f"  第一行J列结果: {df.iloc[0][j_column_name]}")
                if k_column_name:
                    print(f"  第一行K列结果: {df.iloc[0][k_column_name]}")

            # 自动调整列宽
            auto_adjust_column_width(file_path)

        except Exception as e:
            print(f"  ❌  处理文件 {file_name} 时出错: {str(e)}")
            import traceback
            traceback.print_exc()


def main():
    """
    主函数，获取用户输入并处理文件
    """
    print("=" * 60)
    print("Excel文件处理工具")
    print("功能：将G列的major和minor数据分别提取到J列和K列")
    print("说明：会根据列的位置（G=第7列，J=第10列，K=第11列）找到对应的列")
    print("      并自动调整所有列的宽度")
    print("=" * 60)

    folder_path = input("\n请输入包含Excel文件的文件夹路径: ").strip()

    # 移除路径两端的引号（如果有）
    folder_path = folder_path.strip('"').strip("'")

    if not os.path.exists(folder_path):
        print("❌ 路径不存在，程序结束")
        return

    if not os.path.isdir(folder_path):
        print("❌ 输入的不是文件夹路径，程序结束")
        return

    print(f"\n开始处理文件夹: {folder_path}")
    process_excel_files(folder_path)
    print("\n🎉 所有文件处理完成！")


if __name__ == "__main__":
    main()
