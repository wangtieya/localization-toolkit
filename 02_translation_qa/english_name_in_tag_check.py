import os
import re
import openpyxl
from openpyxl.styles import PatternFill


def contains_chinese(text):
    """
    判断字符串中是否包含中文字符
    """
    # \u4e00-\u9fa5 是中文字符的 Unicode 范围
    return bool(re.search(r'[\u4e00-\u9fa5]', text))


def process_excel_files():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip()

    # 检查路径是否存在
    if not os.path.exists(folder_path):
        print("错误：找不到该文件夹，请检查路径是否正确。")
        return

    # 定义黄色的填充样式
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 定义正则表达式，匹配两种标签内的内容 (忽略大小写)
    # 匹配 <NE:name>内容</NE:name> 或 <PName>内容</PName>
    pattern = re.compile(r'<NE:name>(.*?)</NE:name>|<PName>(.*?)</PName>', re.IGNORECASE)

    processed_count = 0

    # 2. 遍历文件夹下的所有文件
    for filename in os.listdir(folder_path):
        # 只处理 .xlsx 文件，且排除临时文件(以~$开头)
        if filename.endswith(".xlsx") and not filename.startswith("~$"):
            file_path = os.path.join(folder_path, filename)
            print(f"正在处理文件: {filename} ...")

            try:
                # 加载 Excel 文件
                wb = openpyxl.load_workbook(file_path)

                # 遍历文件中的所有 Sheet
                for sheet in wb.worksheets:
                    # 从第2行开始遍历（跳过第1行表头），直到最后一行
                    for row in range(2, sheet.max_row + 1):
                        # 获取 P 列的单元格 (P列对应的是第16列，也可以直接用 'P' + str(row))
                        cell = sheet[f'P{row}']
                        cell_value = cell.value

                        if cell_value and isinstance(cell_value, str):
                            # 3. 查找所有被标签包裹的内容
                            matches = pattern.findall(cell_value)

                            if matches:
                                # matches 是一个元组列表，例如 [('张三', ''), ('', 'Michael Lenke')]
                                # 我们需要把元组中非空的部分提取出来
                                extracted_texts = [m[0] if m[0] else m[1] for m in matches]

                                # 4. 判断提取的内容是否为非中文
                                for text in extracted_texts:
                                    text = text.strip()  # 去除首尾空格
                                    if text and not contains_chinese(text):
                                        # 如果内容不为空且不包含中文，则将单元格标黄
                                        cell.fill = yellow_fill
                                        break  # 只要有一个标签符合条件就标黄，并跳出当前单元格的判断

                # 5. 保存文件 (另存为新文件，防止破坏原数据)
                new_filename = filename.replace(".xlsx", "_已检查.xlsx")
                new_file_path = os.path.join(folder_path, new_filename)
                wb.save(new_file_path)
                print(f"  -> 完成！已保存为: {new_filename}")
                processed_count += 1

            except Exception as e:
                print(f"  -> 处理文件 {filename} 时出错: {e}")

    print(f"\n全部处理完毕！共处理了 {processed_count} 个 Excel 文件。")


if __name__ == "__main__":
    process_excel_files()