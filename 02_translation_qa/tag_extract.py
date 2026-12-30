import os
import re
from openpyxl import load_workbook
import warnings

# 忽略 openpyxl 的一些无关警告
warnings.filterwarnings('ignore')


def extract_tags(text):
    """
    从文本中提取 <NE>...</NE> 和 <NE:name>...</NE:name> 包裹的内容
    """
    if text is None:
        return ""

    # 确保输入是字符串
    text_str = str(text)

    # 正则表达式：匹配 <NE> 或 <NE:name> 开头，以及对应的结束标签
    # <NE[^>]*> 匹配 <NE> 或 <NE:name> 等
    # .*? 匹配中间的任意内容（非贪婪模式）
    # </NE[^>]*> 匹配 </NE> 或 </NE:name> 等
    pattern = r'<NE[^>]*>.*?</NE[^>]*>'

    # 查找所有匹配项 (re.DOTALL 允许跨行匹配)
    matches = re.findall(pattern, text_str, re.DOTALL)

    # 如果找到匹配项，用换行符连接它们；否则返回空字符串
    if matches:
        return "\n".join(matches)
    return ""


def process_excel_file(file_path):
    """
    处理单个 Excel 文件：读取 A-H 列，提取标签，写入 I-P 列
    """
    try:
        print(f"正在处理: {os.path.basename(file_path)}")

        # 加载 Excel 文件
        wb = load_workbook(file_path)

        # 遍历文件中的所有工作表 (Sheet)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            max_row = ws.max_row

            # 标记该表是否有数据被提取
            extracted_count = 0

            # 遍历每一行
            for row in range(1, max_row + 1):
                # 遍历 A 到 H 列 (列索引 1 到 8)
                for col in range(1, 9):
                    cell_value = ws.cell(row=row, column=col).value

                    if cell_value:
                        # 提取标签内容
                        extracted_text = extract_tags(cell_value)

                        if extracted_text:
                            # 写入对应的 I 到 P 列 (列索引 9 到 16)
                            # 对应关系: col 1(A) -> col 9(I), col 2(B) -> col 10(J) ...
                            target_col = col + 8
                            ws.cell(row=row, column=target_col).value = extracted_text
                            extracted_count += 1

            if extracted_count > 0:
                print(f"  - 工作表 '{sheet_name}' 成功提取了 {extracted_count} 处标签")

        # 保存修改后的文件 (直接覆盖原文件)
        wb.save(file_path)
        print(f"✓ 完成: {os.path.basename(file_path)}\n")
        return True

    except Exception as e:
        print(f"✗ 处理文件 {os.path.basename(file_path)} 时出错: {str(e)}\n")
        return False


def main():
    print("=" * 50)
    print("Excel 标签提取工具 (<NE> 和 <NE:name>)")
    print("逻辑: 读取 A-H 列 -> 提取标签 -> 写入 I-P 列")
    print("=" * 50)

    # 1. 获取用户输入的文件夹路径
    folder_path = input("\n请输入包含 Excel 文件的文件夹路径: ").strip()

    # 去除路径两端可能存在的引号 (Windows 复制路径时常有)
    folder_path = folder_path.strip('"').strip("'")

    if not os.path.exists(folder_path):
        print(f"错误: 找不到文件夹路径 '{folder_path}'")
        return

    # 2. 查找所有的 Excel 文件 (.xlsx, .xlsm)
    # 注意：openpyxl 不支持旧版的 .xls 文件，如果需要处理 .xls，建议先另存为 .xlsx
    excel_files = []
    for file in os.listdir(folder_path):
        if file.lower().endswith(('.xlsx', '.xlsm')):
            excel_files.append(os.path.join(folder_path, file))

    if not excel_files:
        print("提示: 在该文件夹下没有找到支持的 Excel 文件 (.xlsx 或 .xlsm)。")
        return

    print(f"\n共找到 {len(excel_files)} 个 Excel 文件，开始处理...\n")

    # 3. 询问是否备份 (强烈建议)
    backup = input("是否在处理前备份原文件？(y/n, 默认 y): ").strip().lower()
    if backup != 'n':
        import shutil
        import time
        backup_dir = os.path.join(folder_path, f"backup_{int(time.time())}")
        os.makedirs(backup_dir, exist_ok=True)
        for file_path in excel_files:
            shutil.copy2(file_path, os.path.join(backup_dir, os.path.basename(file_path)))
        print(f"✓ 已将原文件备份至: {backup_dir}\n")

    # 4. 逐个处理文件
    success_count = 0
    for file_path in excel_files:
        if process_excel_file(file_path):
            success_count += 1

    print("=" * 50)
    print(f"处理完毕！成功处理了 {success_count}/{len(excel_files)} 个文件。")
    print("=" * 50)


if __name__ == "__main__":
    main()
