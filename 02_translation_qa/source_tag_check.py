import os
import re
import openpyxl

# 定义我们要检测的目标标签
TARGET_TAGS = ['NE', 'PName', 'NE:name']
# 编译正则表达式：匹配 <NE>, </NE>, <PName>, </PName>, <NE:name>, </NE:name>
TAG_PATTERN = re.compile(r'</?(?:' + '|'.join(TARGET_TAGS) + r')>')


def validate_tags(text):
    """
    校验文本中的标签是否合法。
    返回 None 表示合法；返回英文错误信息字符串表示不合法。
    """
    if not text or not isinstance(text, str):
        return None

    # 按顺序提取文本中出现的所有目标标签
    tags_found = TAG_PATTERN.findall(text)

    if not tags_found:
        return None  # 没有标签，视为合法

    current_open_tag = None

    for tag in tags_found:
        is_closing = tag.startswith('</')
        # 提取标签的核心名称，例如从 </NE:name> 提取出 NE:name
        tag_name = tag[2:-1] if is_closing else tag[1:-1]

        if not is_closing:
            # 遇到左标签
            if current_open_tag is not None:
                # 嵌套错误
                return f"Nested error: Found {tag} inside <{current_open_tag}>"
            current_open_tag = tag_name
        else:
            # 遇到右标签
            if current_open_tag is None:
                # 孤立的右标签（没有对应的左标签）
                return f"Orphan tag error: Found {tag} without an opening tag"
            if current_open_tag != tag_name:
                # 标签不匹配（交叉嵌套）
                return f"Mismatch error: Expected </{current_open_tag}>, but found {tag}"
            # 成功闭合，清空当前状态
            current_open_tag = None

    # 遍历结束后，如果还有未闭合的标签
    if current_open_tag is not None:
        # 缺失右标签
        return f"Unclosed tag error: <{current_open_tag}> is missing a closing tag"

    return None  # 完全合法


def process_excel_files(folder_path):
    """
    遍历文件夹，处理所有 Excel 文件
    """
    if not os.path.exists(folder_path):
        print("❌ 错误：找不到该文件夹，请检查路径是否正确。")
        return

    # 获取所有 .xlsx 文件 (忽略临时文件 ~$)
    excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') and not f.startswith('~$')]

    if not excel_files:
        print("⚠️ 警告：该文件夹下没有找到 .xlsx 文件。")
        return

    print(f"🔍 共找到 {len(excel_files)} 个 Excel 文件，开始检测...\n")

    total_errors_found = 0

    for file_name in excel_files:
        file_path = os.path.join(folder_path, file_name)
        print(f"正在处理: {file_name} ...", end=" ")

        try:
            # 加载 Excel 文件
            wb = openpyxl.load_workbook(file_path)
            sheet = wb.active  # 默认处理当前活动的工作表

            # E列是第5列，AA列是第27列
            col_E_idx = 5
            col_AA_idx = 27

            # 设置 AA 列的列名
            sheet.cell(row=1, column=col_AA_idx).value = "Source tag error"

            error_count_in_file = 0

            # 从第2行开始遍历到最后一行
            for row in range(2, sheet.max_row + 1):
                cell_e_value = sheet.cell(row=row, column=col_E_idx).value

                # 校验标签
                error_msg = validate_tags(cell_e_value)

                # 将结果写入 AA 列
                cell_aa = sheet.cell(row=row, column=col_AA_idx)
                if error_msg:
                    cell_aa.value = error_msg
                    error_count_in_file += 1
                else:
                    cell_aa.value = ""  # 如果合法，清空可能存在的旧数据

            # 保存文件
            wb.save(file_path)
            total_errors_found += error_count_in_file
            print(f"✅ 完成! 发现 {error_count_in_file} 处错误。")

        except PermissionError:
            print(f"\n❌ 失败: 文件 {file_name} 正在被其他程序占用（可能是你用 Excel 打开了它）。请关闭后重试！")
        except Exception as e:
            print(f"\n❌ 失败: 处理 {file_name} 时发生未知错误: {e}")

    print(f"\n🎉 全部处理完毕！所有文件中总共发现了 {total_errors_found} 处标签错误。")


if __name__ == "__main__":
    print("=" * 50)
    print("📊 数据分析师工具：Excel 文本标签合法性检测")
    print("=" * 50)
    # 提示用户输入路径
    user_folder = input("📂 请输入包含 Excel 文件的文件夹路径 (例如 D:\\Data\\Files): ")
    # 去除路径两端可能带有的引号
    user_folder = user_folder.strip('"').strip("'")

    process_excel_files(user_folder)
