import os
import re
import warnings
from openpyxl import load_workbook

warnings.filterwarnings('ignore')


def extract_tags_from_text(text):
    """
    从文本中提取tag包裹的内容
    支持两种tag格式：
    1. <NE>content</NE>
    2. <NE:name>content</NE:name>
    """
    if not isinstance(text, str):
        return ""

    # 正则表达式匹配两种tag格式
    pattern = r'<NE[^>]*>.*?</NE[^>]*>'

    tags = re.findall(pattern, text, re.DOTALL)

    # 用换行符连接所有找到的tag
    return "\n".join(tags) if tags else ""


def fix_tag_spacing_advanced(text):
    """
    修正tag周围的空格：
    1. 每个tag的尖括号和普通文本之间需要有一个空格
    2. tag和标点符号之间不能有空格
    3. tag在句首或句尾时，不需要首尾空格
    """
    if not isinstance(text, str):
        return text

    # 定义标点符号（中文和英文）
    punctuation = r'，。、；：！？,.;:!?"\'（）「」『』《》'

    # 找到所有tag
    pattern = r'<NE[^>]*>.*?</NE[^>]*>'
    tags = re.findall(pattern, text, re.DOTALL)

    if not tags:
        return text

    # 从后往前处理，这样索引不会因为修改而改变
    result = text
    tag_matches = list(re.finditer(pattern, text, re.DOTALL))

    # 从后往前处理每个tag
    for match in reversed(tag_matches):
        start = match.start()
        end = match.end()
        tag = result[start:end]

        # 检查tag前面的字符
        if start > 0:
            # 查找tag前面的非空格字符
            i = start - 1
            while i >= 0 and result[i] == ' ':
                i -= 1

            if i >= 0:
                prev_char = result[i]
                # 如果前面是非标点字符，确保有一个空格
                if prev_char not in punctuation:
                    # 检查tag前面是否有空格
                    if start - i > 1:  # 已经有空格
                        pass  # 保持原样
                    else:  # 没有空格，需要添加
                        result = result[:start] + ' ' + result[start:]
                        end += 1  # 更新end位置
                else:  # 前面是标点符号
                    # 删除tag和标点之间的所有空格
                    if start - i > 1:  # 有空格
                        result = result[:i + 1] + result[start:]
                        end -= (start - i - 1)
                        start = i + 1
            else:
                # tag在文本开头
                pass

        # 检查tag后面的字符
        if end < len(result):
            # 查找tag后面的非空格字符
            i = end
            while i < len(result) and result[i] == ' ':
                i += 1

            if i < len(result):
                next_char = result[i]
                # 如果后面是标点符号，确保没有空格
                if next_char in punctuation:
                    # 删除tag和标点之间的所有空格
                    if i > end:  # 有空格
                        result = result[:end] + result[i:]
                else:  # 后面不是标点
                    # 确保有一个空格
                    if i == end:  # 没有空格，需要添加
                        result = result[:end] + ' ' + result[end:]
                    else:  # 有空格，保持原样
                        pass
            else:
                # tag在文本末尾
                pass

    return result


def test_fix_tag_spacing():
    """测试函数"""
    test_cases = [
        # (原始文本, 期望结果)
        ("我就获得了数百甚至数千美元的 <NE> 现金返还 </NE> ，直接打入我的 <NE> 银行账户 </NE> 。",
         "我就获得了数百甚至数千美元的 <NE> 现金返还 </NE>，直接打入我的 <NE> 银行账户 </NE>。"),

        ("在<NE> AmEx 优惠 </NE> 本质上是一项在零售之前是。还是有空格 应该没有空格",
         "在 <NE> AmEx 优惠 </NE> 本质上是一项在零售之前是。还是有空格 应该没有空格"),

        ("包括 <NE> 外科医生 </NE>、<NE> 放射科医生 </NE>、<NE> 病理学家 </NE>、<NE> 内科肿瘤医生及放射肿瘤医生 </NE>。",
         "包括 <NE> 外科医生 </NE>、<NE> 放射科医生 </NE>、<NE> 病理学家 </NE>、<NE> 内科肿瘤医生及放射肿瘤医生 </NE>。"),

        ("直接打入我的 <NE> 银行账户 </NE>。",
         "直接打入我的 <NE> 银行账户 </NE>。"),

        ("这些年来，<NE> AmEx </NE> 为新客户提供",
         "这些年来，<NE> AmEx </NE> 为新客户提供"),

        ("<NE> AmEx Platinum Edge 信用卡 </NE> 还附带其他一些福利。",
         "<NE> AmEx Platinum Edge 信用卡 </NE> 还附带其他一些福利。"),

        (
        "So over the past several years, I've spent hundreds of hours trying to figure out how to maximise the value that I'm getting out of all of my <NE> credit cards </NE> to the point where I can pretty much travel anywhere around the world using points.",
        "So over the past several years, I've spent hundreds of hours trying to figure out how to maximise the value that I'm getting out of all of my <NE> credit cards </NE> to the point where I can pretty much travel anywhere around the world using points."),

        (
        "Not only that, but I've been able to get reimbursed hundreds if not thousands of dollars <NE> cash back </NE> straight into my <NE> bank account </NE> simply for using my <NE> credit card </NE> for my everyday expenses.",
        "Not only that, but I've been able to get reimbursed hundreds if not thousands of dollars <NE> cash back </NE> straight into my <NE> bank account </NE> simply for using my <NE> credit card </NE> for my everyday expenses."),
    ]

    print("测试tag空格修正:")
    for i, (original, expected) in enumerate(test_cases, 1):
        result = fix_tag_spacing_advanced(original)
        print(f"\n测试 {i}:")
        print(f"原始: '{original}'")
        print(f"结果: '{result}'")
        print(f"期望: '{expected}'")
        print(f"匹配: {result == expected}")
        if result != expected:
            print("注意: 结果不匹配!")
            # 显示差异
            for j in range(min(len(result), len(expected))):
                if result[j] != expected[j]:
                    print(f"位置 {j}: 结果='{result[j]}', 期望='{expected[j]}'")
                    break


def process_excel_file(file_path):
    """
    处理单个Excel文件
    """
    try:
        print(f"\n正在处理文件: {os.path.basename(file_path)}")

        # 使用openpyxl加载工作簿
        wb = load_workbook(file_path)
        ws = wb.active

        # 获取最大行数
        max_row = ws.max_row

        # 处理每一行
        changes_count = 0
        for row in range(1, max_row + 1):
            # 处理B列
            b_cell = ws.cell(row=row, column=2)  # B列是第2列
            b_value = b_cell.value

            if b_value and isinstance(b_value, str):
                # 提取tag到E列
                e_tags = extract_tags_from_text(b_value)
                if e_tags:
                    ws.cell(row=row, column=5, value=e_tags)  # E列是第5列

                # 修正tag周围的空格
                fixed_b = fix_tag_spacing_advanced(b_value)
                if fixed_b != b_value:
                    ws.cell(row=row, column=2, value=fixed_b)
                    changes_count += 1

            # 处理C列
            c_cell = ws.cell(row=row, column=3)  # C列是第3列
            c_value = c_cell.value

            if c_value and isinstance(c_value, str):
                # 提取tag到F列
                f_tags = extract_tags_from_text(c_value)
                if f_tags:
                    ws.cell(row=row, column=6, value=f_tags)  # F列是第6列

                # 修正tag周围的空格
                fixed_c = fix_tag_spacing_advanced(c_value)
                if fixed_c != c_value:
                    ws.cell(row=row, column=3, value=fixed_c)
                    changes_count += 1

        # 保存修改
        wb.save(file_path)
        print(f"✓ 文件 {os.path.basename(file_path)} 处理完成")
        print(f"   进行了 {changes_count} 处空格修正")
        return True

    except Exception as e:
        print(f"✗ 处理文件 {os.path.basename(file_path)} 时出错: {str(e)}")
        return False


def main():
    """
    主函数：处理指定文件夹下的所有Excel文件
    """
    print("=== Excel Tag 检查工具 ===")
    print("功能：")
    print("1. 从B列和C列提取tag内容到E列和F列")
    print("2. 修正tag周围的空格")
    print("   - tag与普通文本之间：有一个空格")
    print("   - tag与标点符号之间：没有空格")
    print("   - tag在句首/句尾：不需要首尾空格")
    print()

    # 测试修正函数
    test = input("是否先运行测试? (y/n, 默认: y): ").strip().lower()
    if test != 'n':
        test_fix_tag_spacing()

    # 获取用户输入的文件夹路径
    folder_path = input("\n请输入包含Excel文件的文件夹路径: ").strip()

    # 验证路径是否存在
    if not os.path.exists(folder_path):
        print(f"错误: 路径 '{folder_path}' 不存在!")
        return

    # 获取所有Excel文件
    excel_files = []
    for file in os.listdir(folder_path):
        if file.lower().endswith(('.xlsx', '.xls', '.xlsm')):
            excel_files.append(os.path.join(folder_path, file))

    if not excel_files:
        print("错误: 该文件夹中没有找到Excel文件!")
        return

    print(f"\n找到 {len(excel_files)} 个Excel文件:")
    for i, file in enumerate(excel_files, 1):
        print(f"  {i}. {os.path.basename(file)}")

    # 询问是否要备份原始文件
    backup = input("\n是否要备份原始文件? (y/n, 默认: y): ").strip().lower()
    if backup != 'n':
        import shutil
        import time
        backup_dir = os.path.join(folder_path, f"backup_{int(time.time())}")
        os.makedirs(backup_dir, exist_ok=True)
        print(f"备份文件夹: {backup_dir}")

        for file_path in excel_files:
            backup_path = os.path.join(backup_dir, os.path.basename(file_path))
            shutil.copy2(file_path, backup_path)
        print("✓ 文件备份完成")

    # 处理每个文件
    print("\n开始处理文件...")
    success_count = 0
    for file_path in excel_files:
        if process_excel_file(file_path):
            success_count += 1

    print(f"\n=== 处理完成 ===")
    print(f"成功处理: {success_count}/{len(excel_files)} 个文件")

    # 显示处理示例
    print("\n处理示例:")
    print("原始: '我就获得了数百甚至数千美元的 <NE> 现金返还 </NE> ，直接打入我的 <NE> 银行账户 </NE> 。'")
    print("修正: '我就获得了数百甚至数千美元的 <NE> 现金返还 </NE>，直接打入我的 <NE> 银行账户 </NE>。'")
    print("\n原始: '在<NE> AmEx 优惠 </NE> 本质上是一项在零售之前是。还是有空格 应该没有空格'")
    print("修正: '在 <NE> AmEx 优惠 </NE> 本质上是一项在零售之前是。还是有空格 应该没有空格'")
    print(
        "\n原始: '包括 <NE> 外科医生 </NE>、<NE> 放射科医生 </NE>、<NE> 病理学家 </NE>、<NE> 内科肿瘤医生及放射肿瘤医生 </NE>。'")
    print(
        "修正: '包括 <NE> 外科医生 </NE>、<NE> 放射科医生 </NE>、<NE> 病理学家 </NE>、<NE> 内科肿瘤医生及放射肿瘤医生 </NE>。'")


if __name__ == "__main__":
    main()
