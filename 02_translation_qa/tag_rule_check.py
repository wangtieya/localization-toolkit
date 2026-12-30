import os
import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


# ==========================================
# 质检与修复规则引擎 (Rule Engine)
# ==========================================

def check_linebreak(text):
    if pd.isna(text): return ""
    return "Yes" if '\n' in str(text) or '\r' in str(text) else ""


def check_space_issue(text):
    if pd.isna(text): return ""
    return "Yes" if '  ' in str(text) else ""


def check_tag_space(text):
    if pd.isna(text): return ""
    text = str(text)
    matches = re.finditer(r'<(NE|NE:name|PName)>(.*?)</\1>', text)
    for m in matches:
        inner = m.group(2)
        if len(inner) < 3:
            return "Yes"
        if not inner.startswith(' ') or inner.startswith('  '):
            return "Yes"
        if not inner.endswith(' ') or inner.endswith('  '):
            return "Yes"
    return ""


# 【已恢复】检查标签格式（白名单、成对、闭合、无嵌套）
def check_tag_format(text):
    if pd.isna(text): return ""
    text = str(text)
    allowed_tags = {'<NE>', '</NE>', '<NE:name>', '</NE:name>', '<PName>', '</PName>'}
    tags = re.findall(r'<[^>]+>', text)

    stack = []
    for tag in tags:
        if tag not in allowed_tags:
            return "Yes"

        if not tag.startswith('</'):
            if len(stack) > 0:  # 不允许嵌套
                return "Yes"
            stack.append(tag)
        else:
            if not stack:  # 没有开始标签就出现了结束标签
                return "Yes"
            top = stack.pop()
            expected_closing = top.replace('<', '</')
            if tag != expected_closing:  # 标签不匹配
                return "Yes"

    if stack:  # 还有未闭合的标签
        return "Yes"
    return ""


def check_onlinemeeting_issue(b_val, text):
    if pd.isna(b_val) or pd.isna(text): return ""
    b_val, text = str(b_val), str(text)
    match = re.search(r'^[^_]+_[^_]+_([^-]+)-', b_val)
    if match and match.group(1) == 'onlinemeeting':
        tags = re.findall(r'<[^>]+>', text)
        for tag in tags:
            if tag not in ['<PName>', '</PName>']:
                return "Yes"
    return ""


def check_punctuation_issue(text):
    if pd.isna(text): return ""
    text = str(text)
    matches = re.finditer(r'<(NE|NE:name|PName)>(.*?)</\1>', text)
    for m in matches:
        inner = m.group(2)
        inner_stripped = inner.strip()

        if not inner_stripped:
            continue

        first_char = inner_stripped[0]
        last_char = inner_stripped[-1]

        if not first_char.isalnum() or not last_char.isalnum():
            return "Yes"
    return ""


def check_punct_space_issue(text):
    if pd.isna(text): return ""
    if re.search(r' +[,.]', str(text)):
        return "Yes"
    return ""


def fix_text(original_text):
    if pd.isna(original_text): return ""
    text = str(original_text)

    # 1. 删除换行
    text = text.replace('\n', '').replace('\r', '')

    # 2. 修复标签内的空格
    def replacer(match):
        tag = match.group(1)
        inner = match.group(2)
        return f"<{tag}> {inner.strip()} </{tag}>"

    text = re.sub(r'<(NE|NE:name|PName)>(.*?)</\1>', replacer, text)

    # 3. 删除逗号和句号前的所有空格
    text = re.sub(r' +([,.])', r'\1', text)

    # 4. 替换连续空格
    text = re.sub(r' {2,}', ' ', text)

    if text != str(original_text):
        return text
    else:
        return ""


# ==========================================
# 主程序 (第二轮独立质检)
# ==========================================

def process_second_pass_qa():
    print("=" * 90)
    print(" 🔍 第二轮独立质检工具 (仅处理 A-D 列，含 Tag Format 恢复)")
    print("=" * 90)

    folder_path = input("请输入包含待检查 Excel 文件的文件夹路径: ").strip()

    if not os.path.exists(folder_path):
        print("\n❌ 错误: 找不到该文件夹，请检查路径是否正确！")
        return

    output_dir = os.path.join(folder_path, "Rechecked_Output")
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    # 获取所有 Excel 文件
    excel_files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$')]

    if not excel_files:
        print("\n⚠️ 该文件夹下没有找到 Excel 文件。")
        return

    print("\n开始进行第二轮质检，请稍候...\n")
    print(f"{'文件名':<35} | {'处理状态'}")
    print("-" * 60)

    # 定义需要上色的表头列表
    source_headers_to_color = [
        'Source linebreak check', 'Source space issue', 'Source tag space issue',
        'Source punctuation with space issue', 'Source tag format issue',
        'Source onlinemeeting tag issue', 'Source punctuation issue', 'fixed source'
    ]

    target_headers_to_color = [
        'Target linebreak check', 'Target space issue', 'Target tag space issue',
        'Target punctuation with space issue', 'Target tag format issue',
        'Target onlinemeeting tag issue', 'Target punctuation issue', 'fixed Target'
    ]

    for file in excel_files:
        file_path = os.path.join(folder_path, file)

        try:
            # 读取前4列 (A, B, C, D)
            df = pd.read_excel(file_path, usecols=[0, 1, 2, 3], header=None)

            # 确保有4列，不足则补齐
            for col_idx in range(4):
                if col_idx not in df.columns: df[col_idx] = None

            new_cols = {
                # Source 列
                'Source linebreak check': [],
                'Source space issue': [],
                'Source tag space issue': [],
                'Source punctuation with space issue': [],
                'Source tag format issue': [],  # 恢复的列
                'Source onlinemeeting tag issue': [],
                'Source punctuation issue': [],
                'fixed source': [],

                # Target 列
                'Target linebreak check': [],
                'Target space issue': [],
                'Target tag space issue': [],
                'Target punctuation with space issue': [],
                'Target tag format issue': [],  # 恢复的列
                'Target onlinemeeting tag issue': [],
                'Target punctuation issue': [],
                'fixed Target': []
            }

            for idx in range(len(df)):
                if idx == 0:
                    # 第一行是表头
                    for k in new_cols.keys(): new_cols[k].append(k)
                else:
                    val_b = str(df.iloc[idx, 1]).strip() if pd.notna(df.iloc[idx, 1]) else ""
                    c_val = df.iloc[idx, 2] if pd.notna(df.iloc[idx, 2]) else ""
                    d_val = df.iloc[idx, 3] if pd.notna(df.iloc[idx, 3]) else ""

                    # Source (C列) 质检
                    new_cols['Source linebreak check'].append(check_linebreak(c_val))
                    new_cols['Source space issue'].append(check_space_issue(c_val))
                    new_cols['Source tag space issue'].append(check_tag_space(c_val))
                    new_cols['Source punctuation with space issue'].append(check_punct_space_issue(c_val))
                    new_cols['Source tag format issue'].append(check_tag_format(c_val))  # 恢复的逻辑
                    new_cols['Source onlinemeeting tag issue'].append(check_onlinemeeting_issue(val_b, c_val))
                    new_cols['Source punctuation issue'].append(check_punctuation_issue(c_val))
                    new_cols['fixed source'].append(fix_text(c_val))

                    # Target (D列) 质检
                    new_cols['Target linebreak check'].append(check_linebreak(d_val))
                    new_cols['Target space issue'].append(check_space_issue(d_val))
                    new_cols['Target tag space issue'].append(check_tag_space(d_val))
                    new_cols['Target punctuation with space issue'].append(check_punct_space_issue(d_val))
                    new_cols['Target tag format issue'].append(check_tag_format(d_val))  # 恢复的逻辑
                    new_cols['Target onlinemeeting tag issue'].append(check_onlinemeeting_issue(val_b, d_val))
                    new_cols['Target punctuation issue'].append(check_punctuation_issue(d_val))
                    new_cols['fixed Target'].append(fix_text(d_val))

            # 将新列拼接到原数据后面
            col_idx = 4
            for k in new_cols.keys():
                df[col_idx] = new_cols[k]
                col_idx += 1

            output_file_path = os.path.join(output_dir, file)

            # 保存基础 Excel 文件
            df.to_excel(output_file_path, index=False, header=False)

            # 利用 openpyxl 重新打开文件，进行表头颜色渲染
            wb = load_workbook(output_file_path)
            ws = wb.active

            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            green_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")

            for cell in ws[1]:
                if cell.value in source_headers_to_color:
                    cell.fill = yellow_fill
                elif cell.value in target_headers_to_color:
                    cell.fill = green_fill

            wb.save(output_file_path)

            print(f"{file[:35]:<35} | ✅ 质检完成并已上色")

        except Exception as e:
            print(f"{file[:35]:<35} | ⚠️ 报错: {str(e)}")

    print("-" * 60)
    print(f"\n🎉 所有文件第二轮质检完毕！")
    print(f"📂 结果已保存在: {output_dir}")


if __name__ == "__main__":
    process_second_pass_qa()
