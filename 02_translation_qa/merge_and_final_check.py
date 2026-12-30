import os
import pandas as pd
from collections import Counter
import re


# ==========================================
# 质检与修复规则引擎 (Rule Engine)
# ==========================================

def check_linebreak(text):
    if pd.isna(text): return ""
    return "Yes" if '\n' in str(text) or '\r' in str(text) else ""


def check_space_issue(text):
    if pd.isna(text): return ""
    return "Yes" if '  ' in str(text) else ""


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
            if len(stack) > 0:
                return "Yes"
            stack.append(tag)
        else:
            if not stack:
                return "Yes"
            top = stack.pop()
            expected_closing = top.replace('<', '</')
            if tag != expected_closing:
                return "Yes"

    if stack:
        return "Yes"
    return ""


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


# 【新增】标点符号边缘检测
def check_punctuation_issue(text):
    if pd.isna(text): return ""
    text = str(text)
    matches = re.finditer(r'<(NE|NE:name|PName)>(.*?)</\1>', text)
    for m in matches:
        inner = m.group(2)
        inner_stripped = inner.strip()

        if not inner_stripped:
            continue  # 如果里面全是空格或为空，跳过标点检查

        # 提取去空格后的第一个字符和最后一个字符
        first_char = inner_stripped[0]
        last_char = inner_stripped[-1]

        # isalnum() 判断是否为字母或数字。如果首尾不是字母/数字，说明是标点符号
        if not first_char.isalnum() or not last_char.isalnum():
            return "Yes"
    return ""


# 【修改】智能修复逻辑 (仅当发生改变时才输出)
def fix_text(original_text):
    if pd.isna(original_text): return ""
    text = str(original_text)

    # 1. 删除换行
    text = text.replace('\n', '').replace('\r', '')

    # 2. 修复标签内的空格 (保证前后有且只有一个空格)
    def replacer(match):
        tag = match.group(1)
        inner = match.group(2)
        return f"<{tag}> {inner.strip()} </{tag}>"

    text = re.sub(r'<(NE|NE:name|PName)>(.*?)</\1>', replacer, text)

    # 3. 将连续两个或以上空格替换为一个空格
    text = re.sub(r' {2,}', ' ', text)

    # 核心判断：如果经过上述3步处理后，文本发生了变化，说明执行了修复，输出修复结果
    # 如果文本没有变化，说明原本就是合规的，输出空字符串
    if text != str(original_text):
        return text
    else:
        return ""


# ==========================================
# 主程序
# ==========================================

def process_excel_pipeline():
    print("=" * 95)
    print(" 📊 Excel 数据全自动处理管家 (合并 + 14维深度质检与智能修复)")
    print("=" * 95)

    root_path = input("请输入总文件夹路径 (例如: D:\\Data\\Project): ").strip()

    original_dir = os.path.join(root_path, "Original Source")
    checked_dir = os.path.join(root_path, "Checked data")
    output_dir = os.path.join(root_path, "Merged Output")

    if not os.path.exists(original_dir) or not os.path.exists(checked_dir):
        print("\n❌ 错误: 找不到 'Original Source' 或 'Checked data' 文件夹！")
        return
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    checked_files_map = {}
    for dirpath, _, filenames in os.walk(checked_dir):
        for file in filenames:
            if file.startswith('~$') or not file.endswith(('.xlsx', '.xls')): continue
            if file not in checked_files_map: checked_files_map[file] = []
            checked_files_map[file].append(os.path.join(dirpath, file))

    original_files = [f for f in os.listdir(original_dir) if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$')]

    if not original_files:
        print("\n⚠️ 'Original Source' 文件夹为空。")
        return

    print("\n开始处理数据，请稍候...\n")
    print(f"{'文件名':<24} | {'ID一致性校验':<12} | {'合并与质检状态'}")
    print("-" * 95)

    all_passed = True

    for orig_file in original_files:
        orig_path = os.path.join(original_dir, orig_file)

        try:
            df_orig = pd.read_excel(orig_path, header=None)
            for col_idx in range(4):
                if col_idx not in df_orig.columns: df_orig[col_idx] = None

            orig_data_list = []
            for idx in range(1, len(df_orig)):
                val = df_orig.iloc[idx, 1]
                if pd.notna(val): orig_data_list.append(str(val).strip())
            orig_count = len(orig_data_list)

            sub_files_paths = checked_files_map.get(orig_file, [])
            if not sub_files_paths:
                print(f"{orig_file[:22]:<24} | {'❌ 失败':<12} | 未找到子文件，跳过")
                all_passed = False
                continue

            chk_data_list = []
            merge_dict = {}

            for sub_path in sub_files_paths:
                try:
                    df_chk = pd.read_excel(sub_path, usecols="C,M,P", header=None)
                    has_mp = True
                except ValueError:
                    df_chk = pd.read_excel(sub_path, usecols="C", header=None)
                    has_mp = False

                for idx in range(len(df_chk)):
                    val_c_raw = df_chk.iloc[idx, 0]
                    if pd.isna(val_c_raw): continue
                    val_c = str(val_c_raw).strip()

                    if idx > 0: chk_data_list.append(val_c)

                    val_m = df_chk.iloc[idx, 1] if has_mp and df_chk.shape[1] > 1 and pd.notna(
                        df_chk.iloc[idx, 1]) else ""
                    val_p = df_chk.iloc[idx, 2] if has_mp and df_chk.shape[1] > 2 and pd.notna(
                        df_chk.iloc[idx, 2]) else ""
                    merge_dict[val_c] = {'M': val_m, 'P': val_p}

            chk_count = len(chk_data_list)
            is_valid = (orig_count == chk_count) and (Counter(orig_data_list) == Counter(chk_data_list))

            if not is_valid:
                all_passed = False
                print(f"{orig_file[:22]:<24} | {'❌ 不一致':<12} | ID数量或内容不匹配，拒绝合并")
                continue

            # --- 4. 执行合并与深度质检 (14列) ---
            new_cols = {
                'Source linebreak check': [], 'Source space issue': [], 'Source tag space issue': [],
                'Source tag format issue': [], 'Source onlinemeeting tag issue': [], 'Source punctuation issue': [],
                'fixed source': [],
                'Target linebreak check': [], 'Target space issue': [], 'Target tag space issue': [],
                'Target tag format issue': [], 'Target onlinemeeting tag issue': [], 'Target punctuation issue': [],
                'fixed Target': []
            }

            col_c_data, col_d_data = [], []

            for idx in range(len(df_orig)):
                if idx == 0:
                    col_c_data.append(df_orig.iloc[0, 2] if pd.notna(df_orig.iloc[0, 2]) else "C列")
                    col_d_data.append(df_orig.iloc[0, 3] if pd.notna(df_orig.iloc[0, 3]) else "D列")
                    for k in new_cols.keys(): new_cols[k].append(k)
                else:
                    val_b = str(df_orig.iloc[idx, 1]).strip() if pd.notna(df_orig.iloc[idx, 1]) else ""

                    c_val = merge_dict.get(val_b, {}).get('M', "") if val_b else ""
                    d_val = merge_dict.get(val_b, {}).get('P', "") if val_b else ""

                    col_c_data.append(c_val)
                    col_d_data.append(d_val)

                    # Source (C列) 质检与修复
                    new_cols['Source linebreak check'].append(check_linebreak(c_val))
                    new_cols['Source space issue'].append(check_space_issue(c_val))
                    new_cols['Source tag format issue'].append(check_tag_format(c_val))
                    new_cols['Source tag space issue'].append(check_tag_space(c_val))
                    new_cols['Source onlinemeeting tag issue'].append(check_onlinemeeting_issue(val_b, c_val))
                    new_cols['Source punctuation issue'].append(check_punctuation_issue(c_val))
                    new_cols['fixed source'].append(fix_text(c_val))

                    # Target (D列) 质检与修复
                    new_cols['Target linebreak check'].append(check_linebreak(d_val))
                    new_cols['Target space issue'].append(check_space_issue(d_val))
                    new_cols['Target tag format issue'].append(check_tag_format(d_val))
                    new_cols['Target tag space issue'].append(check_tag_space(d_val))
                    new_cols['Target onlinemeeting tag issue'].append(check_onlinemeeting_issue(val_b, d_val))
                    new_cols['Target punctuation issue'].append(check_punctuation_issue(d_val))
                    new_cols['fixed Target'].append(fix_text(d_val))

            df_orig[2] = col_c_data
            df_orig[3] = col_d_data

            df_final = df_orig.iloc[:, 0:4].copy()

            col_idx = 4
            for k in new_cols.keys():
                df_final[col_idx] = new_cols[k]
                col_idx += 1

            output_file_path = os.path.join(output_dir, orig_file)
            df_final.to_excel(output_file_path, index=False, header=False)

            print(f"{orig_file[:22]:<24} | {'✅ 通过':<12} | 💾 已合并并生成 14 列质检报告")

        except Exception as e:
            all_passed = False
            print(f"{orig_file[:22]:<24} | {'⚠️ 错误':<12} | 报错: {str(e)}")

    print("-" * 95)
    if all_passed:
        print(f"\n🎉 完美！所有文件处理完毕！")
    else:
        print("\n⚠️ 部分文件存在异常（ID不匹配或读取错误），已跳过这些文件的合并。")
    print(f"📂 请前往此处查看生成的新文件: {output_dir}")


if __name__ == "__main__":
    process_excel_pipeline()
