import os
import openpyxl
from openpyxl.styles import Font, Border, PatternFill, Alignment

# 国家代码映射表
COUNTRY_MAP = {
    "ar_sa": "SAU", "bg_bg": "BGR", "cs_cz": "CZE", "da_dk": "DNK",
    "de_de": "DEU", "el_gr": "GRC", "es_es": "ESP", "et_ee": "EST",
    "fi_fi": "FIN", "fr_fr": "FRA", "he_il": "ISR", "hi_in": "IND",
    "hr_hr": "HRV", "hu_hu": "HUN", "id_id": "IDN", "it_it": "ITA",
    "ja_jp": "JPN", "ko_kr": "KOR", "lt_lt": "LTU", "lv_lv": "LVA",
    "nb_no": "NOR", "nl_nl": "NLD", "pl_pl": "POL", "pt_br": "BRA",
    "pt_pt": "PRT", "ro_ro": "ROM", "ru_ru": "RUS", "sk_sk": "SVK",
    "sl_si": "SVN", "sr_latn_rs": "SRB", "sv_se": "SWE", "th_th": "THA",
    "tr_tr": "TUR", "uk_ua": "UKR", "vi_vn": "VNM", "zh_cn": "CHN", "zh_tw": "TWN"
}

def read_ab_columns(filepath):
    """读取A、B列所有行，返回[(A值, B值), ...]"""
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active
    data = []
    for row in ws.iter_rows(min_row=1, max_col=2, values_only=True):
        a = row[0] if len(row) > 0 else None
        b = row[1] if len(row) > 1 else None
        data.append((a, b))
    wb.close()
    return data

def check_all_files(file_list, folder):
    """以第一个文件为基准，检查所有文件A、B列是否一致，返回报告字符串"""
    if not file_list:
        return "未找到Excel文件。"
    base_file = file_list[0]
    base_data = read_ab_columns(os.path.join(folder, base_file))
    lines = [f"基准文件：{base_file}（共{len(base_data)}行）\n"]
    has_diff = False
    for fname in file_list[1:]:
        compare_data = read_ab_columns(os.path.join(folder, fname))
        diffs = []
        max_rows = max(len(base_data), len(compare_data))
        for i in range(max_rows):
            bv = base_data[i] if i < len(base_data) else (None, None)
            cv = compare_data[i] if i < len(compare_data) else (None, None)
            if bv != cv:
                diffs.append(f"    第{i+1}行 基准(A={bv[0]}, B={bv[1]}) → {fname}(A={cv[0]}, B={cv[1]})")
        if diffs:
            has_diff = True
            lines.append(f"❌ {fname} 存在差异：")
            lines.extend(diffs)
        else:
            lines.append(f"✅ {fname} 与基准完全一致。")
    if not has_diff:
        lines.insert(0, "检查结果：所有文件A、B列内容完全一致。")
    else:
        lines.insert(0, "检查结果：存在不一致的文件，详见下方差异明细。")
    return "\n".join(lines)

def process_excel(filepath, new_filepath, filename):
    """
    处理单个Excel：修改内容、调整列、设置样式、验证D/E/F列内容并标黄
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    # 1. 修改D列标题
    ws.cell(row=1, column=4).value = "Translated Term"

    # 2. J列有值 → D列
    for row in range(2, ws.max_row + 1):
        j_val = ws.cell(row=row, column=10).value
        if j_val is not None and j_val != '':
            ws.cell(row=row, column=4).value = j_val

    # 3. L列有值 → E列
    for row in range(2, ws.max_row + 1):
        l_val = ws.cell(row=row, column=12).value
        if l_val is not None and l_val != '':
            ws.cell(row=row, column=5).value = l_val

    # 4. 删除列：M(13), L(12), K(11), J(10), I(9), B(2)
    for col_idx in sorted([13, 12, 11, 10, 9, 2], reverse=True):
        ws.delete_cols(col_idx)

    # 5. 找到 Product/Technology 列，在其后插入 Usage of country/reigon
    product_col = None
    for cell in ws[1]:
        if cell.value == "Product/Technology":
            product_col = cell.column
            break
    if product_col is None:
        print(f"⚠️ 警告：{filename} 中未找到 'Product/Technology' 列，跳过添加国家列。")
    else:
        ws.insert_cols(product_col + 1)
        new_col = product_col + 1
        ws.cell(row=1, column=new_col).value = "Usage of country/reigon"
        # 提取国家代码（取文件名第一个下划线之前）
        try:
            base_name = filename.rsplit('.', 1)[0]
            code_part = base_name.split('_', 1)[0]
            code_key = code_part.lower().replace('-', '_')
        except:
            code_key = ""
        country_code = COUNTRY_MAP.get(code_key, "")
        if not country_code:
            print(f"⚠️ 未找到 '{code_key}' 对应的国家代码，Usage of country/reigon 将留空。")
        # 填充（仅A列非空时）
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value not in (None, ''):
                ws.cell(row=row, column=new_col).value = country_code

    # 6. 所有行高15
    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].height = 15

    # 7. 统一样式：无边框、无填充、左对齐、Calibri字体，首行加粗
    no_border = Border()
    no_fill = PatternFill(fill_type=None)
    left_align = Alignment(horizontal='left')
    font_normal = Font(name='Calibri')
    font_bold = Font(name='Calibri', bold=True)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            cell.border = no_border
            cell.fill = no_fill
            cell.alignment = left_align
            cell.font = font_bold if cell.row == 1 else font_normal

    # 8. 验证 D(4), E(5), F(6) 列内容（列名除外），不在允许值则标黄
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    d_valid = {'Masculine', 'Feminine', 'Neuter', 'NotSelected'}
    e_valid = {'ProperNoun', 'Noun', 'Adjective', 'Verb'}
    f_valid = {'Singular', 'Mass', 'Plural', 'NotSelected'}
    for row in range(2, ws.max_row + 1):
        for col_idx, valid_set in [(4, d_valid), (5, e_valid), (6, f_valid)]:
            cell = ws.cell(row=row, column=col_idx)
            val = cell.value
            if val is not None and str(val).strip() != '':
                if str(val).strip() not in valid_set:
                    cell.fill = yellow_fill

    wb.save(new_filepath)
    print(f"✅ 已处理并保存：{new_filepath}")

def main():
    folder = input("请输入文件夹路径：").strip()
    if not os.path.isdir(folder):
        print("路径不存在。")
        return

    all_files = [f for f in os.listdir(folder) if f.endswith('.xlsx')]
    if not all_files:
        print("未找到Excel文件。")
        return

    # 检查A、B列一致性
    print("正在检查所有文件的A、B列…")
    report = check_all_files(all_files, folder)
    with open(os.path.join(folder, "check_result.txt"), 'w', encoding='utf-8') as f:
        f.write(report)
    print(f"检查报告已保存至 check_result.txt")

    # 逐个处理
    for fname in all_files:
        base, ext = os.path.splitext(fname)
        if '_' in base:
            new_base = base.split('_', 1)[0]          # 仅保留第一个_之前
            if new_base == "sr-Latn-RS":
                new_base = "sr-Latn-CS"
            new_fname = new_base + ext
        else:
            new_fname = fname
        process_excel(
            os.path.join(folder, fname),
            os.path.join(folder, new_fname),
            fname
        )

    print("\n全部处理完成。原文件已保留，新文件已生成。")

if __name__ == "__main__":
    main()