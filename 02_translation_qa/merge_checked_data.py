import os
import re
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import PatternFill, Alignment

# ==========================================
# 【核心配置】：完全固定的最终表头
# ==========================================
FIXED_HEADERS = [
    "HitID",
    "ID",
    "domain",
    "Original Source",
    "updated Source (Production)",
    "updated Source (QA)",
    "Original Translation",
    "updated Translation (Production)",
    "PM translation post check",
    "AI translation post check",
    "updated Translation (QA)",
    "Error type (Production)",
    "Error type comment  (Production)",
    "updated Source tag (Production)",
    "AI tag post check(Source)",
    "updated Translation tag  (Production)",
    "AI tag post check(Translation)",
    "Error type (QA)",
    "Error type comment  (QA)",
    "updated Source tag  (QA)",
    "updated Translation tag  (QA)",
    "MT or AIPE(Production)",
    "MT TER",
    "AIPE TER",
    "Word Count",
    "Production Resouce name",
    "QAer name",
    "QM feedback"
]

# 预编译正则表达式：专门剔除会导致 Excel 崩溃的非法 XML 控制字符
ILLEGAL_XML_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1F\x7f-\x84\x86-\x9f\ufdd0-\ufddf\ufffe\uffff]')

# ==========================================
# 定义字体：普通字体 vs 仅下划线字体
# ==========================================
NORMAL_FONT = InlineFont()
HIGHLIGHT_FONT = InlineFont(u="single")


def clean_text(text):
    """清洗文本，剔除所有非法隐藏字符"""
    if not text:
        return ""
    return ILLEGAL_XML_CHARS_RE.sub('', str(text))


def get_files_dict(folder_path):
    """获取文件夹内以数字开头且包含.xlsx的文件字典"""
    files_dict = {}
    if not os.path.exists(folder_path):
        return files_dict

    for f in os.listdir(folder_path):
        if not f.startswith('~') and '.xlsx' in f:
            match = re.match(r'^(\d+)_', f)
            if match:
                file_prefix = match.group(1)
                files_dict[file_prefix] = f
    return files_dict


def parse_rich_text_safely(cell):
    """
    【核心格式继承引擎 - 修复整句高亮Bug】
    只抓取 CellRichText（局部富文本）里的特殊格式词汇。
    如果整个单元格只是普通文本，直接返回普通字体，绝不整句加下划线！
    """
    if cell.value is None:
        return []

    blocks = []

    if isinstance(cell.value, CellRichText):
        for el in cell.value:
            if isinstance(el, str):
                text = clean_text(el)
                if text:
                    blocks.append(TextBlock(NORMAL_FONT, text))
            else:
                text = clean_text(el.text)
                if not text:
                    continue

                is_highlighted = False
                if el.font:
                    if el.font.color:
                        rgb = getattr(el.font.color, 'rgb', None)
                        theme = getattr(el.font.color, 'theme', None)
                        if rgb and rgb not in ('00000000', 'FF000000', '000000', 'FFFFFFFF'):
                            is_highlighted = True
                        elif theme is not None and theme not in (0, 1):
                            is_highlighted = True

                    if el.font.b or el.font.u or el.font.i:
                        is_highlighted = True

                blocks.append(TextBlock(HIGHLIGHT_FONT if is_highlighted else NORMAL_FONT, text))
    else:
        text = clean_text(str(cell.value))
        if text:
            blocks.append(TextBlock(NORMAL_FONT, text))

    return blocks


def main():
    print("=" * 65)
    print(" Excel 自动化整合工具 (支持 02/03 缺失，强制固定标准表头)")
    print("=" * 65)

    base_path = input("请输入包含这4个文件夹的【父文件夹】路径 (可直接拖拽):\n").strip().strip('\'"')

    if not os.path.exists(base_path):
        print(f"\n[错误] 找不到路径: {base_path}")
        input("按回车键退出...")
        return

    folder_01 = os.path.join(base_path, "01_Original data")
    folder_02 = os.path.join(base_path, "02_PM checked")
    folder_03 = os.path.join(base_path, "03_AI Checked")
    folder_04 = os.path.join(base_path, "04_To QM")

    # 只有 01_Original data 是必须的
    if not os.path.exists(folder_01):
        print(f"\n[错误] 找不到核心文件夹: 01_Original data")
        input("\n按回车键退出...")
        return

    os.makedirs(folder_04, exist_ok=True)

    dict_01 = get_files_dict(folder_01)
    dict_02 = get_files_dict(folder_02)
    dict_03 = get_files_dict(folder_03)

    # 完全以 01_Original data 里的文件为基准
    base_prefixes = list(dict_01.keys())
    if not base_prefixes:
        print("[提示] 01_Original data 文件夹中没有找到符合条件的文件。")
        input("\n按回车键退出...")
        return

    fills = {
        'yellow': PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid"),
        'green': PatternFill(start_color="92D050", end_color="92D050", fill_type="solid"),
        'blue': PatternFill(start_color="00B0F0", end_color="00B0F0", fill_type="solid"),
        'purple': PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid"),
        'orange': PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    }
    wrap_alignment = Alignment(wrap_text=True, vertical='top')

    for file_prefix in base_prefixes:
        print(f"\n▶ 正在处理前缀为 [{file_prefix}] 的文件组...")

        try:
            # 01 是必须的，直接读取
            wb1 = load_workbook(os.path.join(folder_01, dict_01[file_prefix]))
            ws1 = wb1.active

            # 尝试读取 02，如果没有则设为 None
            wb2, ws2 = None, None
            if file_prefix in dict_02:
                wb2 = load_workbook(os.path.join(folder_02, dict_02[file_prefix]))
                ws2 = wb2.active
            else:
                print(f"  [提示] 缺少 02_PM checked 数据，相关列将留空。")

            # 尝试读取 03，如果没有则设为 None
            wb3, ws3 = None, None
            if file_prefix in dict_03:
                wb3 = load_workbook(os.path.join(folder_03, dict_03[file_prefix]))
                ws3 = wb3.active
            else:
                print(f"  [提示] 缺少 03_AI Checked 数据，相关列将留空。")

        except Exception as e:
            print(f"  [错误] 读取文件失败: {e}")
            continue

        # ==========================================
        # 步骤 A1: 解析 02_PM checked (如果存在)
        # ==========================================
        pm_errors = {}
        if ws2 is not None:
            current_error_type = "Unknown Error"
            for row in range(2, ws2.max_row + 1):
                val_a = ws2.cell(row=row, column=1).value
                val_c = ws2.cell(row=row, column=3).value

                if val_a is not None:
                    val_str = str(val_a).strip()
                    if val_str and not re.match(r'^\d', val_str) and val_str.lower() not in ['source', 'target',
                                                                                             'comments', 'metadata']:
                        current_error_type = val_str

                if val_c is not None:
                    src_str = str(val_c).strip()
                    if src_str and src_str not in ["0%", "Source"]:
                        if src_str not in pm_errors:
                            pm_errors[src_str] = []

                        pm_errors[src_str].append({
                            'type': current_error_type,
                            'source_cell': ws2.cell(row=row, column=3),
                            'target_cell': ws2.cell(row=row, column=4)
                        })

        # ==========================================
        # 步骤 A2: 解析 03_AI Checked (如果存在)
        # ==========================================
        ai_data_dict = {}
        if ws3 is not None:
            for row in range(2, ws3.max_row + 1):
                val_d = ws3.cell(row=row, column=4).value
                if val_d is not None:
                    d_key = str(val_d).strip()
                    ai_data_dict[d_key] = {
                        'G': ws3.cell(row=row, column=7).value,
                        'K': ws3.cell(row=row, column=11).value,
                        'M': ws3.cell(row=row, column=13).value
                    }

        # ==========================================
        # 步骤 B: 插入新列以对齐数据结构
        # ==========================================
        ws1.insert_cols(14)
        ws1.insert_cols(13)
        ws1.insert_cols(9, 2)

        # ==========================================
        # 步骤 C: 强制写入固定表头并填充颜色
        # ==========================================
        # 遍历 FIXED_HEADERS 列表，直接覆盖第一行的所有表头
        for col_idx, header_name in enumerate(FIXED_HEADERS, start=1):
            ws1.cell(row=1, column=col_idx, value=header_name)

        # 按照固定表头的位置，给特定的列上色
        ws1.cell(row=1, column=5).fill = fills['yellow']  # updated Source (Production)
        ws1.cell(row=1, column=8).fill = fills['yellow']  # updated Translation (Production)
        ws1.cell(row=1, column=9).fill = fills['green']  # PM translation post check
        ws1.cell(row=1, column=10).fill = fills['blue']  # AI translation post check
        ws1.cell(row=1, column=15).fill = fills['blue']  # AI tag post check(Source)
        ws1.cell(row=1, column=17).fill = fills['blue']  # AI tag post check(Translation)
        ws1.cell(row=1, column=26).fill = fills['purple']  # Production Resouce name
        ws1.cell(row=1, column=28).fill = fills['orange']  # QM feedback

        # ==========================================
        # 步骤 D: 填充数据 (提取局部格式并转为下划线)
        # ==========================================
        for row in range(2, ws1.max_row + 1):

            # --- 1. 匹配 03_AI Checked ---
            val_d_01 = ws1.cell(row=row, column=4).value
            if val_d_01 is not None:
                d_key_01 = str(val_d_01).strip()
                if d_key_01 in ai_data_dict:
                    matched_data = ai_data_dict[d_key_01]
                    ws1.cell(row=row, column=10, value=matched_data['K'])
                    ws1.cell(row=row, column=15, value=matched_data['G'])
                    ws1.cell(row=row, column=17, value=matched_data['M'])

            # --- 2. 匹配 02_PM checked 并继承格式 ---
            source_val = ws1.cell(row=row, column=5).value
            if source_val:
                plain_source = str(source_val).strip()
                if plain_source in pm_errors:
                    errors = pm_errors[plain_source]
                    combined_blocks = []

                    for i, err in enumerate(errors):
                        if i > 0:
                            combined_blocks.append(TextBlock(NORMAL_FONT, "\n"))

                        error_prefix = f"{err['type']}\nSource: "
                        combined_blocks.append(TextBlock(NORMAL_FONT, error_prefix))
                        combined_blocks.extend(parse_rich_text_safely(err['source_cell']))

                        combined_blocks.append(TextBlock(NORMAL_FONT, "\nTarget: "))
                        combined_blocks.extend(parse_rich_text_safely(err['target_cell']))

                    target_cell = ws1.cell(row=row, column=9)
                    valid_blocks = [b for b in combined_blocks if b.text]
                    has_highlight = any(b.font == HIGHLIGHT_FONT for b in valid_blocks)

                    if has_highlight:
                        valid_blocks.insert(0, "")
                        target_cell.value = CellRichText(*valid_blocks)
                    else:
                        target_cell.value = "".join(b.text for b in valid_blocks)

                    target_cell.alignment = wrap_alignment

        # ==========================================
        # 步骤 E: 保存文件
        # ==========================================
        original_name = dict_01[file_prefix]
        clean_name = original_name.replace(".xlsx", "").replace("_Merged", "")
        out_name = f"{clean_name}_Merged.xlsx"

        out_path = os.path.join(folder_04, out_name)

        try:
            wb1.save(out_path)
            print(f"  [成功] 已保存至: 04_To QM\\{out_name}")
        except PermissionError:
            print(f"  [错误] 无法保存文件 {out_name}，请检查该文件是否正被 Excel 打开！")
        except Exception as e:
            print(f"  [错误] 保存文件时出错: {e}")

    print("\n" + "=" * 65)
    print(" 所有任务处理完毕！")
    print("=" * 65)
    input("按回车键退出...")


if __name__ == "__main__":
    main()
