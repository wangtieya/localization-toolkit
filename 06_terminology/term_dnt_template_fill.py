import os
import shutil
from openpyxl import load_workbook

def main():
    main_folder = input("请输入主文件夹路径: ").strip().strip('"').strip("'")
    if not os.path.isdir(main_folder):
        print("错误：路径不存在，请检查后重新运行。")
        return

    # 模板路径
    dnt_template = os.path.join(main_folder, "dnt_draft.xlsx")
    term_template = os.path.join(main_folder, "term_draft.xlsx")

    if not os.path.exists(dnt_template):
        print("错误：找不到 dnt_draft.xlsx")
        return
    if not os.path.exists(term_template):
        print("错误：找不到 term_draft.xlsx")
        return

    # 源文件夹
    dnt_source_folder = os.path.join(main_folder, "DNT")
    term_source_folder = os.path.join(main_folder, "Term")

    if not os.path.isdir(dnt_source_folder):
        print("错误：找不到 DNT 子文件夹")
        return
    if not os.path.isdir(term_source_folder):
        print("错误：找不到 Term 子文件夹")
        return

    # 输出文件夹
    output_dnt = os.path.join(main_folder, "DNT_output")
    output_term = os.path.join(main_folder, "Term_output")
    os.makedirs(output_dnt, exist_ok=True)
    os.makedirs(output_term, exist_ok=True)

    # 查找 DNT 源文件（取 DNT 文件夹里的第一个 xlsx）
    dnt_files = [f for f in os.listdir(dnt_source_folder)
                 if f.lower().endswith('.xlsx') and not f.startswith('~$')]
    if not dnt_files:
        print("错误：DNT 文件夹中没有找到 Excel 文件")
        return
    dnt_source_path = os.path.join(dnt_source_folder, dnt_files[0])
    print(f"使用 DNT 源文件: {dnt_files[0]}")

    # 处理 DNT
    print("\n========== 开始处理 DNT ==========")
    process_dnt(dnt_source_path, dnt_template, output_dnt)

    # 处理 Term
    print("\n========== 开始处理 Term ==========")
    process_term(term_source_folder, term_template, output_term)

    print("\n全部完成！")
    print(f"DNT 新文件保存在: {output_dnt}")
    print(f"Term 新文件保存在: {output_term}")

def process_dnt(source_path, template_path, output_dir):
    wb_source = load_workbook(source_path, data_only=True)
    ws_source = wb_source.active

    # 提取 C 列词汇（从第2行开始，忽略空值）
    vocab = []
    for row in range(2, ws_source.max_row + 1):
        val = ws_source[f'C{row}'].value
        if val is not None and str(val).strip() != "":
            vocab.append(val)

    # 提取 D1 到 AN1 的语言代码（D=4, AN=40）
    languages = []
    for col in range(4, 41):  # 4=D, 40=AN
        val = ws_source.cell(row=1, column=col).value
        if val is not None and str(val).strip() != "":
            languages.append(str(val).strip())

    print(f"共找到 {len(languages)} 个语言，{len(vocab)} 个词汇")

    for lang in languages:
        new_filename = f"dnt_{lang}.xlsx"
        new_path = os.path.join(output_dir, new_filename)
        shutil.copy(template_path, new_path)

        wb_new = load_workbook(new_path)
        ws_new = wb_new.active

        # 把词汇写入 A 列，从 A2 开始
        for i, word in enumerate(vocab, start=2):
            ws_new[f'A{i}'] = word

        wb_new.save(new_path)
        print(f"已创建: {new_filename}")

    wb_source.close()

def process_term(source_folder, template_path, output_dir):
    term_files = [f for f in os.listdir(source_folder)
                  if f.lower().endswith('.xlsx') and not f.startswith('~$')]

    if not term_files:
        print("Term 文件夹中没有找到 Excel 文件")
        return

    for fname in term_files:
        source_path = os.path.join(source_folder, fname)
        lang = os.path.splitext(fname)[0]  # 例如 ar-SA
        new_filename = f"term_{lang}.xlsx"
        new_path = os.path.join(output_dir, new_filename)

        shutil.copy(template_path, new_path)

        wb_source = load_workbook(source_path, data_only=True)
        ws_source = wb_source.active

        wb_new = load_workbook(new_path)
        ws_new = wb_new.active

        max_row = ws_source.max_row

        for row in range(2, max_row + 1):
            a_val = ws_source[f'A{row}'].value
            b_val = ws_source[f'B{row}'].value
            c_val = ws_source[f'C{row}'].value

            # 按要求映射列
            ws_new[f'A{row}'] = a_val          # 源 A → 新 A
            ws_new[f'B{row}'] = c_val          # 源 C → 新 B
            ws_new[f'C{row}'] = b_val          # 源 B → 新 C

        wb_new.save(new_path)
        print(f"已创建: {new_filename}")

        wb_source.close()
        wb_new.close()

if __name__ == "__main__":
    main()