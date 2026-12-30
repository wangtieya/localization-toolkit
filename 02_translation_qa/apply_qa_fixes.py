import os
import openpyxl


def is_valid_value(val):
    """
    辅助函数：判断单元格内容是否为有效值（非None且不是纯空格）
    """
    if val is None:
        return False
    if str(val).strip() == "":
        return False
    return True


def process_excel_pairs():
    print("=" * 50)
    print("📊 欢迎使用 Excel 数据比对与替换工具 (防空值覆盖版)")
    print("=" * 50)

    folder_path = input("请输入包含 Excel 文件的文件夹路径: ").strip()

    if not os.path.isdir(folder_path):
        print("❌ 错误：找不到该文件夹，请检查路径是否正确！")
        return

    files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') and not f.startswith('~$')]

    pairs = {}
    for f in files:
        if "_" in f:
            prefix, suffix = f.split("_", 1)
            if prefix in ["QA", "SO"]:
                if suffix not in pairs:
                    pairs[suffix] = {}
                pairs[suffix][prefix] = f

    valid_pairs = {k: v for k, v in pairs.items() if "QA" in v and "SO" in v}

    if not valid_pairs:
        print("⚠️ 在该路径下没有找到符合配对规则的文件。")
        return

    print(f"✅ 成功找到 {len(valid_pairs)} 对匹配的 Excel 文件，开始处理...\n")

    for suffix, pair in valid_pairs.items():
        qa_file = pair["QA"]
        so_file = pair["SO"]
        print(f"🔄 正在处理配对: [{qa_file}] & [{so_file}]")

        qa_path = os.path.join(folder_path, qa_file)
        so_path = os.path.join(folder_path, so_file)

        wb_qa = openpyxl.load_workbook(qa_path, data_only=True)
        ws_qa = wb_qa.active

        wb_so = openpyxl.load_workbook(so_path)
        ws_so = wb_so.active

        # --- 步骤 A：提取 QA 表中的更新数据 ---
        qa_updates = {}
        for row in range(2, ws_qa.max_row + 1):
            qa_id = ws_qa.cell(row=row, column=2).value  # B列 ID

            if not is_valid_value(qa_id):  # 跳过没有ID的空行
                continue

            val_e = ws_qa.cell(row=row, column=5).value
            val_f = ws_qa.cell(row=row, column=6).value
            val_g = ws_qa.cell(row=row, column=7).value

            val_i = ws_qa.cell(row=row, column=9).value
            val_j = ws_qa.cell(row=row, column=10).value
            val_k = ws_qa.cell(row=row, column=11).value

            updates = {}

            # 核心修改点：增加 is_valid_value(val_f) 判断
            # 只有当 F 和 E 不同，且 F 不是空值时，才记录替换需求
            if val_f != val_e and is_valid_value(val_f):
                updates['MN'] = (val_f, val_g)

            # 核心修改点：增加 is_valid_value(val_j) 判断
            # 只有当 J 和 I 不同，且 J 不是空值时，才记录替换需求
            if val_j != val_i and is_valid_value(val_j):
                updates['PQ'] = (val_j, val_k)

            if updates:
                qa_updates[qa_id] = updates

        # --- 步骤 B：在 SO 表中定位并替换 ---
        replace_count_MN = 0
        replace_count_PQ = 0

        for row in range(2, ws_so.max_row + 1):
            so_id = ws_so.cell(row=row, column=3).value  # C列 ID

            if so_id in qa_updates:
                updates = qa_updates[so_id]

                if 'MN' in updates:
                    ws_so.cell(row=row, column=13).value = updates['MN'][0]  # M = F
                    ws_so.cell(row=row, column=14).value = updates['MN'][1]  # N = G
                    resplace_count_MN += 1

                if 'PQ' in updates:
                    ws_so.cell(row=row, column=16).value = updates['PQ'][0]  # P = J
                    ws_so.cell(row=row, column=17).value = updates['PQ'][1]  # Q = K
                    replace_count_PQ += 1

        # --- 步骤 C：保存更新后的 SO 表 ---
        output_filename = f"Updated_{so_file}"
        output_path = os.path.join(folder_path, output_filename)
        wb_so.save(output_path)

        print(f"   ✔️ 处理完成！")
        print(f"   - 成功替换 M/N 列: {replace_count_MN} 次 (已过滤空值)")
        print(f"   - 成功替换 P/Q 列: {replace_count_PQ} 次 (已过滤空值)")
        print(f"   💾 已保存为新文件: {output_filename}\n")

    print("🎉 所有配对文件处理完毕！")


if __name__ == "__main__":
    process_excel_pairs()
