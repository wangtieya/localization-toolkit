import os
from openpyxl import load_workbook

def process_excel_files(folder_path):
    for fn in os.listdir(folder_path):
        if fn.endswith('.xlsx') and not fn.endswith('_tagged.xlsx'):
            fp = os.path.join(folder_path, fn)
            print(f'处理: {fn}')
            try:
                wb = load_workbook(fp)
                for ws in wb:
                    # 从第2行开始，跳过标题行（第1行）
                    for row in ws.iter_rows(min_row=2, max_col=5, values_only=False):
                        cell_d = row[3]  # D列
                        cell_e = row[4]  # E列
                        if cell_d.value is None:
                            cell_e.value = None
                            continue
                        text = str(cell_d.value)
                        tags = []

                        # ① 包含 Global → Premium
                        if "Global" in text:
                            tags.append("Premium")

                        # ② 移除所有Global后，若仍含GL → Pro
                        #    这样可避免 Global 内部的 GL 被误判
                        if "GL" in text.replace("Global", ""):
                            tags.append("Pro")

                        # ③ 包含 Crowd → Crowd
                        if "Crowd" in text:
                            tags.append("Crowd")

                        # 写入E列，多个标签用逗号连接，无匹配则留空
                        cell_e.value = ",".join(tags) if tags else ""

                new_name = f"{os.path.splitext(fn)[0]}_tagged.xlsx"
                new_path = os.path.join(folder_path, new_name)
                wb.save(new_path)
                print(f'  已保存: {new_name}')
            except Exception as e:
                print(f'  出错: {e}')

if __name__ == "__main__":
    path = input("请输入文件夹路径: ").strip()
    if os.path.isdir(path):
        process_excel_files(path)
        print("全部完成！")
    else:
        print("路径无效，请检查。")