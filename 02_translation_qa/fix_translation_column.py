import os
import pandas as pd


def filter_add_lines(text):
    """
    处理G列和M列的逻辑：
    按行拆分，仅保留以 'Add:' 开头的行。
    """
    if pd.isna(text):
        return text

    text = str(text)
    lines = text.split('\n')
    # 过滤出以 'Add:' 开头的行（去除首尾空格以防格式不规范）
    filtered_lines = [line for line in lines if line.strip().startswith('Add:')]

    if not filtered_lines:
        return ""
    return '\n'.join(filtered_lines)


def merge_k_and_n(row, col_k_name, col_n_name):
    """
    处理K列和N列的合并逻辑：
    若K和N都有内容，空一行（\n\n）合并；若其中一个为空，则保留另一个。
    """
    k_val = row[col_k_name]
    n_val = row[col_n_name]

    k_empty = pd.isna(k_val) or str(k_val).strip() == ""
    n_empty = pd.isna(n_val) or str(n_val).strip() == ""

    if k_empty and n_empty:
        return ""
    elif k_empty:
        return str(n_val)
    elif n_empty:
        return str(k_val)
    else:
        return f"{str(k_val)}\n\n{str(n_val)}"


def process_excel_files():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip()

    # 检查路径是否存在
    if not os.path.exists(folder_path):
        print("错误：找不到该文件夹，请检查路径是否正确。")
        return

    # 遍历文件夹下的所有文件
    for filename in os.listdir(folder_path):
        # 确保是Excel文件，且不是临时文件
        if filename.endswith(('.xlsx', '.xls')) and not filename.startswith('~$'):
            file_path = os.path.join(folder_path, filename)
            print(f"正在处理文件: {filename} ...")

            try:
                # 读取Excel文件
                df = pd.read_excel(file_path)
                cols = df.columns.tolist()

                # 检查列数是否足够（N列是第14列，索引为13）
                if len(cols) <= 13:
                    print(f"  -> 跳过：文件 {filename} 列数不足14列，无法定位到N列。")
                    continue

                # 获取对应列的原始列名 (A=0, G=6, K=10, L=11, M=12, N=13)
                col_g = cols[6]
                col_k = cols[10]
                col_l = cols[11]
                col_m = cols[12]
                col_n = cols[13]

                # 需求3：G, M列内容过滤，只保留以Add:开头的行
                df[col_g] = df[col_g].apply(filter_add_lines)
                df[col_m] = df[col_m].apply(filter_add_lines)

                # 需求4：N列内容合并到K列
                df[col_k] = df.apply(lambda row: merge_k_and_n(row, col_k, col_n), axis=1)

                # 需求1, 2, 5：修改列名
                rename_dict = {
                    col_k: 'AI translation post check',
                    col_m: 'AI tag post check(Translation)',
                    col_l: 'updated Translation tag  (Production)'
                }
                df.rename(columns=rename_dict, inplace=True)

                # 需求5：删除N列
                df.drop(columns=[col_n], inplace=True)

                # --- 新的文件命名逻辑 ---
                # 如果原文件名以 'Processed_' 开头，则删除该前缀
                if filename.startswith('Processed_'):
                    output_filename = filename[len('Processed_'):]
                else:
                    # 如果万一有文件没有这个前缀，保持原名覆盖（或按需修改）
                    output_filename = filename

                output_path = os.path.join(folder_path, output_filename)

                # 保存文件
                df.to_excel(output_path, index=False)
                print(f"  -> 成功！已保存为新文件: {output_filename}")

            except Exception as e:
                print(f"  -> 处理文件 {filename} 时发生错误: {e}")

    print("\n所有文件处理完毕！")


if __name__ == "__main__":
    process_excel_files()
