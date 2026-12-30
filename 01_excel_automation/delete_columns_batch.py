import os
import openpyxl


def remove_specific_columns():
    print("=" * 50)
    print("Excel 批量列删除工具 (删除 X, Y, Z, AA 列)")
    print("=" * 50)

    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径 (例如: D:\\Data\\Reports): ").strip()

    # 去除路径两端可能存在的引号（防止直接拖拽文件夹带来的路径错误）
    folder_path = folder_path.strip('"').strip("'")

    # 检查路径是否存在
    if not os.path.exists(folder_path):
        print("❌ 错误：找不到该路径，请检查后重新运行。")
        return

    processed_count = 0

    # 2. 遍历文件夹下的所有文件
    for filename in os.listdir(folder_path):
        # 仅处理 .xlsx 文件，并排除打开Excel时产生的隐藏临时文件(~$开头)
        if filename.endswith(".xlsx") and not filename.startswith("~$"):
            file_path = os.path.join(folder_path, filename)
            print(f"⏳ 正在处理: {filename} ...")

            try:
                # 加载工作簿
                wb = openpyxl.load_workbook(file_path)

                # 遍历文件中的所有工作表 (Sheet)
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]

                    # 【核心逻辑】
                    # 在Excel中，A列是第1列。
                    # W=23, X=24, Y=25, Z=26, AA=27。
                    # 因为 X, Y, Z, AA 是连续的4列，我们可以直接从第24列开始，连续删除4列。
                    ws.delete_cols(24, 4)

                # 保存文件 (直接覆盖原文件)
                wb.save(file_path)
                processed_count += 1
                print(f"✅ 成功: {filename}")

            except PermissionError:
                print(f"❌ 错误: 无法保存 {filename}。请确保该文件没有在Excel中被打开！")
            except Exception as e:
                print(f"❌ 处理 {filename} 时发生未知错误: {e}")

    print("=" * 50)
    print(f"🎉 处理完毕！共成功清理了 {processed_count} 个Excel文件。")


if __name__ == "__main__":
    remove_specific_columns()
