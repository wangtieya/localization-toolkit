import os
import pandas as pd


def process_excel_files_fast():
    folder_path = input("请输入包含 Excel 文件的文件夹路径: ").strip()
    folder_path = folder_path.strip("\"'")

    if not os.path.isdir(folder_path):
        print(f"❌ 错误: 找不到文件夹 '{folder_path}'")
        return

    output_dir = os.path.join(folder_path, "unlocked_files")
    os.makedirs(output_dir, exist_ok=True)

    valid_extensions = (".xlsx", ".xls", ".xlsm")
    excel_files = [
        f
        for f in os.listdir(folder_path)
        if f.lower().endswith(valid_extensions)
        and not f.startswith("~$")
        and not f.startswith(".")
    ]

    if not excel_files:
        print("⚠️ 该文件夹下没有找到 Excel 文件。")
        return

    print(
        f"📁 找到 {len(excel_files)} 个 Excel 文件，使用极速引擎处理中...\n"
    )

    success_count = 0
    for filename in excel_files:
        src_path = os.path.join(folder_path, filename)
        dest_filename = (
            f"{os.path.splitext(filename)[0]}_unlocked.xlsx"
        )
        dest_path = os.path.join(output_dir, dest_filename)

        try:
            # 优先尝试使用 Rust 内核的 calamine 引擎，秒级读取超大表与复杂表
            try:
                all_sheets = pd.read_excel(
                    src_path, sheet_name=None, engine="calamine"
                )
            except Exception:
                # 若未安装 calamine，则降级为标准引擎
                all_sheets = pd.read_excel(src_path, sheet_name=None)

            # 将纯数据快速写入新表（不包含任何保护、公式卡顿和隐藏筛选）
            with pd.ExcelWriter(dest_path, engine="openpyxl") as writer:
                for sheet_name, df in all_sheets.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)

            print(f"  ✅ 成功导出: {filename} -> {dest_filename}")
            success_count += 1

        except Exception as e:
            print(f"  ❌ 处理失败: {filename} (原因: {e})")

    print(
        f"\n🎉 全部完成！成功处理 {success_count}/{len(excel_files)} 个文件。"
    )
    print(f"📂 输出目录: {output_dir}")


if __name__ == "__main__":
    process_excel_files_fast()