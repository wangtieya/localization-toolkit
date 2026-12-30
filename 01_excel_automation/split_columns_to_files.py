import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
import re

# 输入文件夹路径
folder_path = input("请输入包含要拆分的Excel文件的文件夹路径: ").strip().strip('"')

folder = Path(folder_path)
if not folder.exists() or not folder.is_dir():
    print("错误：文件夹路径不存在或不是文件夹。")
    exit(1)

# 创建输出文件夹
output_folder = folder / "split_output"
output_folder.mkdir(exist_ok=True)

print(f"输出将保存到: {output_folder}")

# 处理文件夹中的所有xlsx文件
excel_files = list(folder.glob("*.xlsx")) + list(folder.glob("*.xls"))
if not excel_files:
    print("未找到任何Excel文件。")
    exit(1)


def clean_filename(name):
    """清理文件名中的非法字符"""
    name = str(name)
    name = re.sub(r'[\\/:*?"<>|]', '_', name)
    name = name.strip()
    return name if name else "Column"


# 蓝色填充样式
blue_fill = PatternFill(start_color="0000FF", end_color="0000FF", fill_type="solid")
# 白色字体（蓝色背景上更清晰）
white_font = Font(color="FFFFFF", bold=True)

for excel_file in excel_files:
    if excel_file.name.startswith("~$"):
        continue

    print(f"\n正在处理: {excel_file.name}")

    try:
        df = pd.read_excel(excel_file, engine='openpyxl' if excel_file.suffix == '.xlsx' else 'xlrd')

        if df.shape[1] < 5:
            print(f"  警告: {excel_file.name} 列数不足，跳过。")
            continue

        # 前4列（A B C D）
        base_df = df.iloc[:, :4].copy()

        # E到AH列（索引4到33）
        start_col = 4
        end_col = min(33, df.shape[1] - 1)

        for col_idx in range(start_col, end_col + 1):
            col_name = df.columns[col_idx]

            # 构建新DataFrame
            new_df = base_df.copy()
            new_df[col_name] = df.iloc[:, col_idx]
            new_df["AI output"] = ""
            new_df["Updated translation"] = ""

            # 文件名使用列名
            safe_name = clean_filename(col_name)
            output_name = f"{safe_name}.xlsx"
            output_path = output_folder / output_name

            # 如果重名则加序号
            counter = 1
            original_path = output_path
            while output_path.exists():
                output_path = original_path.with_stem(f"{safe_name}_{counter}")
                counter += 1

            # 使用openpyxl写入并设置格式
            wb = Workbook()
            ws = wb.active
            ws.title = "Sheet1"

            # 写入数据
            for r_idx, row in enumerate(dataframe_to_rows(new_df, index=False, header=True), 1):
                for c_idx, value in enumerate(row, 1):
                    cell = ws.cell(row=r_idx, column=c_idx, value=value)
                    # 左对齐，不自动换行
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)

                    # D列（第4列）列名蓝色填充
                    if r_idx == 1 and c_idx == 4:
                        cell.fill = blue_fill
                        cell.font = white_font

            # 自动调整列宽
            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column].width = adjusted_width

            wb.save(output_path)
            print(f"  已生成: {output_path.name}")

    except Exception as e:
        print(f"  处理 {excel_file.name} 时出错: {e}")

print("\n所有文件处理完成！")
print(f"请查看文件夹: {output_folder}")