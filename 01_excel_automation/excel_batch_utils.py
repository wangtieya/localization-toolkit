import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill


def split_excel_by_sheets_beautiful():
    """
    按工作表拆分Excel文件，并进行美观格式化
    """
    try:
        # 获取用户输入的Excel文件路径
        excel_path = input("请输入要拆分的Excel文件路径: ").strip().strip('"')

        # 检查文件是否存在
        if not os.path.exists(excel_path):
            print(f"错误：文件 '{excel_path}' 不存在！")
            return

        # 读取Excel文件的所有工作表
        print("正在读取Excel文件...")
        excel_file = pd.ExcelFile(excel_path)
        sheet_names = excel_file.sheet_names

        print(f"找到 {len(sheet_names)} 个工作表: {sheet_names}")

        # 获取输出目录
        output_dir = os.path.dirname(excel_path)
        if not output_dir:
            output_dir = ".."

        # 为每个工作表创建单独的Excel文件
        for sheet_name in sheet_names:
            try:
                # 读取工作表数据
                df = pd.read_excel(excel_path, sheet_name=sheet_name)

                # 生成输出文件名
                base_name = os.path.splitext(os.path.basename(excel_path))[0]
                output_filename = f"{base_name}_{sheet_name}.xlsx"
                output_path = os.path.join(output_dir, output_filename)

                # 先保存为Excel文件
                df.to_excel(output_path, index=False, sheet_name=sheet_name)

                # 进行美观格式化
                format_excel_file(output_path, sheet_name)

                print(f"✓ 已创建: {output_filename}")

            except Exception as e:
                print(f"✗ 处理工作表 '{sheet_name}' 时出错: {str(e)}")

        print(f"\n拆分完成！共处理了 {len(sheet_names)} 个工作表。")
        print(f"文件保存在: {output_dir}")

    except Exception as e:
        print(f"程序执行出错: {str(e)}")


def format_excel_file(file_path, sheet_name):
    """
    对Excel文件进行美观格式化
    """
    # 加载工作簿
    workbook = load_workbook(file_path)
    worksheet = workbook[sheet_name]

    # 定义无边框样式
    no_border = Border(
        left=Side(border_style=None),
        right=Side(border_style=None),
        top=Side(border_style=None),
        bottom=Side(border_style=None)
    )

    # 定义左对齐样式
    left_alignment = Alignment(horizontal='left', vertical='center')

    # 定义表头填充样式（深蓝色背景）
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")

    # 处理所有单元格
    for row in worksheet.iter_rows():
        for cell in row:
            # 设置左对齐
            cell.alignment = left_alignment

            # 移除边框
            cell.border = no_border

    # 设置表头样式（第一行）
    if worksheet.max_row > 0:
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')

    # 自动调整列宽
    auto_adjust_column_width(worksheet)

    # 保存格式化后的文件
    workbook.save(file_path)


def auto_adjust_column_width(worksheet):
    """
    自动调整列宽
    """
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            try:
                # 计算单元格内容的长度
                if cell.value:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
            except:
                pass

        # 设置列宽（稍微宽一点，增加可读性）
        adjusted_width = min(max_length + 2, 50)  # 最大宽度限制为50
        worksheet.column_dimensions[column_letter].width = adjusted_width


# 运行程序
if __name__ == "__main__":
    split_excel_by_sheets_beautiful()
