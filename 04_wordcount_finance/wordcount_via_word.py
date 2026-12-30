import os
import win32com.client as win32
import re  # 新增：引入正则表达式模块，用于高效清洗文本


# 辅助函数：将Excel列字母（如 'A', 'B', 'AA'）转换为数字索引（如 1, 2, 27）
def col_letter_to_num(letter):
    num = 0
    for c in letter.upper():
        num = num * 26 + (ord(c) - ord('A')) + 1
    return num


def count_words_via_office_multi_cols():
    # 1. 获取用户输入的文件夹路径
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip()
    if not os.path.exists(folder_path):
        print("错误：找不到该文件夹，请检查路径是否正确。")
        return
    folder_path = os.path.abspath(folder_path)  # 转换为绝对路径

    # 2. 获取用户输入的列名并解析
    cols_input = input("请输入要统计字数的列 (多列请用英文逗号隔开，例如 B,C): ").strip()
    # 清洗输入：按逗号分割，去除空格，转为大写，并过滤掉空输入
    col_letters = [c.strip().upper() for c in cols_input.split(',') if c.strip()]

    if not col_letters:
        print("错误：未输入有效的列名。")
        return

    # 将字母列名转换为数字索引列表
    col_nums = [col_letter_to_num(letter) for letter in col_letters]
    print(f"\n即将统计的列为: {', '.join(col_letters)}")

    print("\n正在启动 Office 引擎 (这可能需要几秒钟)...")

    # 启动 Excel 和 Word 应用程序
    try:
        excel_app = win32.DispatchEx('Excel.Application')
        word_app = win32.DispatchEx('Word.Application')
        excel_app.Visible = False
        word_app.Visible = False
        excel_app.DisplayAlerts = False
        word_app.DisplayAlerts = 0
    except Exception as e:
        print(f"启动 Office 失败，请确保已安装 Microsoft Office。错误: {e}")
        return

    print(f"开始处理 [{folder_path}] 下的文件...\n")
    print("-" * 70)

    # 定义输出TXT文件的路径
    output_txt_path = os.path.join(folder_path, "result.txt")

    total_files = 0
    total_rows_all = 0  # 用于统计所有文件的总行数
    total_words_all = 0  # 用于统计所有文件的总字数

    try:
        # 打开TXT文件准备写入 (使用 utf-8 编码防止中文乱码)
        with open(output_txt_path, 'w', encoding='utf-8') as txt_file:
            # 写入TXT表头信息
            txt_file.write(f"【数据处理报告】\n")
            txt_file.write(f"文件夹路径: {folder_path}\n")
            txt_file.write(f"统计列: {', '.join(col_letters)}\n")
            txt_file.write("-" * 70 + "\n")

            for filename in os.listdir(folder_path):
                if filename.endswith(('.xlsx', '.xls')) and not filename.startswith('~$'):
                    excel_path = os.path.join(folder_path, filename)

                    # 构建同名Word文档的路径
                    base_name = os.path.splitext(filename)[0]
                    word_filename = f"{base_name}.docx"
                    word_path = os.path.join(folder_path, word_filename)

                    wb = None
                    doc = None

                    try:
                        # --- Excel 操作 ---
                        wb = excel_app.Workbooks.Open(excel_path)
                        sheet = wb.Sheets(1)  # 获取第一个工作表

                        # 获取当前Sheet的总行数 (基于已使用的区域)
                        current_row_count = sheet.UsedRange.Rows.Count

                        all_text_list = []  # 用于存放所有指定列的文本

                        # 遍历用户指定的每一列
                        for col_num in col_nums:
                            # 找到当前列的最后一行
                            last_row = sheet.Cells(sheet.Rows.Count, col_num).End(-4162).Row

                            if last_row < 1:
                                continue  # 如果该列为空，跳过继续下一列

                            # 读取当前列的数据
                            col_range = sheet.Range(sheet.Cells(1, col_num), sheet.Cells(last_row, col_num)).Value

                            # 清洗数据并加入总列表
                            if last_row == 1:
                                if col_range is not None:
                                    all_text_list.append(str(col_range))
                            else:
                                for row in col_range:
                                    if row[0] is not None:
                                        all_text_list.append(str(row[0]))

                        # 1. 将所有列的内容用换行符拼接
                        text_content = "\n".join(all_text_list)
                        wb.Close(False)  # 关闭Excel

                        # 2. 新增核心逻辑：在贴入Word前，利用正则表达式删除指定的标签
                        # 模式说明：</? 匹配可选的左斜杠，(NE|NE:name|PName) 匹配核心标签词，> 匹配闭合尖括号
                        # flags=re.IGNORECASE 表示忽略标签的大小写
                        clean_pattern = r'</?(NE|NE:name|PName)>'
                        text_content = re.sub(clean_pattern, '', text_content, flags=re.IGNORECASE)

                        # --- Word 操作 ---
                        doc = word_app.Documents.Add()

                        # 3. 将清理过标签的干净文本放入Word
                        doc.Content.Text = text_content

                        # 保存Word文档
                        doc.SaveAs(word_path)

                        # 调用 Word 原生的字数统计功能 (0 代表 wdStatisticWords)
                        word_count = doc.ComputeStatistics(0)

                        doc.Close(False)  # 关闭Word

                        # 格式化输出结果
                        result_msg = f"Excel: {filename} | 行数: {current_row_count} | 生成Word: {word_filename} | 字数(不含标签): {word_count}"

                        # 打印到控制台并写入TXT
                        print(result_msg)
                        txt_file.write(result_msg + "\n")

                        # 累加统计数据
                        total_files += 1
                        total_rows_all += current_row_count
                        total_words_all += word_count

                    except Exception as e:
                        error_msg = f"文件: {filename} | 处理失败，错误信息: {e}"
                        print(error_msg)
                        txt_file.write(error_msg + "\n")
                        if wb:
                            try:
                                wb.Close(False)
                            except:
                                pass
                        if doc:
                            try:
                                doc.Close(False)
                            except:
                                pass

            # 写入最终的汇总统计信息
            summary_msg = f"\n处理完成！共成功处理了 {total_files} 个文件。\n总计行数: {total_rows_all} 行\n总计纯字数: {total_words_all} 字"
            txt_file.write("-" * 70 + "\n")
            txt_file.write(summary_msg + "\n")

            print("-" * 70)
            print(summary_msg)
            print(f"\n详细结果已保存至: {output_txt_path}")

    finally:
        # 彻底退出进程，释放内存
        print("-" * 70)
        print("正在清理并关闭 Office 引擎...")
        excel_app.Quit()
        word_app.Quit()
        print("引擎已关闭，程序结束。")


if __name__ == "__main__":
    count_words_via_office_multi_cols()