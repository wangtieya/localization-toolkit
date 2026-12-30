import os
import openpyxl
import win32com.client as win32


def clean_str(val):
    if val is None:
        return ""
    # 替换 html 不间断空格 \xa0 并去除首尾空格
    return str(val).replace('\xa0', ' ').strip()


def process_excel_and_preview_emails():
    # 1. 获取文件夹路径
    folder_path = input("请输入包含 Excel 文件的文件夹路径: ").strip('"\' ')

    if not os.path.exists(folder_path):
        print("【错误】找不到指定的文件夹路径，请检查后重试。")
        return

    # 查找文件夹下的第一个 .xlsx 文件
    excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') and not f.startswith('~$')]
    if not excel_files:
        print("【错误】该文件夹下未找到 .xlsx 格式的 Excel 文件。")
        return

    excel_path = os.path.join(folder_path, excel_files[0])
    print(f"\n[1/3] 正在加载 Excel 文件: {excel_path}")

    # 列与测试名称的对应关系 (0-indexed: D=3, E=4, S=18, X=23, AC=28, AH=33, AM=38)
    test_columns = {
        18: "Certification A",
        23: "Certification B",
        28: "Certification C",
        33: "Certification D",
        38: "Certification E"
    }

    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)

        # 强制指定读取名为 'Sheet1' 的 Tab
        target_sheet_name = "Sheet1"
        if target_sheet_name not in wb.sheetnames:
            print(f"【错误】文件中找不到名称为 '{target_sheet_name}' 的 Tab！")
            print(f"当前 Excel 中存在的 Tab 列表为: {wb.sheetnames}")
            return

        sheet = wb[target_sheet_name]
        print(f"[1/3] 成功锁定并读取 Tab: [{sheet.title}]")
    except Exception as e:
        print(f"【错误】读取 Excel 文件失败: {e}")
        return

    print("\n[2/3] 正在连接 Outlook 客户端...")
    try:
        outlook = win32.Dispatch('Outlook.Application')
        print("[2/3] Outlook 连接成功！")
    except Exception as e:
        print(f"【错误】连接 Outlook 失败，请确认 Outlook 已启动。错误信息: {e}")
        return

    print("\n[3/3] 开始扫描译员数据并生成邮件...")
    count = 0
    total_scanned = 0

    # 遍历行（假设第 1 行为表头，从第 2 行开始读取）
    for row_idx, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        if row_idx == 1:
            continue  # 跳过表头

        total_scanned += 1

        translator_name = clean_str(row[3] if len(row) > 3 else None)
        email_address = clean_str(row[4] if len(row) > 4 else None)

        # 收集该译员通过 (Pass) 的测试
        passed_tests = []
        for col_idx, test_name in test_columns.items():
            if col_idx < len(row):
                val_cleaned = clean_str(row[col_idx]).lower()
                # 容错匹配：只要包含 pass 即算通过
                if 'pass' in val_cleaned:
                    passed_tests.append(test_name)

        # 如果有 Pass 项，但姓名/邮箱不完整，打印跳过日志
        if passed_tests:
            if not translator_name or not email_address or email_address.lower() in ["none", "null"]:
                print(
                    f" -> [⚠️跳过] 第 {row_idx} 行有 Pass 项，但姓名/邮箱为空 | 姓名={repr(translator_name)}, 邮箱={repr(email_address)}")
                continue

            print(
                f" -> [MATCH 成功!] 第 {row_idx} 行 | 译员: {translator_name} | 邮箱: {email_address} | 通过项: {passed_tests}")

            # 构造 HTML 表格内容
            table_rows_html = ""
            for test in passed_tests:
                table_rows_html += f"""
                <tr>
                    <td style="border: 1px solid #000; padding: 6px 12px;">{test}</td>
                    <td style="border: 1px solid #000; padding: 6px 12px;">Pass</td>
                </tr>
                """

            table_html = f"""
            <table style="border-collapse: collapse; margin-top: 10px; font-family: Calibri, Arial, sans-serif; font-size: 11pt;">
                <thead>
                    <tr style="background-color: #f2f2f2;">
                        <th style="border: 1px solid #000; padding: 6px 12px; text-align: left;"></th>
                        <th style="border: 1px solid #000; padding: 6px 12px; text-align: left;">Status</th>
                    </tr>
                </thead>
                <tbody>
                    {table_rows_html}
                </tbody>
            </table>
            """

            # 构造邮件正文 (Hi {translator_name}, 之后加了换行)
            body_html = f"""
            <div style="font-family: Calibri, Arial, sans-serif; font-size: 11pt;">
                <p>Hi {translator_name},<br><br>according to our backend data, you have passed some certs. The details are as follows.(This is an automated email, no reply needed.)</p>
                {table_html}
            </div>
            """

            # 创建并显示邮件
            try:
                mail = outlook.CreateItem(0)
                mail.To = email_address
                mail.Subject = "Certification Result Notification"
                mail.HTMLBody = body_html
                # mail.Display()
                mail.Send()
                count += 1
            except Exception as e:
                print(f"    【警告】弹出邮件失败: {e}")

    wb.close()
    print(f"\n==========================================")
    print(f"扫描完毕！在 Sheet1 中共扫描 {total_scanned} 行数据，成功弹出 {count} 封邮件。")
    print(f"==========================================")


if __name__ == "__main__":
    process_excel_and_preview_emails()