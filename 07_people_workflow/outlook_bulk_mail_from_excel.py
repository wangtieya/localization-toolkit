import os
import glob
import time
import pandas as pd
import win32com.client as win32
import subprocess

def split_emails(s):
    if not s or pd.isna(s):
        return []
    return [e.strip() for e in s.replace(',', ';').split(';') if e.strip()]

def add_attachments(mail, row, attachment_columns):
    """从指定列名列表添加附件"""
    for col in attachment_columns:
        path = str(row.get(col, '')).strip()
        if path:
            if os.path.isfile(path):
                try:
                    mail.Attachments.Add(path)
                except Exception as e:
                    print(f"⚠️ 添加附件失败: {path}, 错误: {e}")
            else:
                print(f"⚠️ 附件不存在: {path}")

def ensure_outlook_running():
    """确保 Outlook 已运行"""
    try:
        outlook = win32.GetActiveObject("Outlook.Application")
    except Exception:
        # 修改为你的 Outlook 安装路径
        subprocess.Popen(r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE")
        time.sleep(5)  # 等待 Outlook 启动
        outlook = win32.Dispatch("Outlook.Application")
    return outlook

def send_emails_from_excel_with_format(excel_path):
    """读取Excel，每行发送邮件，正文保留Word格式"""
    df = pd.read_excel(excel_path, engine='openpyxl')
    if df.empty:
        print(f"⚠️ Excel {excel_path}为空")
        return

    attachment_columns = [col for col in df.columns if col.lower().startswith("attachment")]

    outlook = ensure_outlook_running()
    word_app = win32.Dispatch('Word.Application')

    for idx, row in df.iterrows():
        to_emails = split_emails(row.get('Sent to', ''))
        cc_emails = split_emails(row.get('CC', ''))
        subject = str(row.get('Subject line', '')).strip()
        body_path = str(row.get('Body', '')).strip()

        if not to_emails:
            print(f"⚠️ 第{idx+2}行无收件人，跳过")
            continue
        if not os.path.isfile(body_path):
            print(f"⚠️ Word文件不存在：{body_path}，跳过")
            continue

        try:
            mail = outlook.CreateItem(0)

            # COM异常修复：等待1秒确保对象可用
            time.sleep(1)

            mail.To = '; '.join(to_emails)
            mail.CC = '; '.join(cc_emails)
            mail.Subject = subject

            # 打开 Word 文档并复制内容
            doc = word_app.Documents.Open(body_path)
            doc.Content.Copy()

            # 使用 WordEditor 粘贴
            inspector = mail.GetInspector
            inspector.Display()  # 显示 Inspector
            word_editor = inspector.WordEditor
            word_editor.Application.Selection.Paste()
            doc.Close(False)

            add_attachments(mail, row, attachment_columns)

            # 发送邮件
            mail.Send()
            print(f"✅ 第{idx+2}行邮件已发送给 {mail.To}")

            # 延时确保 COM 对象释放
            time.sleep(0.5)

        except Exception as e:
            print(f"❌ 第{idx+2}行邮件发送失败，但可能已发送：{e}")

    word_app.Quit()

def main():
    folder_path = input("请输入包含Excel文件的文件夹路径：").strip('"')
    if not os.path.isdir(folder_path):
        print(f"❌ 路径不存在：{folder_path}")
        return

    excel_files = [f for f in glob.glob(os.path.join(folder_path, "*.xlsx"))
                   if not os.path.basename(f).startswith("~$")]

    if not excel_files:
        print("ℹ️ 未找到Excel文件")
        return

    for excel_file in excel_files:
        print(f"\n📄 正在处理 {os.path.basename(excel_file)} ...")
        send_emails_from_excel_with_format(excel_file)

if __name__ == "__main__":
    main()
