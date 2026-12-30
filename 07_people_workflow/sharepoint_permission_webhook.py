# -*- coding: utf-8 -*-
"""
读取本地指定文件夹下 Excel 第一个 Tab 的 A 列邮箱，
并推送至 Power Automate 批量授予 SharePoint 文件夹【禁止下载】权限。
"""

import os
import requests
import openpyxl
from pathlib import Path

# ==================== 配置区域 ====================
# Webhook URL 从环境变量 POWER_AUTOMATE_WEBHOOK_URL 读取，不要写进代码
WEBHOOK_URL = os.environ.get("POWER_AUTOMATE_WEBHOOK_URL", "")


# ==================================================


def get_emails_from_excel(excel_path: Path) -> list:
    """读取 Excel 文件第一个 Sheet 的 A 列有效邮箱"""
    print(f"📖 正在读取 Excel 文件: {excel_path.name}")

    # 采用只读模式快速加载，防止大文件卡顿
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)

    # 强制获取第一个 tab / sheet
    ws = wb.worksheets[0]
    print(f"   当前读取的工作表: [{ws.title}]")

    raw_emails = []
    # 遍历 A 列的所有单元格
    for row in ws.iter_rows(min_col=1, max_col=1, values_only=True):
        cell_val = row[0]
        if cell_val is not None:
            val_str = str(cell_val).strip()
            # 自动过滤表头（如"Email"、"邮箱"）和无效值，只要包含 @ 且无空格即识别为邮箱
            if "@" in val_str and " " not in val_str:
                raw_emails.append(val_str)

    wb.close()

    # 保持原顺序去重
    unique_emails = list(dict.fromkeys(raw_emails))
    return unique_emails


def main():
    print("=" * 60)
    print("   SharePoint 文件夹权限批量添加工具 (Python + Automate)")
    print("=" * 60)

    # 1. 提示输入文件夹路径并做容错处理（自动去除两端单双引号）
    folder_input = input("👉 请输入包含 Excel 文件的文件夹路径: ").strip().strip('"').strip("'")
    folder_path = Path(folder_input)

    if not folder_path.is_dir():
        print(f"❌ 错误：文件夹路径不存在 -> {folder_input}")
        return

    # 2. 在文件夹下寻找 .xlsx / .xlsm 文件（自动忽略 Excel 临时锁文件 ~$）
    excel_files = [
        f for f in folder_path.glob("*.xls*")
        if not f.name.startswith("~$") and f.suffix.lower() in [".xlsx", ".xlsm"]
    ]

    if not excel_files:
        print("❌ 错误：在该文件夹下未找到任何 .xlsx 或 .xlsm 文件！")
        return

    # 默认读取找到的第一个 Excel 文件
    target_excel = excel_files[0]
    if len(excel_files) > 1:
        print(f"ℹ️ 检测到多个 Excel 文件，默认处理第一个: {target_excel.name}")

    # 3. 提取 A 列邮箱
    try:
        emails = get_emails_from_excel(target_excel)
    except Exception as e:
        print(f"❌ 读取 Excel 时发生错误: {e}")
        return

    if not emails:
        print("⚠️ 未在 A 列中提取到有效的邮箱地址（请检查 A 列是否有包含 @ 的邮箱）。")
        return

    print(f"\n✅ 成功提取到 {len(emails)} 个有效邮箱！")
    print(f"   前 3 个邮箱预览: {emails[:3]}")

    # 4. 发送 HTTP POST 请求至 Power Automate
    print("\n🚀 正在将邮箱列表推送至 Power Automate 云端流...")
    payload = {"emails": emails}

    try:
        response = requests.post(WEBHOOK_URL, json=payload, timeout=60)

        if response.status_code in [200, 202]:
            print("=" * 60)
            print("🎉 触发成功！Power Automate 正在云端静默批量添加【禁止下载】权限。")
            print("=" * 60)
        else:
            print(f"❌ 触发失败，状态码: {response.status_code}")
            print(f"   返回信息: {response.text}")

    except requests.exceptions.Timeout:
        print("⚠️ 请求超时，请检查网络或确认 Power Automate URL 是否有效。")
    except Exception as e:
        print(f"❌ 请求发生异常: {e}")


if __name__ == "__main__":
    main()