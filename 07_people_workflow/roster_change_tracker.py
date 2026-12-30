import os

import re

from datetime import datetime

from pathlib import Path

import pandas as pd


def parse_file_date(filename: str):
    """从文件名解析日期，用于精确排序。

    支持：纯4位月日(如 1012)、8位年月日(如 20261012)、带分隔符(如 2026-10-12 等)。

    """

    stem = Path(filename).stem.strip()

    # 1. 匹配 8 位 YYYYMMDD 或 YYYY-MM-DD

    m_full = re.search(r"(\d{4})[-_]?(\d{2})[-_]?(\d{2})", stem)

    if m_full:
        y, m, d = m_full.groups()

        return datetime(int(y), int(m), int(d)), f"{y}-{m}-{d}"

    # 2. 匹配 4 位 MMDD (例如 1012)

    m_short = re.search(r"(?:^|[^\d])(\d{2})(\d{2})(?:[^\d]|$)", stem)

    if m_short:
        m, d = m_short.groups()

        # 默认归入当前年份，用于时间先后排序

        return datetime(2026, int(m), int(d)), f"{m}{d}"

    # 兜底：纯数字或文件名本身

    digits = re.findall(r"\d+", stem)

    if digits:
        val = digits[0]

        return datetime(2026, 1, 1), val

    return datetime.min, stem


def clean_str(val):
    """去除首尾空格并转为小写规范格式"""

    if pd.isna(val):
        return ""

    return str(val).strip()


def main():
    print("=" * 65)

    print("   多日期 Excel 历史人员流失/删除检测对比工具")

    print("=" * 65)

    # 1. 用户输入文件夹路径

    folder_input = input("👉 请输入 Excel 文件夹路径: ").strip().strip('"').strip("'")

    folder_path = Path(folder_input)

    if not folder_path.is_dir():
        print(f"❌ 错误：文件夹路径不存在: {folder_input}")

        return

    # 2. 获取所有 Excel 文件（忽略临时文件 ~$ 以及自己生成的输出文件）

    valid_exts = (".xlsx", ".xls")

    all_files = [

        f

        for f in folder_path.iterdir()

        if f.is_file()

           and f.suffix.lower() in valid_exts

           and not f.name.startswith("~$")

           and not f.name.startswith("已删除人员明细")

    ]

    if len(all_files) < 2:
        print(f"❌ 该目录下仅找到 {len(all_files)} 个 Excel 文件，至少需要 2 个文件进行对比！")

        return

    # 3. 按日期解析并从小到大排序

    file_records = []

    for f in all_files:
        dt, label = parse_file_date(f.name)

        file_records.append({"path": f, "date_obj": dt, "label": label, "name": f.name})

    file_records.sort(key=lambda x: x["date_obj"])

    print("\n📅 检测到以下历史文件（已按时间先后排序）：")

    for idx, rec in enumerate(file_records, 1):
        print(f"   [{idx}] {rec['name']}  --> 对应日期标签: {rec['label']}")

    latest_record = file_records[-1]

    print(f"\n🎯 选定最新基准文件: 【{latest_record['name']}】 (日期标签: {latest_record['label']})\n")

    # 4. 逐个文件读取，记录 Email 轨迹

    # email_info = {

    #     clean_email: {

    #         'name': 最新人名,

    #         'original_email': 原始邮箱显示,

    #         'seen_dates': set(labels),

    #         'first_seen': label,

    #         'last_seen': label,

    #         'last_file_idx': 出现的最后文件索引

    #     }

    # }

    email_info = {}

    for file_idx, rec in enumerate(file_records):

        try:

            # 统一当成纯文本读取，避免被格式转换干扰

            df = pd.read_excel(rec["path"], dtype=object)

        except Exception as e:

            print(f"⚠️ 读取文件 {rec['name']} 失败，跳过: {e}")

            continue

        # 动态容错匹配 Name 与 Email 列（不区分大小写、去除空格）

        col_map = {str(c).strip().lower(): c for c in df.columns}

        name_col = col_map.get("name")

        email_col = col_map.get("email")

        if not email_col:
            print(f"⚠️ 警告：文件 {rec['name']} 中未找到 'Email' 列，跳过该文件！")

            continue

        for _, row in df.iterrows():

            raw_email = row[email_col]

            clean_email_key = clean_str(raw_email).lower()

            if not clean_email_key:
                continue

            raw_name = row[name_col] if name_col else ""

            clean_name_val = clean_str(raw_name)

            if clean_email_key not in email_info:

                email_info[clean_email_key] = {

                    "name": clean_name_val,

                    "original_email": clean_str(raw_email),

                    "first_seen": rec["label"],

                    "last_seen": rec["label"],

                    "last_file_idx": file_idx,

                    "seen_files": [rec["label"]],

                }

            else:

                # 更新最新的姓名和最后出现日期

                if clean_name_val:
                    email_info[clean_email_key]["name"] = clean_name_val

                email_info[clean_email_key]["last_seen"] = rec["label"]

                email_info[clean_email_key]["last_file_idx"] = file_idx

                email_info[clean_email_key]["seen_files"].append(rec["label"])

    # 5. 获取最新基准文件中的所有 Email 集合

    latest_emails = set()

    try:

        latest_df = pd.read_excel(latest_record["path"], dtype=object)

        latest_col_map = {str(c).strip().lower(): c for c in latest_df.columns}

        target_email_col = latest_col_map.get("email")

        if target_email_col:

            for em in latest_df[target_email_col].dropna():

                c_em = clean_str(em).lower()

                if c_em:
                    latest_emails.add(c_em)

    except Exception as e:

        print(f"❌ 读取最新文件失败: {e}")

        return

    # 6. 比对：筛选不在最新文件中、但曾经出现过的记录

    missing_records = []

    total_history_count = len(email_info)

    for clean_email_key, info in email_info.items():

        if clean_email_key not in latest_emails:

            # 计算被删除日期：取最后一次出现之后的下一个文件的日期

            last_idx = info["last_file_idx"]

            if last_idx + 1 < len(file_records):

                deleted_date = file_records[last_idx + 1]["label"]

            else:

                # 如果最后一次出现就是最新文件，但在最新文件中没有，以最新日期为删除点

                deleted_date = latest_record["label"]

            missing_records.append(

                {

                    "Name": info["name"],

                    "Email": info["original_email"],

                    "首次出现日期": info["first_seen"],

                    "最后在籍日期": info["last_seen"],

                    "被删除日期": deleted_date,

                    "历史出现次数": len(set(info["seen_files"])),

                }

            )

    print("-" * 65)

    print(f"📊 比对结果汇总：")

    print(f"• 历史累计出现总独立邮箱数: {total_history_count}")

    print(f"• 最新日期 [{latest_record['label']}] 现存邮箱数: {len(latest_emails)}")

    print(f"• 最新日期中已不存在（被删除/流失）人数: {len(missing_records)}")

    # 7. 导出至新 Excel

    if missing_records:

        out_df = pd.DataFrame(missing_records)

        # 按“被删除日期”降序排列

        out_df.sort_values(by=["被删除日期", "Name"], ascending=[False, True], inplace=True)

        output_path = folder_path / f"已删除人员明细_以最新日期{latest_record['label']}为基准.xlsx"

        out_df.to_excel(output_path, index=False)

        print(f"\n✅ 已成功生成结果 Excel 文件！\n💾 保存路径: {output_path}")

    else:

        print(f"\n✅ 所有历史出现过的人员在最新日期 [{latest_record['label']}] 中均存在，没有被删除的人员！")

    print("=" * 65)


if __name__ == "__main__":
    main()
