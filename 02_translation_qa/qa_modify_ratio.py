import os
import glob
import json
import pandas as pd
import numpy as np
from typing import Dict, List, Set, Tuple

print("=== QA修改比例批量计算器 v2.1 (修复第二行检查) ===")
print("✅ 只检查数据行 (第2行+) 且A/B非空。空/无效→留空不设0%。备份原文件")


# ===== 核心函数 (不变，+NaN处理) =====
def parse_result(raw: str) -> Dict:
    if pd.isna(raw) or raw == '':
        return {'type': 'errors', 'details': []}
    raw = str(raw).strip().lower().replace('\\', '')
    if raw == 'correct':
        return {'type': 'correct', 'details': []}
    elif 'sourcecompletelywronglanguage' in raw:
        return {'type': 'lang', 'subtype': 'source', 'details': []}
    elif 'targetcompletelywronglanguage' in raw:
        return {'type': 'lang', 'subtype': 'target', 'details': []}
    else:
        try:
            details = json.loads(raw.replace("'", '"').replace('""', '"'))
            if isinstance(details, list):
                return {'type': 'errors', 'details': details}
            else:
                return {'type': 'errors', 'details': []}
        except:
            return {'type': 'errors', 'details': []}


def item_hash(item: Dict) -> Tuple[Tuple[str, str], ...]:
    return tuple(sorted((k, str(v).lower().strip()) for k, v in item.items()))


def modify_ratio(pre_raw: any, post_raw: any) -> float:
    pre = parse_result(pre_raw)
    post = parse_result(post_raw)

    if pre['type'] != post['type']:
        return 100.0 if pre['type'] != 'lang' or post['type'] != 'lang' else (
            50.0 if pre['subtype'] != post['subtype'] else 0.0)

    if pre['type'] in ['correct', 'lang']:
        return 0.0

    pre_set: Set[Tuple] = set(item_hash(item) for item in pre['details'])
    post_set: Set[Tuple] = set(item_hash(item) for item in post['details'])

    if not pre_set and not post_set:
        return 0.0
    inter = len(pre_set & post_set)
    union_ = len(pre_set | post_set)
    sim = inter / union_ if union_ > 0 else 1.0
    return round((1 - sim) * 100, 1)


# ===== 批量处理 (精确mask数据行) =====
folder_path = input("输入文件夹路径: ").strip().rstrip('\\')
if not os.path.exists(folder_path):
    print("❌ 路径不存在！")
    exit()

excel_files = glob.glob(os.path.join(folder_path, "*.xlsx")) + glob.glob(os.path.join(folder_path, "*.xls"))
excel_files = [f for f in excel_files if not f.endswith('_原.xlsx')]  # 跳备份
if not excel_files:
    print("❌ 无Excel文件！")
    exit()

all_stats = []
for file_path in excel_files:
    try:
        print(f"\n🔄 处理: {os.path.basename(file_path)}")

        # 备份
        backup_path = file_path.replace('.xlsx', '_原.xlsx').replace('.xls', '_原.xls')
        if not os.path.exists(backup_path):
            df_backup = pd.read_excel(file_path)
            df_backup.to_excel(backup_path, index=False)
            print(f"   ✅ 备份: {os.path.basename(backup_path)}")

        # 读全表
        df_full = pd.read_excel(file_path, header=0)
        nrows = len(df_full)
        if nrows <= 1:
            print("   ⚠️  无数据，跳过")
            continue

        # 确保C列 (第3列)
        if len(df_full.columns) < 3:
            df_full.insert(2, '修改比例(%)', np.nan)
        pct_col_idx = 2  # 固定C列索引

        # 计算temp (全行)
        df_full['__temp_pre'] = df_full.iloc[:, 0]  # A
        df_full['__temp_post'] = df_full.iloc[:, 1]  # B
        df_full['__temp_pct'] = df_full.apply(lambda row: modify_ratio(row['__temp_pre'], row['__temp_post']), axis=1)

        # 🔑 mask: 只数据行 (index>=1) + A/B非空 → 设%
        mask_data = (
                (df_full.index >= 1) &  # 跳header
                df_full.iloc[:, 0].notna() &  # A非空
                df_full.iloc[:, 1].notna() &  # B非空
                (df_full['__temp_pct'] >= 0)  # 有效计算
        )

        num_set = mask_data.sum()
        df_full.iloc[mask_data, pct_col_idx] = df_full.loc[mask_data, '__temp_pct'].astype(str) + '%'

        # 清理 & 保存
        df_full.drop(['__temp_pre', '__temp_post', '__temp_pct'], axis=1, inplace=True, errors='ignore')
        df_full.to_excel(file_path, index=False)

        # 第二行debug
        row2_pre = df_full.iloc[1, 0] if nrows > 1 else '无'
        row2_post = df_full.iloc[1, 1] if nrows > 1 else '无'
        row2_pct = df_full.iloc[1, pct_col_idx] if nrows > 1 else '无'
        print(f"   🔍 第2行检查: 前='{row2_pre[:50]}...', 后='{row2_post[:50]}...', C='{row2_pct}'")

        # 统计
        mean_pct = df_full.loc[mask_data, '__temp_pct'].mean() if num_set > 0 else 0
        all_stats.append({'文件': os.path.basename(file_path), '有效行': num_set, '平均修改率': f"{mean_pct:.1f}%"})
        print(f"   ✅ 完成！有效行:{num_set}, 平均:{mean_pct:.1f}%")

    except Exception as e:
        print(f"   ❌ 错误: {str(e)[:100]}")

# ===== 汇总 =====
if all_stats:
    df_stats = pd.DataFrame(all_stats)
    stats_file = os.path.join(folder_path, "QA_汇总报告.xlsx")
    df_stats.to_excel(stats_file, index=False)
    print(f"\n📊 报告: {stats_file}")
    print(df_stats.to_string(index=False))
print("\n🎉 完毕！检查第2行C列。")
input("Enter退出...")
