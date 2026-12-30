import os
import pandas as pd
from pathlib import Path

# 需要提取的目标语言列
TARGET_LANGS = ["DE", "FR", "ZH-T"]

def process_excel_files(folder_path: str):
    folder = Path(folder_path).expanduser().resolve()
    if not folder.exists() or not folder.is_dir():
        print("文件夹路径无效，请检查后重新运行。")
        return

    # 支持的 Excel 后缀
    excel_files = list(folder.glob("*.xlsx")) + list(folder.glob("*.xls"))
    if not excel_files:
        print(f"在 {folder} 中未找到任何 Excel 文件。")
        return

    print(f"找到 {len(excel_files)} 个 Excel 文件，开始处理...\n")

    # 为每种语言准备一个列表，用来收集数据
    collected = {lang: [] for lang in TARGET_LANGS}

    for file_path in excel_files:
        try:
            # 读取所有 sheet（默认读取第一个 sheet，如需全部可改 engine 逻辑）
            xl = pd.ExcelFile(file_path)
            # 这里只处理第一个 sheet，如需处理全部 sheet 可取消下面注释并循环
            df = pd.read_excel(file_path, sheet_name=0, dtype=str)  # 全部按字符串读，避免数字被转成 float
            # 如果想处理所有 sheet，改成：
            # for sheet_name in xl.sheet_names:
            #     df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)
            #     ... 下面逻辑放进循环

            # 清理列名（去空格、统一大小写）
            df.columns = df.columns.astype(str).str.strip()

            # 必须有 EN 列才处理
            if "EN" not in df.columns:
                print(f"跳过（无 EN 列）: {file_path.name}")
                continue

            # PhraseID 列（可选）
            has_phrase_id = "PhraseID" in df.columns

            for lang in TARGET_LANGS:
                if lang not in df.columns:
                    continue  # 这个文件没有该语言列，跳过

                # 只保留有翻译内容的行（翻译列非空）
                mask = df[lang].notna() & (df[lang].str.strip() != "")
                sub = df.loc[mask, ["EN", lang]].copy()

                if has_phrase_id:
                    sub.insert(0, "PhraseID", df.loc[mask, "PhraseID"].values)
                else:
                    sub.insert(0, "PhraseID", "")

                # 重命名语言列为标准名（避免大小写问题）
                sub.columns = ["PhraseID", "EN", lang]

                # 去除完全空的行
                sub = sub.dropna(how="all")
                if not sub.empty:
                    collected[lang].append(sub)
                    print(f"  {file_path.name} → {lang}: 提取 {len(sub)} 行")

        except Exception as e:
            print(f"处理失败 {file_path.name}: {e}")

    # 合并并保存每种语言的结果
    output_dir = folder / "merged_translations"
    output_dir.mkdir(exist_ok=True)

    for lang, dfs in collected.items():
        if not dfs:
            print(f"\n{lang} 没有任何数据，跳过生成。")
            continue

        merged = pd.concat(dfs, ignore_index=True)
        # 再次清理空值
        merged["PhraseID"] = merged["PhraseID"].fillna("").astype(str).str.strip()
        merged["EN"] = merged["EN"].fillna("").astype(str).str.strip()
        merged[lang] = merged[lang].fillna("").astype(str).str.strip()

        # 去掉 EN 和翻译都为空的行
        merged = merged[~((merged["EN"] == "") & (merged[lang] == ""))]

        out_file = output_dir / f"{lang}_merged.xlsx"
        merged.to_excel(out_file, index=False)
        print(f"\n已生成: {out_file}  （共 {len(merged)} 行）")

    print("\n全部处理完成！")

if __name__ == "__main__":
    folder_input = input("请输入包含 Excel 文件的文件夹路径: ").strip()
    process_excel_files(folder_input)