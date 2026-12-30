import re
import pandas as pd
from pathlib import Path
from datetime import datetime


# ====================== 合法标签规则 ======================
def is_legal_tag(tag: str) -> bool:
    """
    判断单个 tag 是否合法
    合法规则：
    - <NE> </NE>
    - <NE:任意内容> </NE:任意内容>
    - <PName> </PName>
    """
    tag = tag.strip()

    # 精确匹配的空标签
    if tag in {'<NE></NE>', '<NE:name></NE:name>', '<PName></PName>'}:
        return True

    # 合法的开始标签
    if re.fullmatch(r'<NE(:\w+)?>', tag):  # <NE> 或 <NE:xxx>
        return True
    if re.fullmatch(r'<PName>', tag):
        return True

    # 合法的结束标签
    if re.fullmatch(r'</NE(:\w+)?>', tag):  # </NE> 或 </NE:xxx>
        return True
    if re.fullmatch(r'</PName>', tag):
        return True

    return False


def find_invalid_tags(text):
    """返回单元格中所有非法的 tag"""
    if pd.isna(text) or not isinstance(text, str) or not text.strip():
        return []

    # 匹配所有 <...> 内容（包括开始标签和结束标签）
    tags = re.findall(r'<[^>]+>', text)

    invalid_tags = [tag for tag in tags if not is_legal_tag(tag)]
    return invalid_tags


# ====================== 主程序 ======================
def main():
    folder_path = input("\n请输入要检查的文件夹路径: ").strip().strip('"')
    path = Path(folder_path)

    if not path.exists() or not path.is_dir():
        print("❌ 路径不存在或不是有效文件夹！")
        return

    results = []
    excel_files = []
    for ext in ['*.xlsx', '*.xls']:
        excel_files.extend(path.glob(ext))
        excel_files.extend(path.glob(ext.upper()))

    print(f"\n开始检查 {len(excel_files)} 个 Excel 文件...\n")

    for file_path in excel_files:
        try:
            xl = pd.ExcelFile(file_path)
            for sheet_name in xl.sheet_names:
                df = xl.parse(sheet_name, header=None)

                for row_idx in range(len(df)):
                    for col_idx, col_letter in [(1, 'B'), (2, 'C')]:
                        if col_idx >= df.shape[1]:
                            continue

                        cell_value = df.iloc[row_idx, col_idx]
                        invalid_tags = find_invalid_tags(cell_value)

                        if invalid_tags:
                            results.append({
                                '文件名': file_path.name,
                                'Sheet': sheet_name,
                                '行号': row_idx + 1,
                                '列': col_letter,
                                '单元格内容': str(cell_value).strip(),
                                '非法Tag数量': len(invalid_tags),
                                '非法Tag列表': ' | '.join(invalid_tags),
                            })
        except Exception as e:
            print(f"读取失败 {file_path.name}：{e}")

    # ====================== 输出 ======================
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_file = path / f"Tag检查结果_{timestamp}.xlsx"

    if results:
        df_result = pd.DataFrame(results)
        df_result = df_result[[
            '文件名', 'Sheet', '行号', '列',
            '非法Tag数量', '非法Tag列表', '单元格内容'
        ]]

        df_result.to_excel(output_file, index=False)
        print(f"\n✅ 检查完成！共发现 {len(results)} 处【非法】Tag")
        print(f"📊 结果已保存至：{output_file}")
        print("\n各文件异常统计：")
        print(df_result['文件名'].value_counts())
    else:
        summary = pd.DataFrame([{
            '检查时间': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            '检查结果': '全部正常',
            '说明': '未发现除 <NE>系列 和 <PName> 之外的非法标签'
        }])
        summary.to_excel(output_file, index=False)
        print(f"\n✅ 检查完成！所有文件均正常，未发现非法 Tag！")
        print(f"结果文件：{output_file}")


if __name__ == "__main__":
    main()
