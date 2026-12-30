import os
import pandas as pd
import json


def process_excel_files(folder_path):
    excel_files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls'))]

    for file_name in excel_files:
        file_path = os.path.join(folder_path, file_name)
        df = pd.read_excel(file_path)

        # 步骤1：当P列内容为指定值时清空G-L列
        if len(df.columns) > 15:  # 确保有P列（第16列）
            mask = df.iloc[:, 15].isin(['Not translated into target language', 'Source in wrong language'])
            # 清空G-L列（第7-12列）
            for col_idx in range(6, 12):
                if col_idx < len(df.columns):
                    df.iloc[mask, col_idx] = ''

        # 步骤2：当G列为[]时清空H列
        if len(df.columns) > 6:  # 确保有G列（第7列）
            mask_g_empty = df.iloc[:, 6] == '[]'
            if len(df.columns) > 7:  # 确保有H列（第8列）
                df.iloc[mask_g_empty, 7] = ''

        # 步骤3：修改source error的severity为minor
        if len(df.columns) > 6:  # 确保有G列
            for idx in range(len(df)):
                g_value = df.iloc[idx, 6]
                if pd.notna(g_value) and g_value != '[]' and isinstance(g_value, str):
                    try:
                        data = json.loads(g_value)
                        if isinstance(data, list):
                            modified = False
                            for item in data:
                                if isinstance(item, dict) and item.get('category') == 'source error':
                                    item['severity'] = 'minor'
                                    modified = True
                            if modified:
                                df.iloc[idx, 6] = json.dumps(data, ensure_ascii=False)
                    except:
                        pass

        # 步骤4：只提取同时包含source error和其他错误类型的数据
        q_data = [''] * len(df)  # 初始化Q列为空
        if len(df.columns) > 6:  # 确保有G列
            for idx in range(len(df)):
                g_value = df.iloc[idx, 6]
                if pd.notna(g_value) and g_value != '[]' and isinstance(g_value, str):
                    try:
                        data = json.loads(g_value)
                        source_errors = []
                        other_errors = []

                        if isinstance(data, list) and len(data) >= 2:
                            has_source_error = False
                            has_other_error = False

                            for item in data:
                                if isinstance(item, dict) and 'span' in item:
                                    span = item.get('span', '')
                                    if item.get('category') == 'source error':
                                        source_errors.append(str(span))
                                        has_source_error = True
                                    else:
                                        other_errors.append(str(span))
                                        has_other_error = True

                            # 只有当同时包含source error和其他错误类型时才提取
                            if has_source_error and has_other_error:
                                result = f"[Source error: {'/'.join(source_errors)}, Other error: {'/'.join(other_errors)}]"
                                q_data[idx] = result

                    except:
                        pass

            # 将结果写入固定列名"Source error&other error"
            if 'Source error&other error' in df.columns:
                # 如果列已存在，更新数据
                df['Source error&other error'] = q_data
            else:
                # 如果列不存在，创建新列
                df['Source error&other error'] = q_data

        # 步骤5：删除F，M，N，O列（第5, 12, 13, 14列）
        columns_to_delete = []
        # F列（第5列）
        if len(df.columns) > 5:
            columns_to_delete.append(df.columns[5])
        # M列（第12列）
        if len(df.columns) > 12:
            columns_to_delete.append(df.columns[12])
        # N列（第13列）
        if len(df.columns) > 13:
            columns_to_delete.append(df.columns[13])
        # O列（第14列）
        if len(df.columns) > 14:
            columns_to_delete.append(df.columns[14])

        # 删除列
        df = df.drop(columns=columns_to_delete, errors='ignore')

        # 步骤6：所有单元格左对齐
        # 使用ExcelWriter来设置单元格格式
        with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Sheet1')

            # 获取工作表并设置左对齐
            worksheet = writer.sheets['Sheet1']
            for row in worksheet.iter_rows():
                for cell in row:
                    cell.alignment = cell.alignment.copy(horizontal='left')

        print(f"处理完成: {file_name}")


if __name__ == "__main__":
    folder_path = input("请输入文件夹路径: ").strip().strip('"\'')
    process_excel_files(folder_path)
    print("所有文件处理完成！")
