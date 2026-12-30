from datetime import datetime
import os
import pandas as pd


def process_resources():
    # 获取用户输入的文件夹路径并去除前后引号和空格
    folder_path = input("请输入包含Excel文件的文件夹路径: ").strip().strip('"\'')

    source_file = os.path.join(folder_path, "Resources_QA.xlsx")
    if not os.path.exists(source_file):
        print(f"错误: 未在路径下找到源文件 {source_file}")
        return

    sheet_name = "Onboarding External QA"

    try:
        # 读取指定工作表
        df = pd.read_excel(source_file, sheet_name=sheet_name)
    except Exception as e:
        print(f"读取工作表 '{sheet_name}' 失败: {e}")
        return

    # 创建以当前时间命名的输出子文件夹 (格式: YYYYMMDD_HHMMSS)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_folder = os.path.join(folder_path, timestamp)
    os.makedirs(output_folder, exist_ok=True)
    print(f"已创建输出文件夹: {output_folder}")

    # 构建列名映射字典（忽略大小写与首尾空格）
    col_lookup = {str(col).strip().lower(): col for col in df.columns}

    # 提取/补齐数据的辅助函数：保证新表保留指定列及顺序，原表没有的列保留列名且内容为空
    def extract_or_create_columns(source_df, target_columns):
        result_df = pd.DataFrame(index=source_df.index)
        missing_cols = []

        for col in target_columns:
            key = col.strip().lower()
            if key in col_lookup:
                # 找到对应列，保留原列数据
                result_df[col] = source_df[col_lookup[key]]
            else:
                # 原表未找到，保留列名，值设为空
                result_df[col] = None
                missing_cols.append(col)

        if missing_cols:
            print(
                f"提示: 原表未找到以下列，已在新表中保留列名（内容为空）: {missing_cols}"
            )

        return result_df

    # 1. 处理 resource import.xlsx
    target_cols_resource = [
        "PM Owner",
        "PC Assigned",
        "Origin",
        "Name",
        "Email",
        "Locale",
        "DSID",
        "v-alias",
        "OF ID",
        "OF 2.0 ID",
        "Comments",
        "Approved for VCG",
        "Survey Send to resource",
        "Available hours",
    ]

    print("\n--- 正在生成 resource import.xlsx ---")
    df_resource = extract_or_create_columns(df, target_cols_resource)
    resource_out_path = os.path.join(output_folder, "resource import.xlsx")
    df_resource.to_excel(resource_out_path, index=False)
    print(f"成功保存至: {resource_out_path}")

    # 2. 处理 users import.xlsx
    target_cols_users = ["Name", "email"]

    print("\n--- 正在生成 users import.xlsx ---")
    df_users = extract_or_create_columns(df, target_cols_users)

    # 在第三列添加 Role 列，若数据表有行则全部填充为 "Resource"
    # 如果原表数据行数为 0，添加一列空的 Role
    if len(df_users) > 0:
        df_users["Role"] = "Resource"
    else:
        df_users["Role"] = pd.Series(dtype=object)

    users_out_path = os.path.join(output_folder, "users import.xlsx")
    df_users.to_excel(users_out_path, index=False)
    print(f"成功保存至: {users_out_path}")

    print("\n全部处理完成！")


if __name__ == "__main__":
    process_resources()