# data_handler.py
import pandas as pd
import os
from datetime import datetime


def save_data_to_csv(data: dict, filename: str = "monitored_products.csv"):
    """
    将单条商品数据追加到CSV文件中。
    :param data: 包含商品信息的字典
    :param filename: CSV文件名
    """
    if not data:
        return

    # 添加时间戳
    data['timestamp'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # 将单条数据转换为DataFrame
    new_df = pd.DataFrame([data])

    if not os.path.exists(filename):
        # 如果文件不存在，直接写入并包含表头
        new_df.to_csv(filename, index=False, encoding='utf-8-sig')
        print(f"创建新文件 {filename} 并保存数据。")
    else:
        # 如果文件已存在，以追加模式写入，不包含表头
        new_df.to_csv(filename, mode='a', header=False, index=False, encoding='utf-8-sig')
        print(f"数据已追加到 {filename}。")

