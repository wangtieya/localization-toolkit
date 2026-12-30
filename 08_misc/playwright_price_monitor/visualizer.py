# visualizer.py
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import os

# 设置Matplotlib支持中文显示
plt.rcParams['font.sans-serif'] = ['SimHei']  # Windows/Linux: SimHei, macOS: PingFang SC
plt.rcParams['axes.unicode_minus'] = False


def plot_product_trends(filename: str = "monitored_products.csv"):
    """
    读取监控数据并为每个产品绘制关键指标（浏览、想要、收藏）的时间趋势图。
    """
    if not os.path.exists(filename):
        print(f"数据文件 {filename} 不存在，无法绘图。")
        return

    df = pd.read_csv(filename)
    df['timestamp'] = pd.to_datetime(df['timestamp'])

    # 为每个独立的产品URL生成一张图表
    for url, group in df.groupby('url'):
        product_name = group['product_name'].iloc[0]
        # 文件名不能包含非法字符，做简单处理
        safe_product_name = "".join([c for c in product_name if c.isalnum() or c in (' ', '-')]).rstrip()

        plt.figure(figsize=(12, 7))
        sns.set_style("whitegrid")

        # 绘制三条线：浏览、想要、收藏
        plt.plot(group['timestamp'], group['views'], marker='o', linestyle='-', label='浏览数')
        plt.plot(group['timestamp'], group['wants'], marker='s', linestyle='--', label='想要数')
        plt.plot(group['timestamp'], group['favorites'], marker='^', linestyle=':', label='收藏数')

        plt.title(f'产品监控趋势: {product_name[:30]}...', fontsize=16)
        plt.xlabel('日期', fontsize=12)
        plt.ylabel('数量', fontsize=12)
        plt.legend()
        plt.xticks(rotation=45)
        plt.tight_layout()  # 自动调整布局

        # 保存图表
        chart_filename = f"chart_{safe_product_name}.png"
        plt.savefig(chart_filename)
        print(f"已生成图表: {chart_filename}")
        plt.close()

