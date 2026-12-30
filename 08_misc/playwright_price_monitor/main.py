# main.py
import schedule
import time
from scraper import fetch_product_details
from data_handler import save_data_to_csv
from visualizer import plot_product_trends

# --- 配置区 ---
# 1. 定义你要监控的闲鱼产品链接列表
PRODUCT_URLS = [
    "<PRODUCT_URL>",
    # 在这里添加更多你想要监控的链接...
    # "<PRODUCT_URL>",
]

# 2. 定义浏览器用户数据目录（用于保存登录状态）
#    建议使用绝对路径，例如 "C:/Users/YourUser/xianyu_playwright_data"
#    程序会自动创建这个目录
USER_DATA_DIR = "./xianyu_playwright_data"

# 3. 定义数据文件名和图表文件名
DATA_FILE = "monitored_products.csv"


def monitoring_job():
    """定义一个完整的监控任务"""
    print(f"--- 开始执行每日监控任务: {time.strftime('%Y-%m-%d %H:%M:%S')} ---")

    # 1. 遍历URL列表，抓取数据并保存
    for url in PRODUCT_URLS:
        product_data = fetch_product_details(url, USER_DATA_DIR)
        if product_data:
            save_data_to_csv(product_data, DATA_FILE)
        time.sleep(5)  # 友好抓取，每次抓取后暂停几秒

    # 2. 所有数据抓取完毕后，生成最新的BI图表
    print("\n--- 开始生成BI图表 ---")
    plot_product_trends(DATA_FILE)

    print(f"--- 本次监控任务完成: {time.strftime('%Y-%m-%d %H:%M:%S')} ---\n")


# --- 任务调度 ---
if __name__ == "__main__":
    print("监控程序已启动。")

    # 首次运行时，可以取消下面的注释来立即执行一次任务，方便调试
    monitoring_job()

    # 设置定时任务：每天的10:30执行一次
    schedule.every().day.at("10:30").do(monitoring_job)

    # 如果你想每隔几小时执行一次，可以这样设置：
    # schedule.every(4).hours.do(monitoring_job)

    print("已设置定时任务，将在每天10:30执行。")

    while True:
        schedule.run_pending()
        time.sleep(1)

