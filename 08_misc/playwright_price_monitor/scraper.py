# scraper.py
import re
import time
from playwright.sync_api import sync_playwright, TimeoutError


def clean_text(text):
    """辅助函数：清理文本并提取数字"""
    if not text:
        return 0
    # 使用正则表达式找到所有数字
    numbers = re.findall(r'\d+\.?\d*', text)
    if numbers:
        # 处理万、w等单位
        if '万' in text or 'w' in text.lower():
            return int(float(numbers[0]) * 10000)
        return int(float(numbers[0]))
    return 0


def fetch_product_details(url: str, user_data_dir: str):
    """
    使用Playwright抓取指定闲鱼商品页面的详细信息。
    :param url: 商品链接
    :param user_data_dir: 保存浏览器登录状态的目录
    :return: 包含商品信息的字典，失败则返回None
    """
    with sync_playwright() as p:
        # 启动一个持久化的浏览器上下文，它会加载并保存cookie
        context = p.chromium.launch_persistent_context(
            user_data_dir,
            headless=False,  # 建议调试时设为False，可以看到浏览器操作
            user_agent='Mozilla/5.0 (iPhone; CPU iPhone OS 13_2_3 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/13.0.3 Mobile/15E148 Safari/604.1',
            viewport={'width': 375, 'height': 812},  # 模拟手机
            java_script_enabled=True
        )
        page = context.new_page()

        try:
            print(f"正在访问: {url}")
            page.goto(url, wait_until='domcontentloaded', timeout=60000)

            # 首次运行时，如果headless=False，请在此处手动扫码登录
            time.sleep(20) # 留出20秒扫码登录时间

            # --- 等待关键元素加载 ---
            # 等待商品标题出现
            page.wait_for_selector('//div[contains(@class, "ItemHeader--title--")]', timeout=30000)

            # --- 开始提取数据 ---
            # 产品名称
            product_name = page.locator('//div[contains(@class, "ItemHeader--title--")]').inner_text()

            # 卖家信息
            seller_name = page.locator('//span[contains(@class, "UserNick--nick--")]').inner_text()

            # 浏览数、想要数、收藏数
            # 注意：闲鱼的类名可能会变化，如果失效，需要F12检查网页更新
            stats_text = page.locator('//div[contains(@class, "ItemHeader--itemStatus--")]').inner_text()

            views = clean_text(
                re.search(r'(\d+\.?\w*)\s*人浏览', stats_text) or re.search(r'(\d+\.?\w*)\s*次浏览', stats_text).group(
                    1) if re.search(r'(\d+\.?\w*)\s*次?浏览', stats_text) else "0")
            wants = clean_text(
                re.search(r'(\d+\.?\w*)\s*人想要', stats_text).group(1) if re.search(r'(\d+\.?\w*)\s*人想要',
                                                                                     stats_text) else "0")

            # 收藏数可能不在同一个地方，需要单独定位
            # 这是一个示例选择器，实际可能需要调整
            try:
                fav_count_text = page.locator('//span[contains(text(), "收藏")]/preceding-sibling::span').inner_text()
                favorites = clean_text(fav_count_text)
            except TimeoutError:
                # 如果找不到，可能是在其他位置或为0
                favorites = 0

            # 库存数 (闲鱼通常不直接显示库存，默认为1，除非是多库存商品)
            stock = 1  # 默认值

            product_data = {
                "product_name": product_name.strip(),
                "seller_name": seller_name.strip(),
                "views": views,
                "favorites": favorites,
                "wants": wants,
                "stock": stock,
                "url": url
            }

            print(f"成功提取数据: {product_data}")
            return product_data

        except TimeoutError:
            print(f"错误：访问 {url} 超时或找不到关键元素。可能需要登录或页面结构已改变。")
            return None
        except Exception as e:
            print(f"提取数据时发生未知错误: {e}")
            return None
        finally:
            context.close()

