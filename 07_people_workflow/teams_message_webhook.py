import os
import time
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# 1. Webhook URL 从环境变量 POWER_AUTOMATE_WEBHOOK_URL 读取
POWER_AUTOMATE_WEBHOOK_URL = os.environ.get("POWER_AUTOMATE_WEBHOOK_URL", "")

# 2. 接收人列表
RECIPIENTS_FILE = "recipients.txt"  # 每行一个邮箱，文件与脚本放在同一目录


def load_recipients(path: str = RECIPIENTS_FILE) -> list:
    if not os.path.exists(path):
        print(f"未找到收件人文件: {path}")
        return []
    with open(path, "r", encoding="utf-8") as f:
        return [line.strip() for line in f if "@" in line]


RECIPIENTS = load_recipients()

MESSAGE_TEXT = (
    "Hello, this is a reminder regarding your pending certification. "
    "If you have any questions, please feel free to contact me."
)


# 3. 创建带有自动重试机制的请求 Session
def get_robust_session():
    session = requests.Session()
    # 当遇到网络波动或 SSL 中断时，自动重试 3 次
    retries = Retry(
        total=3,
        backoff_factor=1,  # 失败后等待 1秒、2秒、4秒 再重试
        status_forcelist=[500, 502, 503, 504]
    )
    adapter = HTTPAdapter(max_retries=retries)
    session.mount("https://", adapter)
    return session


def send_batch_messages():
    headers = {
        "Content-Type": "application/json",
        "Connection": "close"  # 关键：每次请求后关闭连接，避免 SSLEOFError 协议冲突
    }

    session = get_robust_session()

    for email in RECIPIENTS:
        payload = {
            "email": email,
            "message": MESSAGE_TEXT
        }

        try:
            # 设置 timeout 避免无限等待
            response = session.post(POWER_AUTOMATE_WEBHOOK_URL, json=payload, headers=headers, timeout=15)

            if response.status_code in [200, 202]:
                print(f"✅ 已成功向 {email} 发送 Teams 消息")
            else:
                print(f"❌ 发送失败 [{email}]: 状态码 {response.status_code}, 响应: {response.text}")
        except Exception as e:
            print(f"⚠️ 请求发生异常 [{email}]: {e}")

        # 建议每次发送完间隔 2 秒
        time.sleep(2)


if __name__ == "__main__":
    send_batch_messages()