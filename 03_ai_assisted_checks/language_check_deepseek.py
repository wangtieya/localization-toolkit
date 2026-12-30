import os
import pandas as pd
import requests
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

# DeepSeek API Keys
# API 密钥从环境变量读取，多个 key 用英文逗号分隔，例如：
#   set DEEPSEEK_API_KEYS=key1,key2      (Windows CMD)
#   $env:DEEPSEEK_API_KEYS="key1,key2"   (PowerShell)
API_KEYS = [k.strip() for k in os.environ.get("DEEPSEEK_API_KEYS", "").split(",") if k.strip()]

# 语言代码映射
LANGUAGE_MAP = {
    'zh': '简体中文', 'en': '英语', 'es': '拉丁西班牙语', 'fr': '法语',
    'de': '德语', 'it': '意大利语', 'pt': '巴西葡萄牙语', 'ar': '阿拉伯语',
    'ru': '俄语', 'tr': '土耳其语', 'id': '印度尼西亚语', 'vi': '越南语',
    'ko': '韩语', 'ja': '日语', 'th': '泰语', 'hi': '印地语',
    'nl': '荷兰语', 'he': '希伯来语'
}


class DeepSeekChecker:
    def __init__(self, api_keys):
        self.api_keys = api_keys
        self.key_index = 0
        self.lock = threading.Lock()

    def get_next_key(self):
        with self.lock:
            key = self.api_keys[self.key_index % len(self.api_keys)]
            self.key_index += 1
            return key

    def check_language_batch(self, texts, target_language):
        """使用单个API密钥检查一批文本"""
        prompt = self.build_prompt(texts, target_language)
        key = self.get_next_key()

        try:
            response = requests.post(
                "https://api.deepseek.com/v1/chat/completions",
                headers={
                    "Authorization": f"Bearer {key}",
                    "Content-Type": "application/json"
                },
                json={
                    "model": "deepseek-chat",
                    "messages": [{"role": "user", "content": prompt}],
                    "temperature": 0,
                    "max_tokens": 2000
                },
                timeout=120
            )
            response.raise_for_status()
            return response.json()["choices"][0]["message"]["content"]
        except Exception as e:
            print(f"API调用失败 (密钥: {key[-8:]}): {str(e)}")
            return f"API Error: {str(e)}"

    def build_prompt(self, texts, target_language):
        """构建提示词"""
        numbered_texts = "\n".join(f"{i + 1}. {text}" for i, text in enumerate(texts))

        return f"""请严格检查以下文本是否为{target_language}。规则：
1. 只有整句话完全不是{target_language}时才回答"No"
2. 只要包含任何{target_language}字符、词汇或语法结构，都回答空字符串
3. 数字、符号、表情、品牌名、网址等不影响判断
4. 混合语言时，只要包含{target_language}就回答空字符串

请严格按以下格式逐行回答（每行对应一个文本，只包含序号和结果）：
1. 
2. 
3. 
...

文本列表：
{numbered_texts}"""


def parse_response(response, count):
    """解析API响应"""
    lines = [line.strip() for line in response.split('\n') if line.strip()]
    results = []

    for i in range(count):
        found = False
        for line in lines:
            # 匹配格式: "1. No" 或 "1.No" 或 "1) No" 等
            if (line.startswith(f"{i + 1}.") or
                    line.startswith(f"{i + 1})") or
                    line.startswith(f"{i + 1} ")):
                content = line.split('.', 1)[-1] if '.' in line else line.split(')', 1)[-1]
                content = content.strip().lower()
                if content == "no":
                    results.append("No")
                else:
                    results.append("")
                found = True
                break

        if not found:
            results.append("")

    return results


def check_single_batch(args):
    """单个批次的检查任务"""
    batch_texts, target_language, checker = args
    response = checker.check_language_batch(batch_texts, target_language)
    return parse_response(response, len(batch_texts))


def process_csv_file(file_path):
    """处理单个CSV文件"""
    try:
        # 读取CSV文件，指定UTF-8编码
        try:
            df = pd.read_csv(file_path, encoding='utf-8')
        except UnicodeDecodeError:
            # 如果UTF-8失败，尝试其他编码
            try:
                df = pd.read_csv(file_path, encoding='gbk')
            except:
                df = pd.read_csv(file_path, encoding='latin-1')

        # 确保有E列并设置表头
        if len(df.columns) < 5:
            for i in range(len(df.columns), 5):
                df[f'Column_{i + 1}'] = ''

        # 设置E列表头为Result
        if len(df.columns) >= 5:
            df.columns.values[4] = 'Result'

        # 获取语言代码
        filename = os.path.basename(file_path)
        lang_code = filename[:2].lower()
        if lang_code not in LANGUAGE_MAP:
            print(f"跳过 {filename}: 未知语言代码 {lang_code}")
            return

        target_language = LANGUAGE_MAP[lang_code]
        print(f"处理 {filename}: 目标语言 {target_language}")

        # 获取需要检查的行号 (B2, B7, B12, B17, ...)
        check_rows = []
        row_indices = []
        current_row = 1  # B2对应索引1（从0开始）

        while current_row < len(df):
            if len(df.columns) > 1:  # 确保有B列
                text = str(df.iloc[current_row, 1]) if pd.notna(df.iloc[current_row, 1]) else ""
                # 跳过空文本和纯数字/符号
                if text.strip() and any(c.isalpha() for c in text):
                    check_rows.append(text)
                    row_indices.append(current_row)
            current_row += 5

        if not check_rows:
            print(f"{filename}: 没有需要检查的文本")
            return

        print(f"{filename}: 需要检查 {len(check_rows)} 个文本")

        # 创建检查器实例
        checker = DeepSeekChecker(API_KEYS)

        # 分批处理文本
        batch_size = 15  # 每批15个文本
        all_results = []

        # 准备批次任务
        batch_tasks = []
        for i in range(0, len(check_rows), batch_size):
            batch_texts = check_rows[i:i + batch_size]
            batch_tasks.append((batch_texts, target_language, checker))

        # 使用5个线程并发处理批次（每个API密钥一个线程）
        with ThreadPoolExecutor(max_workers=5) as executor:
            futures = [executor.submit(check_single_batch, task) for task in batch_tasks]

            for future in as_completed(futures):
                try:
                    batch_results = future.result(timeout=120)
                    all_results.extend(batch_results)
                except Exception as e:
                    print(f"批次处理失败: {str(e)}")
                    # 失败时默认全部通过
                    batch_size_failed = len(batch_tasks[futures.index(future)][0])
                    all_results.extend([""] * batch_size_failed)

        # 写入结果到E列
        for idx, result in zip(row_indices, all_results):
            df.iloc[idx, 4] = result

        # 保存文件，确保使用UTF-8编码且不带BOM
        df.to_csv(file_path, index=False, encoding='utf-8-sig')
        print(f"完成 {filename}: 检查了 {len(check_rows)} 个文本")

    except Exception as e:
        print(f"处理 {file_path} 时出错: {str(e)}")


def format_csv_files(folder_path):
    """格式化所有CSV文件：左对齐和调整列宽"""
    import phrasecsv

    csv_files = [os.path.join(folder_path, f) for f in os.listdir(folder_path)
                 if f.lower().endswith('.csv')]

    for file_path in csv_files:
        try:
            # 读取文件
            with open(file_path, 'r', encoding='utf-8-sig') as f:
                reader = csv.reader(f)
                rows = list(reader)

            # 左对齐所有单元格
            formatted_rows = []
            for row in rows:
                formatted_row = [cell.strip() if cell else "" for cell in row]
                formatted_rows.append(formatted_row)

            # 写回文件
            with open(file_path, 'w', encoding='utf-8-sig', newline='') as f:
                writer = csv.writer(f)
                writer.writerows(formatted_rows)

            print(f"格式化完成: {os.path.basename(file_path)}")

        except Exception as e:
            print(f"格式化 {file_path} 失败: {str(e)}")


def main():
    folder_path = input("请输入包含CSV文件的文件夹路径: ").strip().strip('"\'')

    if not os.path.exists(folder_path):
        print("路径不存在!")
        return

    csv_files = [os.path.join(folder_path, f) for f in os.listdir(folder_path)
                 if f.lower().endswith('.csv') and len(f) >= 6]

    if not csv_files:
        print("未找到CSV文件!")
        return

    print(f"找到 {len(csv_files)} 个CSV文件，开始处理...")

    # 并发处理文件（最多同时处理3个文件）
    with ThreadPoolExecutor(max_workers=3) as executor:
        futures = {executor.submit(process_csv_file, file_path): file_path
                   for file_path in csv_files}

        completed = 0
        for future in as_completed(futures):
            completed += 1
            print(f"进度: {completed}/{len(csv_files)}")

    # 格式化所有CSV文件（左对齐）
    print("正在格式化CSV文件...")
    format_csv_files(folder_path)

    print("所有文件处理完成!")


if __name__ == "__main__":
    main()
