import pandas as pd
import requests
import json
import time
import os
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Lock
from typing import List, Tuple, Dict
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# 配置
# API 密钥从环境变量读取，多个 key 用英文逗号分隔，例如：
#   set DEEPSEEK_API_KEYS=key1,key2      (Windows CMD)
#   $env:DEEPSEEK_API_KEYS="key1,key2"   (PowerShell)
API_KEYS = [k.strip() for k in os.environ.get("DEEPSEEK_API_KEYS", "").split(",") if k.strip()]
API_URL = "https://api.deepseek.com/v1/chat/completions"

# 线程安全的API KEY轮询
key_lock = Lock()
key_cycle = list(API_KEYS)
key_idx = 0


def next_key() -> str:
    global key_idx
    with key_lock:
        key = key_cycle[key_idx % len(key_cycle)]
        key_idx += 1
        return key


class DeepSeekClient:
    def __init__(self, api_key: str):
        self.api_key = api_key
        self.url = API_URL
        self.headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        }

    def check_batch(self, messages: List[Dict], max_tokens: int = 4000, temperature: float = 0.1) -> str:
        data = {
            "model": "deepseek-chat",
            "messages": messages,
            "temperature": temperature,
            "max_tokens": max_tokens,
        }
        resp = requests.post(self.url, headers=self.headers, json=data, timeout=120)
        resp.raise_for_status()
        j = resp.json()
        return j["choices"][0]["message"]["content"].strip()


def chunk_indices(items: List, size: int) -> List[List]:
    """将列表分块"""
    return [items[i:i + size] for i in range(0, len(items), size)]


def build_prompt(sentences: List[str]) -> Tuple[List[Dict], str]:
    """构建API请求的prompt"""

    prompt = """请严格分析以下英文句子，判断三个维度：

1. 原句是否完整（complete）：如果句子完整，标记"Yes"
2. 是否逻辑不通（illogical）：如果句子结构完整但内容让人困惑，无法理解其真实意图，标记"Yes"
3. 是否无意义问候（greeting）：如果只有"Hi"、"hello"、"dear"等简短问候语，没有其他有意义的内容，标记"Yes"

完整句子的标准（应该标记complete为"Yes"）：
- 句子有明确的开始和结束
- 包含完整的主谓宾结构或能够表达完整意思
- 即使结尾有轻微不完整，但整体能够表达完整意思
- 包含问候语+实际内容的句子
- 包含问题+回答的句子

以下都是完整的句子（应该标记complete为"Yes"）：
- "Dear. There has express can delivery you the parcel to your place which cost USD 180. But need you do Custom clearance by yourself. Can u a"
- "Today our the latest long pulse laser machine carried to our showroom,up to now,our all new products"
- "Hello Anastasia, besdies eyelash extensions, i'd like to share the new fiber tip tweezer, precision, durable. look f"
- "Dear, This model no certificated. It is for homeuse mainly not medical usage. May I know do you need the"
- "how many bottles per hour do you want to produce? we have many models for diff"
- "Hello Nybmlkh,i hope you have a good day.May i know what is yo"
- "Yes, if you would like to do it, that will make things easier and help us coll"
- "or could you please show me some of your products you've been selling?and let"
- "Hi, yes. If to this address, we can cover the delivery cost. It should arrive after about 10 d"
- "The shipping cost is USD1265 by DHL shipping to Israel.the shipping time is 5-9 working days.total amount is USD"
- "Hi, yes. If to this address, we can cover the delivery cost. It should arrive aft"

以下是不完整的句子（应该标记complete为空）：
- "but it has liquid..I have t"
- "I send a video of our f"
- "price list is for 100g but you ne"
- "So total is"
- "or you can send me project city na"
- "which size"
- "you mean this or"
- "Hi dear, we can't sh"
- "but it has"
- "if hair cost more than $1000 i can"
- "Good morning ! Can I ha"
- "we have other products as well you can check if any o"

逻辑不通的例子（应该标记illogical为"Yes"）：
- "I'm struggling with embroidery; do I still need the differentiating points in English?"
- 其他让人困惑、无法理解真实意图的句子

无意义问候的例子（应该标记greeting为"Yes"）：
- "Hi"
- "Hello"
- "Dear"
- "Good morning"（没有其他内容）
- 其他只有问候语没有实际内容的句子

请对每个句子严格判断，按以下JSON格式返回结果：
{
    "results": [
        {"sentence": "句子1", "complete": "Yes" or "", "illogical": "Yes" or "", "greeting": "Yes" or ""},
        {"sentence": "句子2", "complete": "Yes" or "", "illogical": "Yes" or "", "greeting": "Yes" or ""}
    ]
}

判断原则：
- 只要句子能够表达基本意思，即使有语法错误、拼写错误或结尾轻微不完整，都应该标记为完整
- 三个维度是独立的，一个句子可能同时满足多个条件
- 如果句子不完整，通常也会逻辑不通，但请分别判断

只返回JSON格式，不要其他内容。"""

    messages = [
        {"role": "system",
         "content": "你是一个英文句子分析专家，需要准确判断句子的完整性、逻辑性和内容价值。特别注意区分真正的不完整句子和有语法错误但意思完整的句子。"},
        {"role": "user", "content": f"{prompt}\n\n需要分析的句子：\n" + "\n".join(
            [f"{i + 1}. {sentence}" for i, sentence in enumerate(sentences)])}
    ]

    return messages


def parse_api_response(response: str, expected_count: int) -> List[Dict]:
    """解析API返回的JSON结果"""
    try:
        cleaned = response.strip()
        if cleaned.startswith('```json'):
            cleaned = cleaned[7:]
        if cleaned.endswith('```'):
            cleaned = cleaned[:-3]
        if cleaned.startswith('```'):
            cleaned = cleaned[3:]

        data = json.loads(cleaned)
        results = data.get("results", [])

        # 确保返回结果数量与预期一致
        if len(results) != expected_count:
            print(f"警告：预期{expected_count}个结果，实际返回{len(results)}个")
            # 补充缺失的结果
            while len(results) < expected_count:
                results.append({"sentence": "", "complete": "", "illogical": "", "greeting": ""})

        return results
    except Exception as e:
        print(f"解析API响应失败: {e}")
        print(f"原始响应: {response[:500]}...")
        # 返回默认结果
        return [{"sentence": "", "complete": "", "illogical": "", "greeting": ""} for _ in range(expected_count)]


def process_batch(batch_data: Tuple[List[str], List[int], str, int, int]) -> Tuple[
    List[int], List[Dict], int, int, str]:
    """处理单个批次 - 用于多线程"""
    sentences, indices, file_path, batch_num, total_batches = batch_data
    api_key = next_key()

    print(f"  API线程 {api_key[-8:]} 正在处理第 {batch_num}/{total_batches} 批 ({len(sentences)}个句子)...")

    try:
        client = DeepSeekClient(api_key)
        messages = build_prompt(sentences)
        response = client.check_batch(messages)
        results = parse_api_response(response, len(sentences))

        print(f"  ✓ API线程 {api_key[-8:]} 第 {batch_num}/{total_batches} 批完成")
        return indices, results, batch_num, total_batches, file_path

    except Exception as e:
        print(f"  ✗ API线程 {api_key[-8:]} 第 {batch_num}/{total_batches} 批错误: {e}")
        # 返回默认结果
        default_results = [{"sentence": s, "complete": "", "illogical": "", "greeting": ""} for s in sentences]
        return indices, default_results, batch_num, total_batches, file_path


def format_excel_file(file_path: str):
    """设置Excel文件格式：微软雅黑字体、合适列宽"""
    try:
        wb = load_workbook(file_path)

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]

            # 设置微软雅黑字体
            microsoft_yahei_font = Font(name='Microsoft YaHei', size=11)

            # 遍历所有单元格设置字体
            for row in ws.iter_rows():
                for cell in row:
                    cell.font = microsoft_yahei_font

            # 设置合适列宽
            for col in ws.columns:
                max_length = 0
                column_letter = get_column_letter(col[0].column)

                for cell in col:
                    try:
                        if cell.value:
                            # 计算文本长度，中文算2个字符宽度
                            cell_length = 0
                            for char in str(cell.value):
                                if ord(char) > 255:  # 中文字符
                                    cell_length += 2
                                else:
                                    cell_length += 1
                            max_length = max(max_length, cell_length)
                    except:
                        pass

                # 设置列宽，最小8，最大50，加上一些边距
                adjusted_width = min(max(max_length + 2, 8), 50)
                ws.column_dimensions[column_letter].width = adjusted_width

        wb.save(file_path)
        print(f"✓ 文件格式设置完成: {os.path.basename(file_path)}")

    except Exception as e:
        print(f"✗ 设置文件格式失败: {e}")


def save_results_to_file(file_path: str, all_results: List[Tuple[List[int], List[Dict]]]):
    """将结果保存到文件"""
    try:
        df = pd.read_excel(file_path)

        # 确保有足够的列
        while df.shape[1] < 7:
            df[f'Column_{df.shape[1]}'] = ''

        # 写入结果到E、F、G列
        for indices, results in all_results:
            for j, res in enumerate(results):
                if j < len(indices):
                    row_idx = indices[j]
                    df.iloc[row_idx, 4] = res.get('complete', '')  # E列：原句是否完整
                    df.iloc[row_idx, 5] = res.get('illogical', '')  # F列：逻辑不通
                    df.iloc[row_idx, 6] = res.get('greeting', '')  # G列：无意义问候

        # 保存文件
        df.to_excel(file_path, index=False)

        # 设置文件格式
        format_excel_file(file_path)

        return True
    except Exception as e:
        print(f"保存文件失败: {e}")
        return False


def process_file(file_path: str):
    """处理单个文件"""
    print(f"\n开始处理文件: {os.path.basename(file_path)}")

    # 读取Excel文件
    try:
        df = pd.read_excel(file_path)
        print(f"成功读取文件，共 {len(df)} 行")
    except Exception as e:
        print(f"读取文件失败: {e}")
        return

    # 确保有足够的列
    while df.shape[1] < 7:
        df[f'Column_{df.shape[1]}'] = ''

    # 读取A列句子（从第2行开始）
    sentences = []
    valid_indices = []

    for idx in range(1, len(df)):
        if pd.notna(df.iloc[idx, 0]):
            sentence = str(df.iloc[idx, 0]).strip()
            if sentence:
                sentences.append(sentence)
                valid_indices.append(idx)

    if not sentences:
        print("没有需要检查的句子")
        return

    total_sentences = len(sentences)
    print(f"找到 {total_sentences} 个需要检查的句子")

    # 分批处理 - 每批50个句子
    batch_size = 50
    total_batches = (total_sentences + batch_size - 1) // batch_size

    print(f"共分为 {total_batches} 批进行检查，每批{batch_size}个句子，使用{len(API_KEYS)}个API同时工作")

    # 准备批次任务
    batch_tasks = []
    for batch_num in range(total_batches):
        start_idx = batch_num * batch_size
        end_idx = min((batch_num + 1) * batch_size, total_sentences)
        batch_sentences = sentences[start_idx:end_idx]
        batch_indices = valid_indices[start_idx:end_idx]

        batch_tasks.append((batch_sentences, batch_indices, file_path, batch_num + 1, total_batches))

    # 使用线程池并行处理
    all_results = []
    completed_count = 0

    # 限制最大工作线程数为API KEY数量
    max_workers = min(len(API_KEYS), len(batch_tasks))

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        # 提交所有任务
        future_to_batch = {executor.submit(process_batch, task): task for task in batch_tasks}

        # 等待所有任务完成并收集结果
        for future in as_completed(future_to_batch):
            try:
                indices, results, batch_num, total_batches, file_path = future.result()
                all_results.append((indices, results))
                completed_count += 1
                print(f"进度: {completed_count}/{total_batches} 批完成")
            except Exception as e:
                print(f"任务执行错误: {e}")
                # 即使出错也继续处理其他批次

    # 保存结果到文件
    print("正在保存结果到文件...")
    if save_results_to_file(file_path, all_results):
        print(f"✓ 文件处理完成: {os.path.basename(file_path)}")
    else:
        print(f"✗ 文件处理失败: {os.path.basename(file_path)}")


def main():
    folder_path = input("请输入Excel文件夹路径: ").strip().strip('"')

    if not os.path.exists(folder_path):
        print("路径不存在，请检查后重试")
        return

    # 查找所有Excel文件
    excel_files = []
    for file in os.listdir(folder_path):
        if file.endswith(('.xlsx', '.xls')):
            excel_files.append(os.path.join(folder_path, file))

    if not excel_files:
        print("文件夹中没有找到Excel文件")
        return

    print(f"找到 {len(excel_files)} 个Excel文件: {[os.path.basename(f) for f in excel_files]}")

    # 处理每个文件
    for i, file_path in enumerate(excel_files, 1):
        print(f"\n[{i}/{len(excel_files)}] ", end="")
        process_file(file_path)
        # 文件间延迟
        if i < len(excel_files):
            print("准备处理下一个文件...")
            time.sleep(2)

    print(f"\n所有文件处理完成！共处理了 {len(excel_files)} 个文件")


if __name__ == "__main__":
    main()
