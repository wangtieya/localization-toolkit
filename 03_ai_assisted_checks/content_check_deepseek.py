import pandas as pd
import requests
import re
import time
import os
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
import numpy as np


class DeepSeekTextAnalyzer:
    def __init__(self, api_key: str):
        self.api_key = api_key
        self.base_url = "https://api.deepseek.com/v1/chat/completions"
        self.headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}"
        }

    def analyze_text_detailed(self, texts: list, target_language: str) -> list:
        """分析文本内容，返回详细的结果"""
        if not texts:
            return []

        text_list = "\n".join([f"{i + 1}. {text}" for i, text in enumerate(texts)])

        prompt = f"""
请分析以下文本内容列表，针对每个文本提供详细分析：

要求：
1. 拼写错误检查（针对{target_language}）：如果发现拼写错误，请指出具体的错误部分
2. 语种混乱检查：检查是否混入了非{target_language}的内容，如果有请指出非{target_language}的部分
3. 多义词检查：如果存在可能产生歧义的多义词，请列出这些词
4. 专业术语检查：如果包含专业术语或俚语，请列出这些术语

请按以下格式回复：
1. 拼写错误:[具体错误内容或"无"], 语种混乱:[非{target_language}内容或"无"], 多义词:[多义词列表或"无"], 专业术语:[术语列表或"无"]
2. 拼写错误:[具体错误内容或"无"], 语种混乱:[非{target_language}内容或"无"], 多义词:[多义词列表或"无"], 专业术语:[术语列表或"无"]

文本内容列表：
{text_list}
"""

        try:
            response = self.call_deepseek(prompt)
            return self.parse_detailed_response(response, len(texts))
        except Exception as e:
            print(f"API调用失败: {e}")
            return [self.create_empty_result() for _ in texts]

    def call_deepseek(self, prompt: str) -> str:
        """调用DeepSeek API"""
        data = {
            "model": "deepseek-chat",
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "temperature": 0.1,
            "max_tokens": 4000
        }

        response = requests.post(self.base_url, headers=self.headers, json=data, timeout=120)
        response.raise_for_status()
        result = response.json()
        return result['choices'][0]['message']['content'].strip()

    def parse_detailed_response(self, response: str, expected_count: int) -> list:
        """解析详细的API响应"""
        results = []
        lines = response.strip().split('\n')

        for line in lines:
            line = line.strip()
            if re.match(r'^\d+\.', line):
                result_dict = {
                    'spelling': '无',
                    'language_mix': '无',
                    'ambiguous_words': '无',
                    'jargon': '无'
                }

                if '拼写错误:' in line:
                    spelling_match = re.search(r'拼写错误:([^,]+)', line)
                    if spelling_match:
                        result_dict['spelling'] = spelling_match.group(1).strip()

                if '语种混乱:' in line:
                    language_match = re.search(r'语种混乱:([^,]+)', line)
                    if language_match:
                        result_dict['language_mix'] = language_match.group(1).strip()

                if '多义词:' in line:
                    ambiguous_match = re.search(r'多义词:([^,]+)', line)
                    if ambiguous_match:
                        result_dict['ambiguous_words'] = ambiguous_match.group(1).strip()

                if '专业术语:' in line:
                    jargon_match = re.search(r'专业术语:([^,]+)', line)
                    if jargon_match:
                        result_dict['jargon'] = jargon_match.group(1).strip()

                results.append(result_dict)

        while len(results) < expected_count:
            results.append(self.create_empty_result())

        return results

    def create_empty_result(self):
        """创建空结果"""
        return {
            'spelling': '无',
            'language_mix': '无',
            'ambiguous_words': '无',
            'jargon': '无'
        }


class MultiAPITextAnalyzer:
    def __init__(self, api_keys: list):
        self.api_keys = api_keys
        self.analyzers = [DeepSeekTextAnalyzer(key) for key in api_keys]
        self.current_analyzer_index = 0
        self.lock = threading.Lock()

    def get_next_analyzer(self):
        """轮询获取下一个分析器"""
        with self.lock:
            analyzer = self.analyzers[self.current_analyzer_index]
            self.current_analyzer_index = (self.current_analyzer_index + 1) % len(self.analyzers)
            return analyzer

    def process_batch_with_multiple_apis(self, texts: list, target_language: str, batch_size: int = 20):
        """使用多个API并行处理一批文本"""
        if not texts:
            return []

        # 将文本分成更小的块，每个API处理一个块
        chunk_size = max(1, len(texts) // len(self.analyzers))
        text_chunks = [texts[i:i + chunk_size] for i in range(0, len(texts), chunk_size)]

        print(f"将 {len(texts)} 条文本分成 {len(text_chunks)} 个块进行并行处理")

        def process_chunk(chunk, chunk_index, analyzer):
            """处理单个文本块"""
            try:
                print(f"API {chunk_index + 1} 开始处理块 {chunk_index + 1} (包含 {len(chunk)} 条文本)")
                start_time = time.time()

                results = analyzer.analyze_text_detailed(chunk, target_language)

                elapsed = time.time() - start_time
                print(f"API {chunk_index + 1} 完成块 {chunk_index + 1} - 耗时: {elapsed:.1f}秒")

                return {
                    'chunk_index': chunk_index,
                    'results': results,
                    'success': True
                }
            except Exception as e:
                print(f"API {chunk_index + 1} 处理块 {chunk_index + 1} 失败: {e}")
                return {
                    'chunk_index': chunk_index,
                    'results': [analyzer.create_empty_result() for _ in chunk],
                    'success': False,
                    'error': str(e)
                }

        # 并行处理所有块
        all_results = [None] * len(texts)
        with ThreadPoolExecutor(max_workers=len(self.analyzers)) as executor:
            # 提交所有任务
            future_to_chunk = {}
            for i, chunk in enumerate(text_chunks):
                analyzer = self.analyzers[i % len(self.analyzers)]
                future = executor.submit(process_chunk, chunk, i, analyzer)
                future_to_chunk[future] = i

            # 收集结果
            for future in as_completed(future_to_chunk):
                chunk_index = future_to_chunk[future]
                try:
                    chunk_result = future.result()
                    chunk_start = sum(len(chunk) for chunk in text_chunks[:chunk_index])
                    chunk_end = chunk_start + len(text_chunks[chunk_index])

                    # 将结果放入正确位置
                    for j, result in enumerate(chunk_result['results']):
                        if chunk_start + j < len(all_results):
                            all_results[chunk_start + j] = result

                except Exception as e:
                    print(f"处理块 {chunk_index} 时发生意外错误: {e}")

        # 确保所有位置都有结果
        for i in range(len(all_results)):
            if all_results[i] is None:
                all_results[i] = self.analyzers[0].create_empty_result()

        return all_results


def get_file_path():
    """获取用户输入的Excel文件路径"""
    while True:
        file_path = input("请输入要检查的Excel文件路径: ").strip()
        file_path = file_path.strip('"\'')

        if not file_path:
            print("路径不能为空，请重新输入")
            continue

        if not os.path.exists(file_path):
            print(f"文件不存在: {file_path}")
            continue

        if not file_path.lower().endswith(('.xlsx', '.xls')):
            print("请提供Excel文件 (.xlsx 或 .xls)")
            continue

        return file_path


def get_target_language():
    """获取用户输入的目标语言"""
    while True:
        language = input("请输入要检查的语言（如：英语、俄语、法语等）: ").strip()
        if language:
            return language
        print("语言不能为空，请重新输入")


def backup_original_file(file_path):
    """备份原始文件"""
    import shutil
    from datetime import datetime

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = f"{file_path}.backup_{timestamp}"
    shutil.copy2(file_path, backup_path)
    print(f"已创建原始文件备份: {backup_path}")
    return backup_path


def process_excel_file_parallel(file_path: str, api_keys: list, target_language: str):
    """使用多API并行处理Excel文件 - 修复数据丢失问题"""

    print(f"正在读取文件: {file_path}")
    print(f"使用 {len(api_keys)} 个API密钥进行并行处理")

    # 先备份原始文件
    backup_path = backup_original_file(file_path)

    try:
        # 读取原始文件，保留所有数据
        df = pd.read_excel(file_path)
        print(f"文件读取成功，总行数: {len(df)}")
        print(f"原始列数: {len(df.columns)}")
        print(f"原始列名: {list(df.columns)}")

        if len(df.columns) < 3:
            print(f"文件列数不足，至少需要3列（包含C列）")
            return False

    except Exception as e:
        print(f"读取Excel文件失败: {e}")
        return False

    # 初始化多API分析器
    multi_analyzer = MultiAPITextAnalyzer(api_keys)

    # 🚨 修复数据丢失的关键：不删除任何列，只在需要时添加新列
    original_columns = list(df.columns)
    print(f"保留原始列: {original_columns}")

    # 检查是否已经有结果列，如果没有则添加
    result_columns = ['拼写错误', '语种混乱', '多义词', '专业术语']
    existing_result_cols = []

    for col in result_columns:
        if col in df.columns:
            existing_result_cols.append(col)
            print(f"发现已有结果列: {col}")
        else:
            df[col] = ""  # 添加空列
            print(f"添加新结果列: {col}")

    # 获取结果列的索引
    col_indices = {}
    for i, col in enumerate(df.columns):
        if col in result_columns:
            col_indices[col] = i

    print(f"结果列位置: {col_indices}")

    total_rows = len(df)
    batch_size = 100

    print(f"\n开始处理 {total_rows} 行数据，检查语言: {target_language}")
    print(f"批次大小: {batch_size} 行，使用 {len(api_keys)} 个API并行处理")

    start_row = 0
    processed_count = 0

    while start_row < total_rows:
        end_row = min(start_row + batch_size, total_rows)
        current_batch_size = end_row - start_row

        print(f"\n处理行 {start_row + 1} 到 {end_row}")

        try:
            # 提取当前批次的C列数据（第3列，索引为2）
            c_batch = []
            for i in range(start_row, end_row):
                c_value = df.iloc[i, 2] if len(df.columns) > 2 else ''
                c_batch.append(str(c_value) if pd.notna(c_value) else '')

            # 使用多API并行分析文本
            start_time = time.time()
            detailed_results = multi_analyzer.process_batch_with_multiple_apis(c_batch, target_language, batch_size=20)
            batch_time = time.time() - start_time

            print(f"批次处理完成 - 耗时: {batch_time:.1f}秒")

            # 🚨 修复：只更新结果列，不覆盖其他数据
            for i, result_dict in enumerate(detailed_results):
                row_index = start_row + i
                if row_index < len(df):
                    # 只更新四个结果列
                    if '拼写错误' in col_indices:
                        df.iloc[row_index, col_indices['拼写错误']] = result_dict['spelling']
                    if '语种混乱' in col_indices:
                        df.iloc[row_index, col_indices['语种混乱']] = result_dict['language_mix']
                    if '多义词' in col_indices:
                        df.iloc[row_index, col_indices['多义词']] = result_dict['ambiguous_words']
                    if '专业术语' in col_indices:
                        df.iloc[row_index, col_indices['专业术语']] = result_dict['jargon']

            # 保存进度
            df.to_excel(file_path, index=False)
            processed_count += len(c_batch)

            progress = (processed_count / total_rows) * 100
            print(f"总进度: {processed_count}/{total_rows} ({progress:.1f}%)")

            start_row = end_row

            # 批次间延迟
            if start_row < total_rows:
                delay = 2
                print(f"等待 {delay} 秒后继续下一批次...")
                time.sleep(delay)

        except Exception as e:
            print(f"处理时出错: {e}")
            print("正在重试...")
            time.sleep(5)
            continue

    print(f"\n处理完成！结果已保存到: {file_path}")
    print(f"原始文件备份在: {backup_path}")

    # 最终确认
    final_df = pd.read_excel(file_path)
    print(f"最终文件列数: {len(final_df.columns)}")
    print(f"最终列名: {list(final_df.columns)}")
    print(f"数据总行数: {len(final_df)}")

    return True


if __name__ == "__main__":
    # API 密钥从环境变量读取，多个 key 用英文逗号分隔，例如：
    #   set DEEPSEEK_API_KEYS=key1,key2      (Windows CMD)
    #   $env:DEEPSEEK_API_KEYS="key1,key2"   (PowerShell)
    API_KEYS = [k.strip() for k in os.environ.get("DEEPSEEK_API_KEYS", "").split(",") if k.strip()]
    if not API_KEYS:
        print("未检测到环境变量 DEEPSEEK_API_KEYS，请先配置 API 密钥。")
        return

    print("Excel文本分析工具 - 多API并行版 (修复数据丢失)")
    print("=" * 60)
    print(f"使用 {len(API_KEYS)} 个API密钥进行并行处理")
    print("🔧 已修复数据丢失问题")
    print("💾 自动创建文件备份")

    file_path = get_file_path()
    target_language = get_target_language()

    print(f"\n配置信息:")
    print(f"文件路径: {file_path}")
    print(f"检查语言: {target_language}")
    print(f"API数量: {len(API_KEYS)}")
    print("=" * 60)

    success = process_excel_file_parallel(file_path, API_KEYS, target_language)

    if success:
        print("✅ 分析完成！所有原始数据已保留。")
    else:
        print("❌ 分析失败")
        print("请检查备份文件恢复数据")
