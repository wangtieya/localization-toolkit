# Localization Toolkit

本地化 / 翻译项目日常工作中沉淀下来的 Python 小工具集合。每个脚本独立运行，大多数通过交互式输入文件夹路径即可使用，适合打包成 exe 交给非技术同事。

本仓库把 Grok 作为公开的 AI 路径：

- **视觉 OCR**：识别各语言截图中的文字，并回填 Excel
- **语种检查**：标出与目标语言不符的文本

英文说明见 [README.md](README.md)，Grok 细节见 [docs/grok.md](docs/grok.md)。

> 本仓库已做脱敏处理：所有 API 密钥、Webhook 地址、邮箱、内部链接和本机路径均已移除，改为环境变量或运行时输入。

## 用 Grok 快速开始

```powershell
pip install -r requirements.txt
$env:XAI_API_KEY = "your_key"
python 03_ai_assisted_checks/ocr_images_to_excel.py examples/grok_ocr
python 03_ai_assisted_checks/language_check_grok.py examples/language_check/en.csv
```

不调用 API 的解析测试：

```powershell
python -m unittest discover -s tests
```

## 目录结构

| 目录 | 内容 |
| --- | --- |
| `01_excel_automation` | Excel 批量处理：模板 Tab 复制并清理外部链接、按 Sheet 拆分、多文件夹合并去重、图片导出、隐藏数据解锁、两表比对等 |
| `02_translation_qa` | 翻译质检：标签（`<NE>` / `<PName>`）格式、空格、标点、换行检查与自动修复，SRT 字幕检查，QA 结果 JSON 整理，修改比例计算 |
| `03_ai_assisted_checks` | Grok OCR 与语种检查；另保留 DeepSeek 内容 / 源文检查脚本 |
| `04_wordcount_finance` | 字数统计与结算：调用 Word 引擎统计字数、TSV/XLSX 分语种字数、按人员统计、解析 TM 分析日志生成加权字数与财务追踪表 |
| `05_media_ppt` | PPT 与多媒体：两份 PPT 文字差异报告、按备注日期归档幻灯片截图、faster-whisper 视频转 SRT |
| `06_terminology` | 术语交付格式化、术语工作表同步、DNT / Term 模板填充 |
| `07_people_workflow` | 人员与流程：中日韩姓名罗马化、名单变动追踪、漏斗分析报告、Outlook 批量邮件、Power Automate Webhook 通知 |
| `08_misc` | 其他：Playwright 商品价格监控示例 |
| `examples` | 可直接运行的 Grok OCR 与语种检查示例 |
| `docs` | Grok 接入说明 |

## 环境要求

- Python 3.10+
- 依赖 Office 自动化（`win32com`）的脚本需要 Windows + Microsoft Office
- 安装依赖：`pip install -r requirements.txt`

## 环境变量

| 变量 | 用途 | 使用脚本 |
| --- | --- | --- |
| `XAI_API_KEY` / `XAI_API_KEYS` | Grok API key，多个用英文逗号分隔 | `ocr_images_to_excel.py`、`language_check_grok.py` |
| `XAI_MODEL` | 可选，默认 `grok-4.7` | 同上 |
| `XAI_API_BASE` | 可选，默认 `https://api.grok.com/v1` | 同上 |
| `DEEPSEEK_API_KEYS` | DeepSeek API key，多个用英文逗号分隔 | `03_ai_assisted_checks/*deepseek*.py`, `language_recheck_sheets.py` |
| `POWER_AUTOMATE_WEBHOOK_URL` | Power Automate HTTP 触发器地址 | `07_people_workflow/sharepoint_permission_webhook.py`, `teams_message_webhook.py` |

`teams_message_webhook.py` 的收件人从脚本同目录下的 `recipients.txt` 读取（每行一个邮箱），该文件已被 `.gitignore` 忽略。

## 使用说明

- 大多数脚本会提示输入文件夹路径，可直接把文件夹拖进终端窗口。
- 会修改原文件的脚本一般会先生成备份（`_backup_时间戳`、`_原.xlsx` 或 `backup/` 目录）。
- 每个脚本头部或 `print` 输出里有对应的功能说明。

## 许可

MIT，见 [LICENSE](LICENSE)。
