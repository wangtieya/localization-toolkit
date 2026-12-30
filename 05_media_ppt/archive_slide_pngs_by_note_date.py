import os
import re
import shutil
from collections import defaultdict
from pptx import Presentation

# 英文月份映射（将简写统一规范为完整月份名，避免 Dec 2 和 December 2 建出两个文件夹）
MONTH_MAP = {
    "jan": "January", "january": "January",
    "feb": "February", "february": "February",
    "mar": "March", "march": "March",
    "apr": "April", "april": "April",
    "may": "May",
    "jun": "June", "june": "June",
    "jul": "July", "july": "July",
    "aug": "August", "august": "August",
    "sep": "September", "sept": "September", "september": "September",
    "oct": "October", "october": "October",
    "nov": "November", "november": "November",
    "dec": "December", "december": "December",
}

MONTH_PATTERN = (
    r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|"
    r"jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
)

# 匹配 "December 2" / "Dec. 2nd" / "December 02"
PATTERN_MONTH_DAY = re.compile(
    rf"\b({MONTH_PATTERN})\.?\s+(\d{{1,2}})(?:st|nd|rd|th)?\b",
    re.IGNORECASE,
)

# 兼容倒序写法，如 "2 December"
PATTERN_DAY_MONTH = re.compile(
    rf"\b(\d{{1,2}})(?:st|nd|rd|th)?\s+({MONTH_PATTERN})\.?\b",
    re.IGNORECASE,
)


def extract_date_from_note(note_text):
    """按行从 Note 中提取日期，返回标准格式如 'December 2'；未识别到则返回 None"""
    if not note_text:
        return None

    for line in note_text.splitlines():
        line = line.strip()
        if not line:
            continue

        # 优先匹配 Month Day（如 December 2）
        m1 = PATTERN_MONTH_DAY.search(line)
        if m1:
            month_raw, day_raw = m1.group(1).lower(), int(m1.group(2))
            if 1 <= day_raw <= 31:
                return f"{MONTH_MAP[month_raw]} {day_raw}"

        # 兼容 Day Month（如 2 December）
        m2 = PATTERN_DAY_MONTH.search(line)
        if m2:
            day_raw, month_raw = int(m2.group(1)), m2.group(2).lower()
            if 1 <= day_raw <= 31:
                return f"{MONTH_MAP[month_raw]} {day_raw}"

    return None


def parse_ppt_rules(pptx_path):
    """
    读取 PPT 中每一页的 Note，生成 {日期文件夹名: [slide编号列表]}
    返回: (rules_dict, unmatched_slides)
    """
    prs = Presentation(pptx_path)
    rules = defaultdict(list)
    unmatched_slides = []

    for idx, slide in enumerate(prs.slides, start=1):
        note_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            note_text = slide.notes_slide.notes_text_frame.text.strip()

        date_folder = extract_date_from_note(note_text)
        if date_folder:
            rules[date_folder].append(idx)
        else:
            unmatched_slides.append((idx, note_text))

    return rules, unmatched_slides


def organize_png_files(directory):
    if not os.path.isdir(directory):
        print(f"错误：文件夹路径不存在 -> {directory}")
        return

    # 遍历目录中的所有子文件夹
    for subfolder in os.listdir(directory):
        subfolder_path = os.path.join(directory, subfolder)

        if not os.path.isdir(subfolder_path):
            continue

        print(f"\n{'=' * 50}")
        print(f"Processing folder: {subfolder_path}")

        # 查找子文件夹根目录下的 .pptx 文件（排除 ~$ 临时文件）
        pptx_files = [
            f for f in os.listdir(subfolder_path)
            if os.path.isfile(os.path.join(subfolder_path, f))
            and f.lower().endswith(".pptx")
            and not f.startswith("~$")
        ]

        if not pptx_files:
            print(f"[跳过] 未在 {subfolder} 中找到 .pptx 文件")
            continue

        if len(pptx_files) > 1:
            print(f"[提示] 发现多个 .pptx 文件，默认读取第一个: {pptx_files[0]}")

        pptx_path = os.path.join(subfolder_path, pptx_files[0])
        print(f"Reading PPT: {pptx_files[0]}")

        try:
            rule_set, unmatched_slides = parse_ppt_rules(pptx_path)
        except Exception as e:
            print(f"[错误] 读取 PPT 失败 ({pptx_files[0]}): {e}")
            continue

        if not rule_set:
            print(f"[跳过] 未能从 {pptx_files[0]} 的任何 Slide Note 中识别到日期")
            continue

        # 打印解析出的分配规则，方便核对
        print("Parsed rules from PPT notes:")
        for folder_name, slide_nums in rule_set.items():
            slides_preview = ", ".join(f"Slide{n}" for n in slide_nums)
            print(f"  - {folder_name}: {slides_preview}")

        if unmatched_slides:
            for idx, note in unmatched_slides:
                preview = note.replace("\n", " ")[:60] if note else "(空)"
                print(f"  [警告] Slide{idx} 未识别到日期，已忽略。Note 预览: {preview}")

        # 收集当前子文件夹根目录下的 PNG 文件，建立 {slide编号: 实际文件名} 映射
        # 兼容 Slide1.PNG / slide1.png / Slide01.PNG
        file_map = {}
        for f in os.listdir(subfolder_path):
            full_path = os.path.join(subfolder_path, f)
            if os.path.isfile(full_path) and f.lower().endswith(".png"):
                stem = os.path.splitext(f)[0]
                m = re.match(r"^slide0*(\d+)$", stem, re.IGNORECASE)
                if m:
                    file_map[int(m.group(1))] = f

        print(f"Matched Slide PNG count: {len(file_map)}")

        # 按动态解析出的规则建文件夹并移动 PNG
        for folder_name, slide_nums in rule_set.items():
            target_folder = os.path.join(subfolder_path, folder_name)
            os.makedirs(target_folder, exist_ok=True)

            for num in slide_nums:
                if num in file_map:
                    file_name = file_map[num]
                    old_file_path = os.path.join(subfolder_path, file_name)
                    new_file_path = os.path.join(target_folder, file_name)

                    if os.path.exists(old_file_path):
                        shutil.move(old_file_path, new_file_path)
                        print(f"  Moved: {file_name} -> {folder_name}")
                else:
                    print(f"  Not found: Slide{num} in {subfolder}")


if __name__ == "__main__":
    folder_path = input("请输入文件夹路径：").strip().strip('"').strip("'")
    organize_png_files(folder_path)