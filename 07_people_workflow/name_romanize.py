import os
import re
import unicodedata
import openpyxl
from pypinyin import lazy_pinyin
import pykakasi
from korean_romanizer.romanizer import Romanizer

# 初始化日文转换引擎
kks = pykakasi.kakasi()

# 常用韩文姓氏规范映射（修正标准算法对常见姓氏的发音偏差，如 김 -> Kim）
KOREAN_SURNAME_OVERRIDE = {
    "김": "Kim",
    "이": "Lee",
    "박": "Park",
    "정": "Jung",
    "최": "Choi",
    "조": "Cho",
    "강": "Kang",
    "윤": "Yoon",
    "장": "Jang",
    "임": "Lim",
    "한": "Han",
    "오": "Oh",
    "서": "Seo",
    "신": "Shin",
    "권": "Kwon",
    "황": "Hwang",
    "안": "Ahn",
    "송": "Song",
    "류": "Ryu",
    "유": "Yoo",
    "홍": "Hong",
    "고": "Ko",
    "문": "Moon",
    "양": "Yang",
    "손": "Son",
    "배": "Bae",
    "백": "Baek",
    "허": "Heo",
}


def is_hangul(char: str) -> bool:
    """判断是否为韩文字符 (Hangul Syllables / Jamo)"""
    cp = ord(char)
    return 0xAC00 <= cp <= 0xD7AF or 0x1100 <= cp <= 0x11FF or 0x3130 <= cp <= 0x318F


def is_japanese_kana(char: str) -> bool:
    """判断是否为日文平假名或片假名"""
    cp = ord(char)
    return 0x3040 <= cp <= 0x309F or 0x30A0 <= cp <= 0x30FF


def contains_japanese(text: str) -> bool:
    """通过假名判定文本是否具备明显的日语特征"""
    return any(is_japanese_kana(c) for c in text)


def clean_name(name: str) -> str:
    """
    姓名规范化清洗：
    1. 智能分语言转换（韩语 -> 罗马字；日语 -> 罗马字；中文 -> 拼音）
    2. 首字母大写驼峰拼接（如 KazuyaHinomoto, JeonghoKim）
    3. 去除音调重音（如 è -> e）与非英数字符
    """
    if name is None:
        return ""

    name_str = str(name).strip()
    if not name_str:
        return ""

    # ---------------- 场景 1：韩语处理 ----------------
    if any(is_hangul(c) for c in name_str):
        # 优先比对常见姓氏
        if name_str in KOREAN_SURNAME_OVERRIDE:
            text = KOREAN_SURNAME_OVERRIDE[name_str]
        else:
            try:
                r = Romanizer(name_str)
                # 分词转大写驼峰
                text = "".join(part.capitalize() for part in r.romanize().split())
            except Exception:
                text = name_str

    # ---------------- 场景 2：日语处理 ----------------
    # 包含假名，或者 pykakasi 能识别出汉字读音的
    else:
        # pykakasi 可同时处理平假名、片假名以及汉字（Kanji）
        kakasi_result = kks.convert(name_str)
        is_kanji_or_kana = False
        parts = []

        for item in kakasi_result:
            orig = item["orig"]
            hepburn = item["hepburn"]
            # 只要原文本不是纯英文/符号，说明被 kakasi 转换了
            if orig != hepburn or any(
                "\u4e00" <= c <= "\u9fa5" or is_japanese_kana(c) for c in orig
            ):
                is_kanji_or_kana = True
                parts.append(hepburn.capitalize())
            else:
                parts.append(orig)

        # 如果通过假名确认为日文，或者调用方明确包含日文特征，使用 kakasi 结果
        if contains_japanese(name_str) or is_kanji_or_kana:
            text = "".join(parts)
        else:
            # ---------------- 场景 3：纯中文拼音处理 ----------------
            pinyin_parts = []
            for char in name_str:
                if "\u4e00" <= char <= "\u9fa5":
                    pl = lazy_pinyin(char)
                    pinyin_parts.append(pl[0].capitalize() if pl else char)
                else:
                    pinyin_parts.append(char)
            text = "".join(pinyin_parts)

    # ---------------- 字符规范化与清理 ----------------
    # 去除重音符号 (如 é -> e)
    nfkd_form = unicodedata.normalize("NFD", text)
    text = "".join([c for c in nfkd_form if unicodedata.category(c) != "Mn"])

    # 仅保留英文字母和数字
    text = re.sub(r"[^a-zA-Z0-9]", "", text)

    return text


def process_excel_files(folder_path: str, tab_name: str, max_len: int = 32):
    if not os.path.exists(folder_path):
        print(f"❌ 错误：找不到文件夹路径 '{folder_path}'")
        return

    excel_files = [
        f
        for f in os.listdir(folder_path)
        if f.endswith(".xlsx") and not f.startswith("~$")
    ]

    if not excel_files:
        print(f"⚠️ 在 '{folder_path}' 下未找到 .xlsx 文件。")
        return

    print(f"\n🔍 找到 {len(excel_files)} 个 Excel 文件，开始处理...")

    for file_name in excel_files:
        file_path = os.path.join(folder_path, file_name)
        print(f"\n📄 正在处理文件: {file_name}")

        try:
            wb = openpyxl.load_workbook(file_path)
        except Exception as e:
            print(f"   ❌ 打开文件失败: {e}")
            continue

        if tab_name not in wb.sheetnames:
            print(f"   ⚠️ 跳过：未找到名为 '{tab_name}' 的 Sheet Tab。")
            wb.close()
            continue

        sheet = wb[tab_name]

        # 写入表头
        sheet["M1"] = "Cleaned_D"
        sheet["N1"] = "Cleaned_E"
        sheet["O1"] = "Final_D"
        sheet["P1"] = "Final_E"

        modified_count = 0

        for row in range(2, sheet.max_row + 1):
            val_d = sheet.cell(row=row, column=4).value  # D 列
            val_e = sheet.cell(row=row, column=5).value  # E 列

            clean_d = clean_name(val_d)
            clean_e = clean_name(val_e)

            orig_d_str = str(val_d).strip() if val_d is not None else ""
            orig_e_str = str(val_e).strip() if val_e is not None else ""

            d_is_modified = (clean_d != orig_d_str) and (clean_d != "")
            e_is_modified = (clean_e != orig_e_str) and (clean_e != "")

            # 1. M / N 列：仅填入被修复的值
            sheet.cell(row=row, column=13, value=clean_d if d_is_modified else None)
            sheet.cell(row=row, column=14, value=clean_e if e_is_modified else None)

            # 2. O / P 列：最终结果并限制 32 字符长度
            raw_final_d = clean_d if d_is_modified else orig_d_str
            raw_final_e = clean_e if e_is_modified else orig_e_str

            final_d_trimmed = raw_final_d[:max_len] if raw_final_d else None
            final_e_trimmed = raw_final_e[:max_len] if raw_final_e else None

            sheet.cell(row=row, column=15, value=final_d_trimmed)
            sheet.cell(row=row, column=16, value=final_e_trimmed)

            if d_is_modified or e_is_modified:
                modified_count += 1

        try:
            wb.save(file_path)
            print(f"   ✅ 处理完成并已保存！(本文件共处理/修复 {modified_count} 行数据)")
        except Exception as e:
            print(f"   ❌ 保存文件失败（请确保文件未被 Excel 占用）: {e}")
        finally:
            wb.close()

    print("\n🎉 所有文件处理完毕！")


if __name__ == "__main__":
    folder = input("请输入 Excel 所在的文件夹路径: ").strip('"\' ')
    tab = input("请输入要检查的 Tab 名称 (Sheet名): ").strip()

    process_excel_files(folder, tab)