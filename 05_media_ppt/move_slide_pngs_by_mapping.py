import re
import shutil
from pathlib import Path

# 你的放置逻辑
FOLDER_TO_SLIDES = {
    "January1":  [1, 2, 3, 4],
    "January2":  [5],
    "January5":  [6, 7, 8, 9],
    "January13": [10, 11, 12, 13],
    "January19": [14],
    "January20": [15, 16, 17, 18],
    "January22": [19, 20, 21, 22],
    "January30": [23, 24, 25, 26],
}

def build_slide_to_folder(mapping):
    slide_to_folder = {}
    for folder, slides in mapping.items():
        for n in slides:
            if n in slide_to_folder:
                raise ValueError(f"Slide{n} 在映射中重复：{slide_to_folder[n]} 和 {folder}")
            slide_to_folder[n] = folder
    return slide_to_folder

SLIDE_TO_FOLDER = build_slide_to_folder(FOLDER_TO_SLIDES)

def unique_path(path: Path) -> Path:
    """If target exists, generate a unique name by appending _1, _2, ..."""
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    i = 1
    while True:
        candidate = path.with_name(f"{stem}_{i}{suffix}")
        if not candidate.exists():
            return candidate
        i += 1

def safe_rename(src: Path, dst: Path) -> Path:
    """
    Safe rename handling:
    - If only case differs (Windows can be tricky), rename via a temp name.
    - If dst exists, make it unique.
    """
    dst = unique_path(dst)

    if src.parent == dst.parent and src.name.lower() == dst.name.lower():
        tmp = src.with_name(src.stem + "__tmp_rename__" + src.suffix)
        tmp = unique_path(tmp)
        src.rename(tmp)
        tmp.rename(dst)
    else:
        src.rename(dst)
    return dst

def normalize_stem(stem: str) -> str:
    # "幻灯片" -> "Slide"
    s = stem.replace("幻灯片", "Slide")
    # Slide + spaces(含全角空格) + digits -> Slide<digits>
    s = re.sub(r"Slide[ \u3000]*(\d+)", r"Slide\1", s, flags=re.IGNORECASE)
    return s

def extract_slide_number(stem: str):
    """
    尽量从文件名里抓 Slide 数字。
    优先匹配开头 Slide123，其次匹配任意位置的 Slide123。
    """
    m = re.match(r"(?i)^slide(\d+)$", stem.strip())
    if m:
        return int(m.group(1))

    m = re.search(r"(?i)slide[ \u3000]*(\d+)", stem)
    if m:
        return int(m.group(1))

    return None

def safe_move(src: Path, dst: Path) -> Path:
    """
    Move file to dst (creating parents). If dst exists, make unique.
    Use shutil.move to handle cross-device moves too.
    """
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst = unique_path(dst)
    shutil.move(str(src), str(dst))
    return dst

def main():
    root = input("请输入根文件夹路径（将递归处理所有子文件夹 PNG，并按 JanuaryX 规则移动）：").strip().strip('"').strip("'")
    root_path = Path(root)

    if not root_path.exists() or not root_path.is_dir():
        print(f"路径无效或不是文件夹：{root_path}")
        return

    # 收集全部 PNG（递归）
    png_files = [p for p in root_path.rglob("*") if p.is_file() and p.suffix.lower() == ".png"]
    if not png_files:
        print("未找到任何 PNG 文件。")
        return

    renamed = 0
    moved = 0
    skipped = 0
    unmapped = 0
    failed = 0

    for f in sorted(png_files, key=lambda x: str(x).lower()):
        try:
            # 1) 先把名称/扩展名规范化
            new_stem = normalize_stem(f.stem)
            slide_num = extract_slide_number(new_stem)

            if slide_num is not None:
                canonical_name = f"Slide{slide_num}.png"
            else:
                canonical_name = f"{new_stem}.png"

            # 统一扩展名为 .png
            desired_path_same_folder = f.with_name(canonical_name)

            # 若需要重命名（含 .PNG -> .png / 幻灯片 -> Slide）
            if desired_path_same_folder.name != f.name:
                f = safe_rename(f, desired_path_same_folder)
                renamed += 1

            # 2) 决定要放到哪个 January 文件夹
            #    只有能识别 slide_num 且在映射内才移动
            if slide_num is None:
                unmapped += 1
                continue

            folder_name = SLIDE_TO_FOLDER.get(slide_num)
            if not folder_name:
                unmapped += 1
                continue

            target_dir = root_path / folder_name
            target_path = target_dir / f.name

            # 已经在正确目录且名字正确就跳过
            if f.parent.resolve() == target_dir.resolve():
                skipped += 1
                continue

            # 3) 移动
            final_dst = safe_move(f, target_path)
            moved += 1
            print(f"✔ Move: Slide{slide_num} -> {final_dst}")

        except Exception as e:
            failed += 1
            print(f"✘ 失败：{f}，原因：{e}")

    print("\n========== 汇总 ==========")
    print(f"重命名：{renamed}")
    print(f"移动：  {moved}")
    print(f"跳过：  {skipped}（已在目标文件夹）")
    print(f"未映射：{unmapped}（无法识别 Slide编号 或 不在你给的范围内）")
    print(f"失败：  {failed}")

if __name__ == "__main__":
    main()
