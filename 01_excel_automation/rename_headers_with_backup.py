import os
from pathlib import Path
from openpyxl import load_workbook
from datetime import datetime
import shutil

def is_valid_xlsx(path: Path) -> bool:
    # 跳过 Excel 打开时产生的临时锁文件
    if path.name.startswith("~$"):
        return False
    return path.is_file() and path.suffix.lower() == ".xlsx"

def backup_file(src: Path, backup_root: Path) -> Path:
    """
    将原文件按相对路径备份到 backup_root 下，避免同名冲突。
    """
    rel = src.relative_to(root_dir)
    dst = backup_root / rel
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    return dst

if __name__ == "__main__":
    input_path = input("请输入根文件夹路径：").strip().strip('"').strip("'")
    root_dir = Path(input_path)

    if not root_dir.exists() or not root_dir.is_dir():
        raise SystemExit(f"路径不存在或不是文件夹：{root_dir}")

    # 备份目录（同级目录下创建）
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_root = root_dir.parent / f"{root_dir.name}_backup_{timestamp}"
    do_backup = True  # 如果你不想备份，改成 False

    xlsx_files = [p for p in root_dir.rglob("*.xlsx") if is_valid_xlsx(p)]

    if not xlsx_files:
        print("未找到任何 .xlsx 文件。")
        raise SystemExit(0)

    print(f"发现 {len(xlsx_files)} 个 .xlsx 文件，将开始处理……")
    if do_backup:
        print(f"备份目录：{backup_root}")

    success, failed = 0, 0
    for file_path in xlsx_files:
        try:
            # 备份
            if do_backup:
                backup_file(file_path, backup_root)

            wb = load_workbook(file_path)
            ws = wb.worksheets[0]  # 第一个工作表

            ws["E1"].value = "CategoryLevel1"
            ws["F1"].value = "CategoryLevel2"

            wb.save(file_path)
            wb.close()

            success += 1
            print(f"[OK] {file_path}")
        except Exception as e:
            failed += 1
            print(f"[FAIL] {file_path} -> {e}")

    print("\n处理完成。")
    print(f"成功：{success}  失败：{failed}")
    if do_backup:
        print(f"已备份到：{backup_root}")
