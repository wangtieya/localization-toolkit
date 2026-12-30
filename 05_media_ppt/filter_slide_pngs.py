import os
import shutil

LATAM_KEEP = {1, 2, 3, 5, 6, 7, 8, 11, 12, 14, 21, 22, 23, 25, 26, 29, 31}
GLOBAL_KEEP = {1, 2, 3, 5, 7, 8, 10, 17, 18, 19, 21, 22, 25, 27}

LATAM_FOLDERS = {"pt-br", "es-las"}  # folder name match (case-insensitive)


def stem_to_int(stem: str):
    """Convert filename stem to int if it's purely digits (allow leading zeros)."""
    if stem.isdigit():
        try:
            return int(stem)
        except Exception:
            return None
    return None


def filter_pngs_in_folder(folder_path: str, keep_set: set[int]):
    filtered_dir = os.path.join(folder_path, "__filtered_out__")
    moved = 0
    kept = 0

    for name in os.listdir(folder_path):
        full = os.path.join(folder_path, name)

        # skip directories (including __filtered_out__)
        if os.path.isdir(full):
            continue

        # only process .png
        if not name.lower().endswith(".png"):
            continue

        stem, _ = os.path.splitext(name)

        # only keep exact numeric names like "1.png", "02.png"
        num = stem_to_int(stem)
        if num is not None and num in keep_set:
            kept += 1
            continue

        # move out
        os.makedirs(filtered_dir, exist_ok=True)
        dst = os.path.join(filtered_dir, name)

        # avoid overwrite
        if os.path.exists(dst):
            base, ext = os.path.splitext(name)
            k = 1
            while True:
                candidate = os.path.join(filtered_dir, f"{base}__dup{k}{ext}")
                if not os.path.exists(candidate):
                    dst = candidate
                    break
                k += 1

        shutil.move(full, dst)
        moved += 1

    return kept, moved


def main():
    root = input('请输入根目录路径（包含多个图片文件夹）: ').strip().strip('"')
    if not root or not os.path.isdir(root):
        print("路径不存在或不是文件夹。")
        return

    total_folders = 0
    total_moved = 0
    total_kept = 0

    # walk all subfolders (skip root itself)
    for dirpath, dirnames, filenames in os.walk(root):
        if dirpath == root:
            continue

        folder_name = os.path.basename(dirpath).lower()

        # choose rule
        if folder_name in LATAM_FOLDERS:
            keep_set = LATAM_KEEP
            rule = "LATAM"
        else:
            keep_set = GLOBAL_KEEP
            rule = "GLOBAL"

        kept, moved = filter_pngs_in_folder(dirpath, keep_set)
        if kept or moved:
            total_folders += 1
            total_kept += kept
            total_moved += moved
            print(f"[{rule}] {dirpath} -> kept {kept}, moved_out {moved}")

    print("\n完成。")
    print(f"处理到的文件夹数: {total_folders}")
    print(f"保留的PNG数量: {total_kept}")
    print(f"移出（到 __filtered_out__）的PNG数量: {total_moved}")


if __name__ == "__main__":
    main()
