# 将路径下（包括子文件夹）内的png文件中的幻灯片改成Slide

import os


# 遍历目录并重命名PNG文件
def rename_png_files(directory):
    for root, dirs, files in os.walk(directory):
        for file in files:
            # 去掉前后空格并判断文件类型
            file = file.strip()
            if file.lower().endswith('.png') and '幻灯片' in file:
                old_file_path = os.path.join(root, file)
                new_file_name = file.replace('幻灯片', 'Slide')
                new_file_path = os.path.join(root, new_file_name)

                # 输出调试信息
                print(f"Found file: {old_file_path}")
                print(f"New file name: {new_file_path}")

                # 重命名文件
                os.rename(old_file_path, new_file_path)
                print(f"Renamed: {old_file_path} -> {new_file_path}")
            else:
                # 输出调试信息，确保文件被识别
                print(f"Skipped: {file}")


# 输入文件夹路径
folder_path = input("请输入文件夹路径：")
rename_png_files(folder_path)
