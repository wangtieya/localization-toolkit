import os
from pptx import Presentation


def get_first_non_empty_line(text):
    """从文本中提取第一行非空的字符串作为日期"""
    if not text:
        return "No Notes"
    lines = text.splitlines()
    for line in lines:
        clean_line = line.strip()
        if clean_line:  # 找到第一行有内容的文本
            return clean_line
    return "No Notes"


def process_pptx(filepath, filename):
    """处理单个PPT文件并提取日期和页码关系"""
    try:
        prs = Presentation(filepath)
    except Exception as e:
        print(f"无法打开文件 {filename}: {e}")
        return

    print(f"\n# --- {filename} 的提取结果 ---")

    results = []
    current_date = None
    start_slide = None
    end_slide = None

    for i, slide in enumerate(prs.slides):
        slide_num = i + 1  # 页码从1开始
        date_line = "No Notes"

        # 检查是否有备注
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            notes_text = slide.notes_slide.notes_text_frame.text
            date_line = get_first_non_empty_line(notes_text)

        # 分组逻辑：如果日期和当前记录的日期相同，更新结束页码
        if date_line == current_date:
            end_slide = slide_num
        else:
            # 如果日期不同，且之前已经有记录，则保存上一组记录
            if current_date is not None:
                results.append((current_date, start_slide, end_slide))

            # 开启新的记录
            current_date = date_line
            start_slide = slide_num
            end_slide = slide_num

    # 保存最后一组记录
    if current_date is not None:
        results.append((current_date, start_slide, end_slide))

    # 打印结果 (已加入单页判断逻辑)
    if not results:
        print("未找到任何幻灯片。")
    else:
        for res in results:
            date = res[0]
            start = res[1]
            end = res[2]

            # 判断 Start 和 End 是否是同一页
            if start == end:
                print(f'            "{date}": expand_slides({start}),')
            else:
                print(f'            "{date}": expand_slides({start}, {end}),')


def main():
    # 1. 让用户输入文件夹路径
    folder_path = input("请输入包含PPT文件的文件夹路径: ").strip()

    # 去除路径两端可能存在的引号
    folder_path = folder_path.strip('"').strip("'")

    if not os.path.isdir(folder_path):
        print("错误：输入的路径不是一个有效的文件夹！")
        return

    # 2. 查找文件夹下的所有 .pptx 文件
    pptx_files = [f for f in os.listdir(folder_path) if f.endswith('.pptx') and not f.startswith('~$')]

    if not pptx_files:
        print("在该文件夹下没有找到 .pptx 文件。")
        return

    print(f"找到 {len(pptx_files)} 个 PPT 文件，开始处理...")

    # 3. 遍历并处理每个文件
    for filename in pptx_files:
        filepath = os.path.join(folder_path, filename)
        process_pptx(filepath, filename)


if __name__ == "__main__":
    main()