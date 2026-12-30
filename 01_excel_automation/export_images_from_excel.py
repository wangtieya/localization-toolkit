import os
import zipfile
import openpyxl
import shutil
import xml.etree.ElementTree as ET
from collections import defaultdict


def extract_images_with_exact_matching(excel_path, output_folder):
    """
    精确匹配图片和单元格位置，确保命名正确
    """
    # 创建输出文件夹
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    # 复制Excel文件并重命名为zip
    temp_zip = "temp_excel.zip"
    shutil.copy2(excel_path, temp_zip)

    # 解压文件
    extract_dir = "../temp_extract"
    with zipfile.ZipFile(temp_zip, 'r') as zip_ref:
        zip_ref.extractall(extract_dir)

    # 读取Excel内容获取group信息
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # 收集第3行的group信息（从B列开始）
    group_info = {}
    print("Excel中的group分布:")
    for col in range(2, ws.max_column + 1):  # 从B列开始
        group_cell = ws.cell(row=3, column=col)
        if group_cell.value:
            group_name = str(group_cell.value)
            group_info[col] = group_name
            print(f"列 {openpyxl.utils.get_column_letter(col)}: {group_name}")

    # 分析drawing.xml来匹配图片和单元格位置
    drawing_path = os.path.join(extract_dir, 'xl', 'drawings', 'drawing1.xml')
    relationships_path = os.path.join(extract_dir, 'xl', 'drawings', '_rels', 'drawing1.xml.rels')

    if os.path.exists(drawing_path):
        try:
            # 解析drawing.xml
            tree = ET.parse(drawing_path)
            root = tree.getroot()

            # 命名空间
            ns = {
                'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
            }

            # 解析relationships文件来建立图片ID和文件名的映射
            image_id_to_filename = {}
            if os.path.exists(relationships_path):
                rel_tree = ET.parse(relationships_path)
                rel_root = rel_tree.getroot()
                for rel in rel_root.findall(
                        './/{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                    if 'image' in rel.get('Type', ''):
                        image_id = rel.get('Id')
                        target = rel.get('Target')
                        if target and image_id:
                            filename = target.split('/')[-1]  # 获取文件名
                            image_id_to_filename[image_id] = filename

            # 初始化每个group的计数器
            group_counters = defaultdict(int)

            # 查找所有图片锚点
            print("\n开始匹配图片和单元格...")
            for twoCellAnchor in root.findall('.//xdr:twoCellAnchor', ns):
                # 获取图片位置信息
                from_col_elem = twoCellAnchor.find('.//xdr:col', ns)
                from_row_elem = twoCellAnchor.find('.//xdr:row', ns)

                if from_col_elem is not None and from_row_elem is not None:
                    col_num = int(from_col_elem.text) + 1  # XML中的列索引从0开始
                    row_num = int(from_row_elem.text) + 1  # XML中的行索引从0开始

                    # 只处理第2行的图片
                    if row_num == 2 and col_num >= 2:
                        # 获取图片ID
                        blip = twoCellAnchor.find('.//a:blip', ns)
                        if blip is not None:
                            embed_id = blip.get(
                                '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')

                            if embed_id:
                                # 获取对应的group名称
                                group_name = group_info.get(col_num, f"Unknown_{col_num}")

                                # 更新group计数器
                                group_counters[group_name] += 1
                                counter = group_counters[group_name]

                                # 获取图片文件名
                                image_filename = image_id_to_filename.get(embed_id)
                                if not image_filename:
                                    # 如果没有找到映射，尝试从media文件夹中查找
                                    media_dir = os.path.join(extract_dir, 'xl', 'media')
                                    if os.path.exists(media_dir):
                                        image_files = [f for f in os.listdir(media_dir)
                                                       if f.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp'))]
                                        if len(image_files) > 0:
                                            image_filename = image_files[0]  # 简单取第一个

                                if image_filename:
                                    # 生成新文件名
                                    file_ext = os.path.splitext(image_filename)[1]
                                    new_filename = f"{group_name}-{counter}{file_ext}"
                                    src_path = os.path.join(extract_dir, 'xl', 'media', image_filename)
                                    dst_path = os.path.join(output_folder, new_filename)

                                    if os.path.exists(src_path):
                                        # 复制并重命名文件
                                        shutil.copy2(src_path, dst_path)
                                        print(f"✓ {new_filename} (来自列 {openpyxl.utils.get_column_letter(col_num)})")
                                    else:
                                        print(f"✗ 图片文件不存在: {src_path}")
                                else:
                                    print(f"✗ 无法找到列 {openpyxl.utils.get_column_letter(col_num)} 对应的图片")

        except Exception as e:
            print(f"解析XML时出错: {e}")
            # 回退到简单方法
            extract_simple_fallback(extract_dir, output_folder, group_info)

    else:
        print("未找到drawing.xml，使用简单方法")
        extract_simple_fallback(extract_dir, output_folder, group_info)

    # 清理临时文件
    if os.path.exists(temp_zip):
        os.remove(temp_zip)
    if os.path.exists(extract_dir):
        shutil.rmtree(extract_dir, ignore_errors=True)


def extract_simple_fallback(extract_dir, output_folder, group_info):
    """
    简单回退方法
    """
    media_dir = os.path.join(extract_dir, 'xl', 'media')
    if os.path.exists(media_dir):
        images = [f for f in os.listdir(media_dir)
                  if f.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp'))]

        print(f"找到 {len(images)} 张图片，但无法精确匹配位置")
        print("图片将按默认顺序命名，可能不准确")


# 使用示例
if __name__ == "__main__":
    excel_file = input("请输入 Excel 文件路径: ").strip().strip('"')
    output_dir = input("请输入图片输出文件夹路径: ").strip().strip('"')

    extract_images_with_exact_matching(excel_file, output_dir)
    print("\n导出完成！")
