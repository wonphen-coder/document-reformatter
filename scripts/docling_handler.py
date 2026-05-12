# -*- coding: utf-8 -*-
"""基于 Docling 的文档解析和图片提取模块"""

from pathlib import Path
from docling.document_converter import DocumentConverter
from docling_core.types.doc import PictureItem, TableItem
from docling.datamodel.base_models import InputFormat
import os

def extract_images_with_docling(input_doc_path, output_dir):
    """
    使用 Docling 提取文档中的所有图片
    
    Args:
        input_doc_path: 输入文档路径
        output_dir: 输出目录
        
    Returns:
        图片信息列表，包含路径和在文档中的位置信息
    """
    input_doc_path = Path(input_doc_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    # 创建文档转换器（自动检测格式）
    doc_converter = DocumentConverter()
    
    try:
        # 转换文档
        conv_res = doc_converter.convert(input_doc_path)
        doc_filename = conv_res.input.file.stem
        
        image_info = []
        table_counter = 0
        picture_counter = 0
        
        # 遍历文档元素
        for element, level in conv_res.document.iterate_items():
            if isinstance(element, TableItem):
                # 表格图片
                table_counter += 1
                img_path = output_dir / f"{doc_filename}-table-{table_counter}.png"
                try:
                    element.get_image(conv_res.document).save(img_path, "PNG")
                    image_info.append({
                        'path': str(img_path),
                        'type': 'table',
                        'index': table_counter,
                        'original_name': f"table-{table_counter}"
                    })
                except Exception as e:
                    print(f"提取表格图片失败: {e}")
                    
            elif isinstance(element, PictureItem):
                # 普通图片
                picture_counter += 1
                img_path = output_dir / f"{doc_filename}-picture-{picture_counter}.png"
                try:
                    element.get_image(conv_res.document).save(img_path, "PNG")
                    image_info.append({
                        'path': str(img_path),
                        'type': 'picture',
                        'index': picture_counter,
                        'original_name': f"picture-{picture_counter}"
                    })
                except Exception as e:
                    print(f"提取图片失败: {e}")
        
        print(f"Docling 提取完成: {len(image_info)} 个图片")
        return image_info
        
    except Exception as e:
        print(f"Docling 解析失败: {e}")
        return None


def convert_to_markdown_with_docling(input_doc_path, output_dir):
    """
    使用 Docling 将文档转换为 Markdown（保留图片引用）

    Args:
        input_doc_path: 输入文档路径
        output_dir: 输出目录

    Returns:
        (Markdown 路径, Markdown 内容, 图片信息列表)
    """
    input_doc_path = Path(input_doc_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    doc_converter = DocumentConverter()

    try:
        conv_res = doc_converter.convert(input_doc_path)

        # 提取图片到 output_dir/images/
        images_dir = output_dir / "images"
        images_dir.mkdir(parents=True, exist_ok=True)
        image_info = extract_images_with_docling(input_doc_path, images_dir)

        # 获取 Markdown 内容
        md_content = conv_res.document.export_to_markdown()

        # 将 <!-- image --> 注释替换为实际的图片引用
        if image_info:
            image_counter = 0
            new_md_content = []
            for line in md_content.split('\n'):
                if '<!-- image -->' in line:
                    if image_counter < len(image_info):
                        img_name = os.path.basename(image_info[image_counter]['path'])
                        line = f"![](images/{img_name})"
                        image_counter += 1
                new_md_content.append(line)
            md_content = '\n'.join(new_md_content)
            print(f"已替换 {image_counter} 个图片注释")

        # 保存 Markdown 文件到 output_dir
        md_path = output_dir / f"{input_doc_path.stem}.md"
        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(md_content)

        print(f"Docling 转换完成: {md_path}")
        return str(md_path), md_content, image_info

    except Exception as e:
        print(f"Docling 转换失败: {e}")
        return None, None, None


def is_docling_available():
    """检查 Docling 是否可用"""
    try:
        import docling
        import docling_core
        return True
    except ImportError:
        return False


# 测试函数
if __name__ == "__main__":
    test_doc = r"D:\新建文件夹\新建文件夹\青岛恒天翼-武穴市应急管理信息化综合应用平台项目建设方案.docx"
    output_dir = r"D:\docx_out\docling_test"
    
    if is_docling_available():
        print("Docling 可用")
        print(f"测试文档: {test_doc}")
        
        # 测试提取图片
        images = extract_images_with_docling(test_doc, output_dir)
        if images:
            print(f"提取到 {len(images)} 个图片")
            for img in images:
                print(f"  - {img['path']} ({img['type']})")
        
        # 测试转换为 Markdown
        print("\n正在转换为 Markdown...")
        md_content, md_images = convert_to_markdown_with_docling(test_doc, output_dir)
        if md_content:
            print(f"Markdown 内容长度: {len(md_content)} 字符")
            print(f"Markdown 中图片数: {len(md_images) if md_images else 0}")
    else:
        print("Docling 不可用，请安装: pip install docling pillow")
