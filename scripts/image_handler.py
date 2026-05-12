# -*- coding: utf-8 -*-
"""
图片处理模块 v3.4
负责图片的提取、转换、尺寸计算和 Markdown 引用替换

v3.4 (2026-05-09):
  - 添加 v:fill 元素支持（VML图片填充，修复rId16丢失问题）
  - 改进 traverse_element 深度优先遍历，扫描所有XML元素
"""

import os
import re
import shutil
import base64
import zipfile
from PIL import Image
from docx import Document


SUPPORTED_IMAGE_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.tif')
CONVERTIBLE_IMAGE_EXTENSIONS = ('.emf', '.wmf')


def create_placeholder_image(output_path, width=400, height=200, text="无法提取的图片对象"):
    """
    创建一个占位符 PNG 图片，用于无法提取的 OLE/Visio 对象

    Args:
        output_path: 输出文件路径
        width: 图片宽度
        height: 图片高度
        text: 显示的提示文字

    Returns:
        bool: 是否成功创建
    """
    try:
        from PIL import Image, ImageDraw, ImageFont
        import os

        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        img = Image.new('RGB', (width, height), color='white')
        draw = ImageDraw.Draw(img)

        # 画红色边框
        draw.rectangle([(2, 2), (width - 3, height - 3)], outline='red', width=3)

        # 画对角线（表示无法显示）
        draw.line([(10, 10), (width - 10, height - 10)], fill='lightgray', width=2)
        draw.line([(width - 10, 10), (10, height - 10)], fill='lightgray', width=2)

        # 写提示文字
        try:
            # 尝试使用系统中文字体
            font = ImageFont.truetype("msyh.ttc", 16)  # 微软雅黑
        except (OSError, IOError):
            try:
                font = ImageFont.truetype("simsun.ttc", 16)  # 宋体
            except (OSError, IOError):
                font = ImageFont.load_default()

        bbox = draw.textbbox((0, 0), text, font=font)
        text_w = bbox[2] - bbox[0]
        text_h = bbox[3] - bbox[1]
        x = (width - text_w) // 2
        y = (height - text_h) // 2
        draw.text((x, y), text, fill='red', font=font)

        # 底部标注
        draw.text((10, height - 25), "请从源文档手动截图替换", fill='gray', font=font)

        img.save(output_path, 'PNG')
        return True
    except Exception as e:
        print(f"创建占位符图片失败: {e}")
        return False


def extract_images_from_docx(docx_path, output_dir):
    """
    从 DOCX 文档中提取所有图片，保持与原文档相同的顺序
    
    优先使用ZIP包直接提取方法，确保尽可能多的图片被提取
    
    Args:
        docx_path: DOCX 文件路径
        output_dir: 图片输出目录
    
    Returns:
        图片信息列表，每个元素包含 id, path, ext
    """
    os.makedirs(output_dir, exist_ok=True)
    
    # 优先尝试ZIP包直接提取方法（更可靠）
    try:
        images = extract_images_from_docx_zip(docx_path, output_dir)
        if images:
            print(f"ZIP方法成功提取 {len(images)} 个图片")
            return images
    except Exception as e:
        print(f"ZIP方法提取失败: {e}，尝试传统方法")
    
    # 降级到传统XML解析方法
    try:
        images = extract_images_from_docx_xml(docx_path, output_dir)
        print(f"XML方法提取 {len(images)} 个图片")
        return images
    except Exception as e:
        print(f"XML方法提取失败: {e}，尝试直接ZIP提取")
    
    # 最后尝试直接ZIP提取
    images = extract_images_direct_zip(docx_path, output_dir)
    print(f"直接ZIP提取 {len(images)} 个图片")
    return images


def extract_images_from_docx_zip(docx_path, output_dir):
    """
    方法1：使用ZIP包直接提取DOCX中的所有图片（最可靠）
    
    改进版（v3.3）：深度优先遍历 document.xml 的所有元素，
    不仅扫描段落，还扫描表格、文本框、SmartArt等，
    确保按文档实际顺序提取所有图片。
    
    Args:
        docx_path: DOCX 文件路径
        output_dir: 图片输出目录
    
    Returns:
        图片信息列表
    """
    import xml.etree.ElementTree as ET
    
    images = []
    image_id = 0
    
    with zipfile.ZipFile(docx_path, 'r') as zip_ref:
        # 1. 解析 document.xml.rels 获取 rId -> media 文件路径的映射
        rId_to_media = {}
        rels_path = 'word/_rels/document.xml.rels'
        if rels_path in zip_ref.namelist():
            rels_xml = zip_ref.read(rels_path)
            rels_root = ET.fromstring(rels_xml)
            for rel in rels_root:
                rId = rel.get('Id', '')
                target = rel.get('Target', '')
                # 只关心指向 media 的关系
                if 'media/' in target:
                    # Target 可能是相对路径如 "media/image1.png"，需规范化
                    if target.startswith('/'):
                        media_path = target[1:]
                    else:
                        media_path = 'word/' + target
                    rId_to_media[rId] = media_path
            print(f"在 relationships 中找到 {len(rId_to_media)} 个图片关系映射")
        
        # 2. 深度优先遍历 document.xml 获取图片在文档中出现的顺序
        ordered_items = []  # (type, rId, media_path_or_none)
        seen_rIds = set()
        
        doc_xml_path = 'word/document.xml'
        if doc_xml_path in zip_ref.namelist():
            doc_xml = zip_ref.read(doc_xml_path)
            doc_root = ET.fromstring(doc_xml)
            
            # 改进：深度优先遍历所有元素，不仅限段落
            def traverse_element(element, depth=0):
                """递归遍历元素，查找图片引用"""
                # 检查 drawing 中的 blip 引用（新格式）
                for blip in element.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}blip'):
                    embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                    if embed and embed not in seen_rIds:
                        if embed in rId_to_media:
                            ordered_items.append(('drawing', embed, rId_to_media[embed]))
                        else:
                            ordered_items.append(('drawing', embed, None))
                        seen_rIds.add(embed)
                
                # 检查 VML fill 引用（图片填充，用于 v:rect 等形状）
                for fill in element.iter('{urn:schemas-microsoft-com:vml}fill'):
                    rid = fill.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                    if rid and rid not in seen_rIds:
                        if rid in rId_to_media:
                            ordered_items.append(('vml_fill', rid, rId_to_media[rid]))
                        else:
                            ordered_items.append(('vml_fill', rid, None))
                        seen_rIds.add(rid)
                
                # 检查 imagedata 引用（旧格式 VML，用于 w:pict）
                for imagedata in element.iter('{urn:schemas-microsoft-com:vml}imagedata'):
                    rid = imagedata.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                    if rid and rid not in seen_rIds:
                        if rid in rId_to_media:
                            ordered_items.append(('pict', rid, rId_to_media[rid]))
                        else:
                            ordered_items.append(('ole_object', rid, None))
                        seen_rIds.add(rid)
                
                # 递归遍历子元素（深度优先）
                for child in element:
                    traverse_element(child, depth + 1)
            
            # 从根元素开始遍历
            traverse_element(doc_root)
            
            print(f"按文档顺序找到 {len(ordered_items)} 个图片/对象引用")
        else:
            print(f"未找到 {doc_xml_path}，将按文件名排序")
        
        # 3. 构建有序媒体路径列表，为缺失的创建占位符
        ordered_media_paths = []
        placeholders = {}  # image_id -> placeholder_path
        
        for i, (kind, rId, media_path) in enumerate(ordered_items):
            if media_path:
                ordered_media_paths.append(media_path)
            else:
                # 无法提取的对象，创建占位符
                placeholder_name = f"placeholder_{i}"
                placeholder_path = os.path.join(output_dir, f"{placeholder_name}.png")
                create_placeholder_image(
                    placeholder_path,
                    text=f"无法提取的对象对象 (OLE/Visio)\n请从源文档手动截图替换"
                )
                placeholders[i] = placeholder_path
                ordered_media_paths.append(placeholder_path)
                print(f"  占位符: {kind} rId={rId} -> {placeholder_name}.png")
        
        if not ordered_media_paths:
            # 降级：按文件名排序
            media_files = [f for f in zip_ref.namelist() if f.startswith('word/media/')]
            def sort_key(filename):
                name = os.path.splitext(os.path.basename(filename))[0]
                num_str = ''.join(c for c in name if c.isdigit())
                return int(num_str) if num_str else 0
            media_files.sort(key=sort_key)
            ordered_media_paths = media_files
        
        print(f"在ZIP包中准备提取 {len(ordered_media_paths)} 个媒体文件")
        
        for media_file in ordered_media_paths:
            filename = os.path.basename(media_file)
            ext = os.path.splitext(filename)[1].lower().replace('.', '')
            
            # 确保扩展名有效
            if ext not in ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'emf', 'wmf', 'tiff', 'tif']:
                ext = 'png'
            
            target_filename = f"image_{image_id}.{ext}"
            target_path = os.path.join(output_dir, target_filename)
            
            # 提取文件
            try:
                with zip_ref.open(media_file) as source, open(target_path, 'wb') as target:
                    target.write(source.read())
            except KeyError:
                print(f"ZIP中未找到文件: {media_file}，跳过")
                continue
            
            # 如果是可转换格式，转换为PNG
            if ext.lower() in CONVERTIBLE_IMAGE_EXTENSIONS:
                png_path = convert_image_to_png(target_path, output_dir)
                if png_path:
                    images.append({
                        'id': image_id,
                        'path': png_path,
                        'ext': 'png',
                        'original_ext': ext
                    })
                else:
                    images.append({
                        'id': image_id,
                        'path': target_path,
                        'ext': ext,
                        'original_ext': ext
                    })
            else:
                images.append({
                    'id': image_id,
                    'path': target_path,
                    'ext': ext
                })
            
            image_id += 1
    
    return images


def extract_images_from_docx_xml(docx_path, output_dir):
    """
    方法2：通过XML解析提取图片（传统方法，支持新旧格式）

    同时处理 drawing（新格式）和 pict/object（旧格式）两种图片存储方式，
    按文档中出现的先后顺序提取，保持图片与文字的对应关系。

    Args:
        docx_path: DOCX 文件路径
        output_dir: 图片输出目录

    Returns:
        图片信息列表
    """
    doc = Document(docx_path)

    # 收集所有图片关系的 rId，按文档顺序
    image_order = []  # [(rId, para_idx)]

    for para_idx, para in enumerate(doc.paragraphs):
        for run in para.runs:
            if not hasattr(run, '_element'):
                continue

            # 新格式：w:drawing
            drawings = run._element.findall(
                './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing'
            )
            for drawing in drawings:
                blips = drawing.findall(
                    './/{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
                )
                for blip in blips:
                    embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                    if embed and embed not in [item[0] for item in image_order]:
                        image_order.append((embed, para_idx))

            # 旧格式：w:pict / w:object
            picts = run._element.findall(
                './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pict'
            )
            for pict in picts:
                embeds = pict.findall('.//{http://schemas.openxmlformats.org/officeDocument/2006/relationships}imagedata')
                if not embeds:
                    # 尝试其他属性
                    for elem in pict.iter():
                        tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
                        if tag == 'imagedata':
                            rid = elem.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                            if rid and rid not in [item[0] for item in image_order]:
                                image_order.append((rid, para_idx))
                else:
                    for imgdata in embeds:
                        rid = imgdata.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                        if rid and rid not in [item[0] for item in image_order]:
                            image_order.append((rid, para_idx))

            # 旧格式：w:object
            objects = run._element.findall(
                './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}object'
            )
            for obj in objects:
                embeds = obj.findall('.//{http://schemas.openxmlformats.org/officeDocument/2006/relationships}imagedata')
                for imgdata in embeds:
                    rid = imgdata.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                    if rid and rid not in [item[0] for item in image_order]:
                        image_order.append((rid, para_idx))

    print(f"XML方法找到 {len(image_order)} 个图片引用")

    # 构建 rId 到关系的映射
    rels_dict = {rel.rId: rel for rel in doc.part.rels.values()}

    # 按文档顺序提取图片
    images = []
    image_id = 0

    for rId, para_idx in image_order:
        if rId not in rels_dict:
            continue

        rel = rels_dict[rId]
        try:
            image_data = rel.target_part.blob
            ext = rel.target_ref.split('.')[-1].lower()

            if ext not in ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'emf', 'wmf', 'tiff', 'tif']:
                ext = 'png'

            image_filename = f"image_{image_id}.{ext}"
            image_path = os.path.join(output_dir, image_filename)

            with open(image_path, 'wb') as f:
                f.write(image_data)

            if ext.lower() in CONVERTIBLE_IMAGE_EXTENSIONS:
                png_path = convert_image_to_png(image_path, output_dir)
                if png_path:
                    images.append({
                        'id': image_id,
                        'path': png_path,
                        'ext': 'png',
                        'original_ext': ext
                    })
                else:
                    images.append({
                        'id': image_id,
                        'path': image_path,
                        'ext': ext,
                        'original_ext': ext
                    })
            else:
                images.append({
                    'id': image_id,
                    'path': image_path,
                    'ext': ext
                })

            image_id += 1
        except Exception as e:
            print(f"提取图片失败 (rId={rId}): {e}")
            continue

    return images


def extract_images_direct_zip(docx_path, output_dir):
    """
    方法3：直接从ZIP提取（兜底方案）

    与 extract_images_from_docx_zip 类似，但不进行排序，直接按ZIP内部顺序提取。

    Args:
        docx_path: DOCX 文件路径
        output_dir: 图片输出目录

    Returns:
        图片信息列表
    """
    images = []
    image_id = 0

    with zipfile.ZipFile(docx_path, 'r') as zip_ref:
        media_files = [f for f in zip_ref.namelist() if 'media/' in f]

        for media_file in media_files:
            filename = os.path.basename(media_file)
            ext = os.path.splitext(filename)[1].lower().replace('.', '')

            if ext not in ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'emf', 'wmf', 'tiff', 'tif']:
                ext = 'png'

            target_filename = f"image_{image_id}.{ext}"
            target_path = os.path.join(output_dir, target_filename)

            with zip_ref.open(media_file) as source, open(target_path, 'wb') as target:
                target.write(source.read())

            images.append({
                'id': image_id,
                'path': target_path,
                'ext': ext
            })

            image_id += 1

    return images


def is_image_supported(image_path):
    """检查图片格式是否被支持"""
    return image_path.lower().endswith(SUPPORTED_IMAGE_EXTENSIONS)


def is_image_convertible(image_path):
    """检查图片是否可以转换"""
    return image_path.lower().endswith(CONVERTIBLE_IMAGE_EXTENSIONS)


def convert_image_to_png(image_path, output_dir=None):
    """
    将非 PNG 格式的图片转换为 PNG
    
    Args:
        image_path: 图片路径
        output_dir: 输出目录，默认与原图相同目录
    
    Returns:
        转换后的 PNG 路径，失败返回 None
    """
    if output_dir is None:
        output_dir = os.path.dirname(image_path)
    
    try:
        img = Image.open(image_path)
        
        # 转换为 RGB 模式（PNG 不支持 RGBA）
        if img.mode in ('RGBA', 'LA', 'P'):
            # 创建白色背景
            background = Image.new('RGB', img.size, (255, 255, 255))
            if img.mode == 'P':
                img = img.convert('RGBA')
            background.paste(img, mask=img.split()[-1] if img.mode == 'RGBA' else None)
            img = background
        elif img.mode != 'RGB':
            img = img.convert('RGB')
        
        base_name = os.path.splitext(os.path.basename(image_path))[0]
        png_path = os.path.join(output_dir, f"{base_name}.png")
        img.save(png_path, 'PNG')
        
        print(f"图片转换成功: {image_path} -> {png_path}")
        return png_path
    except Exception as e:
        print(f"图片转换失败 {image_path}: {e}")
        return None


def is_small_icon(image_path, width_px, height_px):
    """
    检查图片是否为小图标
    
    Args:
        image_path: 图片路径
        width_px: 宽度（像素）
        height_px: 高度（像素）
    
    Returns:
        True 如果是小图标
    """
    # 完全小于 100x100
    if width_px < 100 and height_px < 100:
        return True
    # 极小图标
    if width_px <= 32 and height_px <= 32:
        return True
    # 长条形图标
    if (width_px < 20 and height_px < 100) or (height_px < 20 and width_px < 100):
        return True
    # 极端比例的细小图片
    aspect_ratio = width_px / height_px if height_px > 0 else 1
    if (width_px < 50 or height_px < 50) and (aspect_ratio < 0.2 or aspect_ratio > 5):
        return True
    return False


def get_image_dimensions(image_path):
    """
    获取图片尺寸
    
    Args:
        image_path: 图片路径
    
    Returns:
        (宽度, 高度) 元组，获取失败返回 (0, 0)
    """
    try:
        with Image.open(image_path) as img:
            return img.size
    except Exception as e:
        print(f"获取图片尺寸失败 {image_path}: {e}")
        return (0, 0)


def calculate_image_size(width_px, height_px, max_width_inches=5.77):
    """
    计算图片在文档中的显示尺寸
    
    Args:
        width_px: 原始宽度（像素）
        height_px: 原始高度（像素）
        max_width_inches: 最大宽度（英寸）
    
    Returns:
        (宽度, 高度) 元组（英寸）
    """
    if width_px <= 0 or height_px <= 0:
        return (max_width_inches, 1.0)
    
    aspect = width_px / height_px
    w_inches = width_px / 96.0  # 假设 96 DPI
    h_inches = height_px / 96.0
    
    # 如果宽度超过阈值，按比例缩小
    threshold = max_width_inches / 3
    if w_inches > threshold:
        w = max_width_inches
        h = w / aspect
    else:
        w = w_inches
        h = h_inches
    
    # 如果高度超过页面高度的 80%，也进行缩放
    max_height = 7.5  # 假设页面高度 9.69 - 边距
    if h > max_height:
        h = max_height
        w = h * aspect
    
    return (max(w, 0.5), max(h, 0.5))


def replace_images_in_md(md_content, image_dir, images):
    """
    替换 Markdown 中的图片引用
    
    支持两种格式：
    1. data:image/ 格式（markitdown 生成）
    2. ![]() 格式（Marker 生成或相对路径）
    
    Args:
        md_content: Markdown 内容
        image_dir: 图片目录
        images: 图片路径列表
    
    Returns:
        替换后的 Markdown 内容
    """
    # 匹配 data:image/ 格式
    data_pattern = r'!\[\]\(data:image/[^)]+\)'
    # 匹配普通图片引用
    image_pattern = r'!\[\]\([^)]+\)'
    
    data_matches = len(re.findall(data_pattern, md_content))
    marker_matches = len(re.findall(image_pattern, md_content))
    
    print(f"找到 {data_matches} 个 data:image 引用，{marker_matches} 个普通图片引用")
    
    if not images:
        return md_content
    
    result = md_content
    
    # 替换 data:image 引用
    data_count = min(data_matches, len(images))
    print(f"准备替换 {data_count} 个 data:image 引用")
    
    for i in range(data_count):
        if i < len(images):
            image_path = images[i]
            image_name = os.path.basename(image_path)
            
            # 确保扩展名正确
            ext = os.path.splitext(image_name)[1].lower()
            if ext not in ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.tif'):
                image_name = os.path.splitext(image_name)[0] + '.png'
            
            relative_path = f"images/{image_name}"
            print(f"  替换 data:image 引用 {i+1}: {relative_path}")
            
            # 替换第一个 data:image 引用
            result = re.sub(data_pattern, f'![]({relative_path})', result, count=1)
    
    # 替换剩余的普通图片引用
    remaining_images = images[data_count:]
    remaining_refs = len(re.findall(image_pattern, result))
    print(f"剩余 {len(remaining_images)} 个图片，{remaining_refs} 个普通引用需要替换")
    
    if remaining_refs > 0 and remaining_images:
        for i, image_path in enumerate(remaining_images):
            if i < remaining_refs:
                image_name = os.path.basename(image_path)
                
                ext = os.path.splitext(image_name)[1].lower()
                if ext not in ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.tif'):
                    image_name = os.path.splitext(image_name)[0] + '.png'
                
                relative_path = f"images/{image_name}"
                print(f"  替换普通引用 {i+1}: {relative_path}")
                
                result = re.sub(image_pattern, f'![]({relative_path})', result, count=1)
    
    # 验证替换结果
    remaining_data = len(re.findall(data_pattern, result))
    print(f"替换完成后，剩余 {remaining_data} 个未替换的 data:image 引用")
    
    return result


def copy_image_for_pandoc(image_path, output_dir):
    """
    复制图片到 pandoc 可见的目录
    
    Args:
        image_path: 原图片路径
        output_dir: 输出目录
    
    Returns:
        复制后的图片路径
    """
    if not os.path.exists(image_path):
        return None
    
    # 确保输出目录存在
    images_dir = os.path.join(output_dir, 'images')
    os.makedirs(images_dir, exist_ok=True)
    
    # 复制图片
    dest_path = os.path.join(images_dir, os.path.basename(image_path))
    shutil.copy2(image_path, dest_path)
    
    return dest_path
    

def extract_image_anchor_map(docx_path):
    """
    方案C核心：从DOCX的XML中提取图片锚点映射

    直接解析 document.xml.rels + document.xml，
    返回每张图片及其所在段落的锚点文字，用于后续在MD中精准定位插入位置。

    Args:
        docx_path: DOCX文件路径

    Returns:
        list of dict: {'filename', 'media_path', 'anchor_text', 'para_index', 'rid'}
    """
    import xml.etree.ElementTree as ET

    result = []
    image_counter = [0]

    with zipfile.ZipFile(docx_path, 'r') as zip_ref:
        # 1. 解析 relationships：rId -> media路径
        rId_to_media = {}
        rels_path = 'word/_rels/document.xml.rels'
        if rels_path in zip_ref.namelist():
            rels_xml = zip_ref.read(rels_path)
            rels_root = ET.fromstring(rels_xml)
            for rel in rels_root:
                rId = rel.get('Id', '')
                target = rel.get('Target', '')
                if 'media/' in target:
                    media_path = target if target.startswith('/') else 'word/' + target
                    rId_to_media[rId] = media_path

        # 2. 解析 document.xml，收集所有段落
        doc_xml_path = 'word/document.xml'
        if doc_xml_path not in zip_ref.namelist():
            print("未找到 document.xml，无法提取锚点")
            return result

        doc_xml = zip_ref.read(doc_xml_path)
        doc_root = ET.fromstring(doc_xml)

        W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        D_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        V_NS = 'urn:schemas-microsoft-com:vml'

        # 先找到 <w:body> 元素
        body = None
        for elem in doc_root:
            if elem.tag == f'{{{W_NS}}}body':
                body = elem
                break

        if body is None:
            print("未找到 <w:body> 元素")
            return result

        # 收集所有段落的文字（只遍历 body 的子元素）
        paras = []
        for elem in body:
            if elem.tag == f'{{{W_NS}}}p':
                para_text = ''.join(
                    t.text or '' for t in elem.iter(f'{{{W_NS}}}t')
                ).strip()
                paras.append({'element': elem, 'text': para_text, 'index': len(paras)})

        print(f"XML中共有 {len(paras)} 个段落")

        # 3. 遍历所有元素，找图片引用，确定其所属段落
        def find_anchor_for_element(element, para_idx):
            """在 element 中搜索图片引用，返回 (rId, anchor_text, para_idx) 列表"""
            found = []
            # blip（drawing 新格式）
            for blip in element.iter(f'{{{D_NS}}}blip'):
                embed = blip.get(f'{{{R_NS}}}embed')
                if embed:
                    anchor_text = ''
                    if 0 <= para_idx < len(paras):
                        anchor_text = paras[para_idx]['text']
                    # 如果当前段落无文字，往前找
                    if not anchor_text:
                        for k in range(para_idx - 1, -1, -1):
                            if paras[k]['text']:
                                anchor_text = paras[k]['text']
                                break
                    # 如果还是没有，往后找
                    if not anchor_text:
                        for k in range(para_idx + 1, len(paras)):
                            if paras[k]['text']:
                                anchor_text = paras[k]['text']
                                break
                    found.append((embed, anchor_text, para_idx))
            # VML imagedata（旧格式）
            for imagedata in element.iter(f'{{{V_NS}}}imagedata'):
                rid = imagedata.get(f'{{{R_NS}}}id')
                if rid:
                    anchor_text = ''
                    if 0 <= para_idx < len(paras):
                        anchor_text = paras[para_idx]['text']
                    if not anchor_text:
                        for k in range(para_idx - 1, -1, -1):
                            if paras[k]['text']:
                                anchor_text = paras[k]['text']
                                break
                    if not anchor_text:
                        for k in range(para_idx + 1, len(paras)):
                            if paras[k]['text']:
                                anchor_text = paras[k]['text']
                                break
                    found.append((rid, anchor_text, para_idx))
            # VML fill（图片填充）
            for fill in element.iter(f'{{{V_NS}}}fill'):
                rid = fill.get(f'{{{R_NS}}}id')
                if rid:
                    anchor_text = ''
                    if 0 <= para_idx < len(paras):
                        anchor_text = paras[para_idx]['text']
                    if not anchor_text:
                        for k in range(para_idx - 1, -1, -1):
                            if paras[k]['text']:
                                anchor_text = paras[k]['text']
                                break
                    if not anchor_text:
                        for k in range(para_idx + 1, len(paras)):
                            if paras[k]['text']:
                                anchor_text = paras[k]['text']
                                break
                    found.append((rid, anchor_text, para_idx))
            return found

        # 遍历 body 的直接子元素
        current_para_idx = -1
        for body_child in body:
            if body_child.tag == f'{{{W_NS}}}p':
                current_para_idx += 1
                imgs = find_anchor_for_element(body_child, current_para_idx)
                for (rid, anchor_text, pidx) in imgs:
                    if rid in rId_to_media:
                        media_path = rId_to_media[rid]
                        ext = os.path.splitext(media_path)[1].lower().lstrip('.')
                        if ext not in ['png', 'jpg', 'jpeg', 'gif', 'bmp']:
                            ext = 'png'
                        filename = f"image_{image_counter[0]}.{ext}"
                        result.append({
                            'filename': filename,
                            'media_path': media_path,
                            'anchor_text': anchor_text,
                            'para_index': pidx,
                            'rid': rid
                        })
                        print(f"  锚点 {image_counter[0]}: rId={rid}, 段落={pidx}, 锚点='{anchor_text[:40]}'")
                        image_counter[0] += 1
            elif body_child.tag == f'{{{W_NS}}}tbl':
                # 表格内也可能有图片
                for tbl_p in body_child.iter(f'{{{W_NS}}}p'):
                    tbl_p_idx = -1
                    for k, p_info in enumerate(paras):
                        if p_info['element'] is tbl_p:
                            tbl_p_idx = k
                            break
                    imgs = find_anchor_for_element(tbl_p, tbl_p_idx)
                    for (rid, anchor_text, pidx) in imgs:
                        if rid in rId_to_media:
                            media_path = rId_to_media[rid]
                            ext = os.path.splitext(media_path)[1].lower().lstrip('.')
                            if ext not in ['png', 'jpg', 'jpeg', 'gif', 'bmp']:
                                ext = 'png'
                            filename = f"image_{image_counter[0]}.{ext}"
                            result.append({
                                'filename': filename,
                                'media_path': media_path,
                                'anchor_text': anchor_text,
                                'para_index': pidx,
                                'rid': rid
                            })
                            print(f"  表格内锚点 {image_counter[0]}: rId={rid}, 段落={pidx}, 锚点='{anchor_text[:40]}'")
                            image_counter[0] += 1

    print(f"锚点提取完成：共 {len(result)} 个图片")
    return result


def insert_images_by_anchor(md_content, anchor_map, image_dir='images'):
    """
    方案F：先替换data:image为标准格式，再补漏图到末尾

    流程：
    1. 先把MD中的data:image引用替换为 images/image_X.jpg 格式
    2. 扫描MD中已有的图片引用
    3. 从XML锚点映射中，找出MD中没有的图片
    4. 把漏掉的图片追加到文档末尾

    这样保证：
    - markitdown提取的图片，顺序和位置都保持不变
    - 漏掉的图片追加到末尾

    Args:
        md_content: Markdown内容
        anchor_map: extract_image_anchor_map 的返回结果
        image_dir: 图片目录名

    Returns:
        插入图片后的 Markdown 内容
    """
    import re

    if not anchor_map:
        print("锚点映射为空，跳过图片插入")
        return md_content

    # 第1步：先把data:image引用替换为标准格式
    data_pattern = r'!\[[^\]]*\]\(data:image/[^)]+\)'
    data_matches = list(re.finditer(data_pattern, md_content))
    if data_matches:
        print(f"  发现 {len(data_matches)} 个 data:image 引用，替换为标准格式")
        # 按出现顺序，逐个替换
        for i, match in enumerate(data_matches):
            if i < len(anchor_map):
                filename = anchor_map[i]['filename']
                replacement = f"![]({image_dir}/{filename})"
                md_content = md_content.replace(match.group(0), replacement, 1)
                print(f"    替换 {i+1}: data:image -> {filename}")

    # 第2步：扫描MD中已有的图片引用
    existing_images = set()
    for match in re.finditer(r'!\[[^\]]*\]\(' + re.escape(image_dir) + r'/([^)]+)\)', md_content):
        existing_images.add(match.group(1))
    print(f"  MD中已有 {len(existing_images)} 个图片引用: {existing_images}")

    # 第3步：找出MD中没有的图片
    missing_images = []
    for item in anchor_map:
        filename = item['filename']
        if filename not in existing_images:
            missing_images.append(filename)
    print(f"  MD中缺失 {len(missing_images)} 个图片: {missing_images}")

    # 第4步：追加缺失的图片到文档末尾
    if missing_images:
        lines = md_content.split('\n')
        for filename in missing_images:
            lines.append("")
            lines.append(f"![]({image_dir}/{filename})")
            print(f"    追加到末尾: {filename}")
        md_content = '\n'.join(lines)

    print(f"[方案F] 已处理 {len(existing_images)} 个已有图片，追加 {len(missing_images)} 个缺失图片")
    return md_content


def clean_pandoc_images(md_content):
    """
    清理 pandoc 自带的图片引用和多余属性文本

    pandoc 可能在转换时生成 ![](filename){width=... height=...}
    需要清理这些属性，只保留纯图片引用。
    同时也清理可能残留的 data:image 引用。

    Args:
        md_content: Markdown 内容

    Returns:
        清理后的 Markdown 内容
    """
    import re

    # 清理 ![](path){width=... height=...} 中的属性
    result = re.sub(r'(!\[[^\]]*\]\([^)]+\))\{[^}]*\}', r'\1', md_content)

    # 清理独立的 width=... 或 height=... 行（可能是换行后的属性）
    result = re.sub(r'^\s*(width|height)\s*=\s*\d+(\.\d+)?\s*$', '', result, flags=re.MULTILINE)

    # 清理 data:image 残留
    result = re.sub(r'!\[[^\]]*\]\(data:image/[^)]+\)', '', result)

    # 清理空行
    result = re.sub(r'\n{4,}', '\n\n\n', result)

    return result


if __name__ == "__main__":
    # 测试代码
    print("image_handler 模块测试")
    print(f"支持的图片格式: {SUPPORTED_IMAGE_EXTENSIONS}")
    print(f"可转换的图片格式: {CONVERTIBLE_IMAGE_EXTENSIONS}")
