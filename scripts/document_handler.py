import os
import datetime
import zipfile
import tempfile
import shutil
import re
from io import BytesIO
from docx import Document
from docx.shared import Inches

try:
    from .image_handler import (
        is_image_supported, is_image_convertible, convert_image_to_png,
        is_small_icon, calculate_image_size, get_image_dimensions,
        extract_images_from_docx
    )
    from .table_handler import calculate_column_widths, set_column_widths, format_table
    from .infer_style_from_text import infer_heading_style, is_heading_pattern, should_exclude_as_heading
except ImportError:
    from image_handler import (
        is_image_supported, is_image_convertible, convert_image_to_png,
        is_small_icon, calculate_image_size, get_image_dimensions,
        extract_images_from_docx
    )
    from table_handler import calculate_column_widths, set_column_widths, format_table
    from infer_style_from_text import infer_heading_style, is_heading_pattern, should_exclude_as_heading


def generate_output_filename(src_docx_path, output_dir, output_format="docx"):
    """
    生成输出文件名
    :param src_docx_path: 源文档路径
    :param output_dir: 输出目录
    :param output_format: 输出格式
    :return: 输出文件路径
    """
    today = datetime.datetime.now().strftime("%Y%m%d")
    base_name = os.path.basename(src_docx_path)
    name_without_ext = os.path.splitext(base_name)[0]
    
    # 使用指定的输出格式作为扩展名
    ext = f".{output_format}"
    
    base_filename = f"{today}{name_without_ext}{ext}"
    output_path = os.path.join(output_dir, base_filename)
    if not os.path.exists(output_path):
        return output_path
    version = 1
    while True:
        versioned_filename = f"{today}{name_without_ext}V{version}{ext}"
        versioned_path = os.path.join(output_dir, versioned_filename)
        if not os.path.exists(versioned_path):
            return versioned_path
        version += 1


def copy_content_and_images(src_docx_path, template_docx_path, output_docx_path, pre_extracted_images=None, image_positions=None):
    """
    复制文档内容和图片，借鉴docx-webapp的处理方法
    :param src_docx_path: 源文档路径
    :param template_docx_path: 模板文档路径
    :param output_docx_path: 输出文档路径
    :param pre_extracted_images: 预先提取好的图片列表（可选）
    :param image_positions: Markdown中图片所在的行索引列表（可选）
    """
    src_doc = Document(src_docx_path)
    template_doc = Document(template_docx_path)

    output_dir = os.path.dirname(output_docx_path)
    if not output_dir:
        output_dir = "."
    
    image_list = []
    image_inserted_count = [0]
    image_skipped_count = [0]
    
    if pre_extracted_images and len(pre_extracted_images) > 0:
        print(f"\n使用预先提取的图片列表，共 {len(pre_extracted_images)} 个图片")
        for img in pre_extracted_images:
            if isinstance(img, dict) and 'path' in img:
                image_path = img['path']
            else:
                image_path = img
            if os.path.exists(image_path):
                image_list.append(image_path)
                print(f"添加预先提取的图片: {image_path}")
            else:
                print(f"预先提取的图片不存在，跳过: {image_path}")
    else:
        extract_dir = os.path.join(output_dir, "extracted_images")
        if not os.path.exists(extract_dir):
            os.makedirs(extract_dir)
            print(f"创建图片存储目录: {extract_dir}")
        
        print(f"\n开始提取图片，源文档: {src_docx_path}")
        extracted_images = extract_images_from_docx(src_docx_path, extract_dir)
        
        for img in extracted_images:
            image_path = img['path']
            if os.path.exists(image_path):
                image_list.append(image_path)
                print(f"按顺序添加图片: {image_path}")
            else:
                print(f"图片文件不存在: {image_path}")

        if not image_list:
            print("未提取到图片，尝试使用原始方法")
            for rel in src_doc.part.rels.values():
                if "image" in rel.target_ref:
                    image_file = os.path.basename(rel.target_ref)
                    image_path = os.path.join(extract_dir, image_file)
                    if os.path.exists(image_path):
                        if image_path.lower().endswith(('.emf', '.wmf')):
                            png_path = convert_image_to_png(image_path)
                            if png_path and os.path.exists(png_path):
                                image_path = png_path
                        image_list.append(image_path)
                        print(f"使用原始方法添加图片: {image_path}")

    print(f"\n共找到 {len(image_list)} 个图片文件")
    for i, img_path in enumerate(image_list):
        print(f"图片 {i+1}: {img_path} ({os.path.getsize(img_path) if os.path.exists(img_path) else 0} bytes)")

    _doc_pr_id_counter = [1000]  # 从1000开始，避免与模板自带的ID冲突

    def clear_image_description(run):
        """清除 Word 自动添加的图片描述，同时确保 name/id 属性有效"""
        try:
            drawing_elements = run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing')
            for drawing in drawing_elements:
                inline_elements = drawing.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline')
                anchor_elements = drawing.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}anchor')

                for container in inline_elements + anchor_elements:
                    doc_prs = container.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr')
                    for docPr in doc_prs:
                        # 清除descr属性
                        if 'descr' in docPr.attrib:
                            del docPr.attrib['descr']
                        # name属性必须非空，Word要求如此，否则文件损坏
                        name = docPr.get('name', '')
                        if not name or name.strip() == '':
                            docPr.set('name', '图片')
                        # id必须是正整数且唯一
                        docPr.set('id', str(_doc_pr_id_counter[0]))
                        _doc_pr_id_counter[0] += 1
        except Exception as e:
            pass

    def insert_next_image(doc, para):
        """将下一张图片插入到段落中"""
        idx = image_inserted_count[0] + image_skipped_count[0]
        if idx >= len(image_list):
            return False

        image_path = image_list[idx]

        if is_image_supported(image_path):
            try:
                width_px, height_px = get_image_dimensions(image_path)
                if width_px is None:
                    image_skipped_count[0] += 1
                    return False

                if is_small_icon(image_path, width_px, height_px):
                    print(f"跳过小图标: {os.path.basename(image_path)} ({width_px}x{height_px} 像素)")
                    image_skipped_count[0] += 1
                    return False

                w, h = calculate_image_size(width_px, height_px)

                with open(image_path, 'rb') as f:
                    image_data = BytesIO(f.read())
                run = para.add_run()
                run.add_picture(image_data, width=Inches(w), height=Inches(h))
                
                # 清除 Word 自动添加的图片描述
                clear_image_description(run)
                
                print(f"插入图片: {os.path.basename(image_path)} ({w:.2f}x{h:.2f} 英寸, {width_px}x{height_px} 像素)")
                image_inserted_count[0] += 1
                return True
            except Exception as e:
                print(f"插入图片失败 {image_path}: {e}")
                image_skipped_count[0] += 1
                return False
        elif is_image_convertible(image_path):
            png_path = convert_image_to_png(image_path)
            if png_path and os.path.exists(png_path):
                # 将转换后的PNG替换到image_list中，然后重试
                image_list[idx] = png_path
                return insert_next_image(doc, para)
            else:
                image_skipped_count[0] += 1
                return False
        else:
            image_skipped_count[0] += 1
            return False

    def para_has_image(para):
        """检查段落是否包含图片"""
        for run in para.runs:
            drawings = run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing')
            if drawings:
                return True
            picts = run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pict')
            if picts:
                return True
        return False

    def get_paragraph_style(para):
        """获取段落样式"""
        text = para.text.strip()
        if not text:
            return None

        original_style_name = para.style.name if para.style else None
        if original_style_name and original_style_name.lower().startswith('heading'):
            return original_style_name

        if is_heading_pattern(text):
            return infer_heading_style(text)

        return None

    def is_list_paragraph(para):
        """检查段落是否是列表项"""
        # 检查段落样式是否是列表样式
        if para.style and para.style.name:
            style_name = para.style.name.lower()
            if 'list' in style_name or 'bullet' in style_name or 'number' in style_name:
                return True
        
        # 检查文本是否以列表标记开头
        text = para.text.strip()
        if re.match(r'^\s*[-*+]\s', text) or re.match(r'^\s*\d+\.\s', text):
            return True
        
        return False

    def process_para(para, dst_doc):
        """处理段落，如果段落包含图片则插入图片"""
        text = para.text.strip()
        style_to_apply = get_paragraph_style(para)
        is_list = is_list_paragraph(para)
        
        # 检查段落是否包含图片
        has_img = para_has_image(para)
        
        if has_img:
            if text:
                # 图片和文本共存（如"![](image.png) 图2.4 xxx"）
                # 图片单独一段在前，图注文本另起一段在后
                img_para = dst_doc.add_paragraph()
                inserted = insert_next_image(dst_doc, img_para)
                if inserted:
                    for style_name in ['图中', '图片居中', '图片', '正文', 'Normal']:
                        if style_name in [s.name for s in dst_doc.styles]:
                            img_para.style = dst_doc.styles[style_name]
                            break

                caption_para = dst_doc.add_paragraph()
                caption_para.add_run(text)
                for style_name in ['段落', '正文', 'Normal']:
                    if style_name in [s.name for s in dst_doc.styles]:
                        caption_para.style = dst_doc.styles[style_name]
                        break
            else:
                # 纯图片段落
                img_para = dst_doc.add_paragraph()
                insert_next_image(dst_doc, img_para)
                for style_name in ['图中', '图片居中', '图片', '正文', 'Normal']:
                    if style_name in [s.name for s in dst_doc.styles]:
                        img_para.style = dst_doc.styles[style_name]
                        break
        else:
            # 没有图片的段落，直接复制文本
            if text:
                # 如果是列表项，使用列表样式
                if is_list:
                    # 尝试创建带列表的段落
                    try:
                        # 获取列表级别（如果有序列表）
                        match = re.match(r'^\s*(\d+)\.', text)
                        if match:
                            # 有序列表
                            new_para = dst_doc.add_paragraph(text, style='List Number')
                        else:
                            # 无序列表
                            new_para = dst_doc.add_paragraph(text, style='List Bullet')
                    except:
                        # 如果列表样式不存在，创建普通段落
                        new_para = dst_doc.add_paragraph()
                        new_para.add_run(text)
                else:
                    new_para = dst_doc.add_paragraph()
                    new_para.add_run(text)
                
                # 如果推断出标题样式，应用标题样式
                if style_to_apply and style_to_apply in [s.name for s in dst_doc.styles]:
                    new_para.style = dst_doc.styles[style_to_apply]
                elif not is_list:
                    # 普通文本段落使用"段落"样式，如果没有则用"正文"或"Normal"
                    for style_name in ['段落', '正文', 'Normal']:
                        if style_name in [s.name for s in dst_doc.styles]:
                            new_para.style = dst_doc.styles[style_name]
                            break

    # 遍历源文档，按顺序处理段落和图片
    # 如果临时DOCX中没有图片标记，则按顺序在每个段落后插入图片
    para_idx = 0
    table_idx = 0
    body = list(src_doc.element.body)
    
    # 检查临时DOCX中有多少段落包含图片
    temp_doc_image_count = sum(1 for p in src_doc.paragraphs if para_has_image(p))
    print(f"\n临时DOCX中有 {temp_doc_image_count} 个段落包含图片标记")
    
    # 如果图片数量不匹配，使用备用方法：根据上下文匹配定位图片位置
    if temp_doc_image_count != len(image_list) and len(image_list) > 0:
        print(f"\n临时DOCX中图片标记数量与实际图片数量不匹配，使用上下文匹配定位图片位置")
        
        # 检查是否有上下文信息
        has_context_info = image_positions and isinstance(image_positions, list) and len(image_positions) > 0
        
        if has_context_info:
            print(f"使用Markdown分析的上下文信息定位图片位置")
            
            # 为每个图片创建插入位置标记
            insert_positions = []
            for img_idx, img_info in enumerate(image_positions):
                if isinstance(img_info, dict):
                    prev_text = img_info.get('prev_text')
                    next_text = img_info.get('next_text')

                    # 在DOCX中查找匹配的位置
                    found_idx = None
                    for idx, para in enumerate(src_doc.paragraphs):
                        para_text = para.text.strip()[:100]

                        # 优先匹配后文（图注），因为图注通常具有唯一性
                        # 图片将插在图注段落之前（found_idx = idx）
                        if next_text and next_text[:30] in para_text:
                            found_idx = idx
                            break
                        # 降级：匹配前文，前文可能在文档中重复出现
                        elif prev_text and prev_text[:30] in para_text:
                            found_idx = idx + 1  # 插入到下一段
                            break
                    
                    if found_idx is not None:
                        insert_positions.append(found_idx)
                        print(f"  图片 {img_idx+1}: 在前文'{prev_text[:30]}...'或后文'{next_text[:30]}...'附近找到位置 {found_idx}")
                    else:
                        # 如果找不到匹配，使用段落索引作为参考（从10开始每隔一段插入一张图片）
                        insert_positions.append(10 + img_idx * 8)
                        print(f"  图片 {img_idx+1}: 未找到匹配位置，使用预估位置 {10 + img_idx * 8}")
                else:
                    # 旧格式，使用索引
                    insert_positions.append(img_info)
            
            # 对插入位置进行排序，并处理重复位置
            insert_positions.sort()
            # 处理重复位置，为重复的位置增加偏移
            unique_positions = []
            prev_pos = -1
            offset = 0
            for pos in insert_positions:
                if pos == prev_pos:
                    offset += 1
                    unique_positions.append(pos + offset)
                else:
                    offset = 0
                    unique_positions.append(pos)
                prev_pos = pos
            insert_positions = unique_positions
            print(f"图片插入位置列表(排序后): {insert_positions}")
            
            # 处理段落，在指定位置插入图片
            current_image_idx = 0
            for elem in body:
                if elem.tag.endswith('p'):
                    if para_idx < len(src_doc.paragraphs):
                        src_para = src_doc.paragraphs[para_idx]
                        text = src_para.text.strip()
                        style_to_apply = get_paragraph_style(src_para)
                        is_list = is_list_paragraph(src_para)
                        
                        # 检查是否需要在此位置插入图片
                        need_image = current_image_idx < len(insert_positions) and para_idx == insert_positions[current_image_idx]

                        # 如果需要插入图片，先创建图片段落（图片在文本上方）
                        if need_image:
                            img_para = template_doc.add_paragraph()
                            inserted = insert_next_image(template_doc, img_para)
                            if inserted:
                                for style_name in ['图中', '图片居中', '图片', '正文', 'Normal']:
                                    if style_name in [s.name for s in template_doc.styles]:
                                        img_para.style = template_doc.styles[style_name]
                                        break
                            current_image_idx += 1

                        # 创建段落，处理列表
                        if text:
                            if is_list:
                                try:
                                    match = re.match(r'^\s*(\d+)\.', text)
                                    if match:
                                        new_para = template_doc.add_paragraph(text, style='List Number')
                                    else:
                                        new_para = template_doc.add_paragraph(text, style='List Bullet')
                                except:
                                    new_para = template_doc.add_paragraph()
                                    new_para.add_run(text)
                            else:
                                new_para = template_doc.add_paragraph()
                                new_para.add_run(text)
                        else:
                            new_para = template_doc.add_paragraph()
                        
                        # 应用样式
                        if style_to_apply and style_to_apply in [s.name for s in template_doc.styles]:
                            new_para.style = template_doc.styles[style_to_apply]
                        elif not is_list:
                            for style_name in ['段落', '正文', 'Normal']:
                                if style_name in [s.name for s in template_doc.styles]:
                                    new_para.style = template_doc.styles[style_name]
                                    break

                        para_idx += 1
                elif elem.tag.endswith('tbl'):
                    if table_idx < len(src_doc.tables):
                        tbl = src_doc.tables[table_idx]
                        new_table = template_doc.add_table(rows=len(tbl.rows), cols=len(tbl.columns))
                        new_table.style = template_doc.styles['Table Grid']
                        for i, src_row in enumerate(tbl.rows):
                            dst_row = new_table.rows[i]
                            for j, src_cell in enumerate(src_row.cells):
                                dst_cell = dst_row.cells[j]
                                for para in src_cell.paragraphs:
                                    dst_para = dst_cell.add_paragraph()
                                    for style_name in ['正文', 'Normal']:
                                        if style_name in [s.name for s in template_doc.styles]:
                                            dst_para.style = template_doc.styles[style_name]
                                            break
                                for run in para.runs:
                                    dst_run = dst_para.add_run(run.text)
                                    if run.bold:
                                        dst_run.bold = True
                                    if run.italic:
                                        dst_run.italic = True
                                    if run.font.size:
                                        dst_run.font.size = run.font.size
                            if dst_cell.paragraphs and dst_cell.paragraphs[0].text == "":
                                p = dst_cell.paragraphs[0]._element
                                p.getparent().remove(p)
                        format_table(new_table)
                        print(f"复制表格 {table_idx + 1}，已设置列宽和边框")
                        table_idx += 1
            
            # 如果还有剩余的图片没插入，在文档末尾插入
            while current_image_idx < len(image_list):
                new_para = template_doc.add_paragraph()
                insert_next_image(template_doc, new_para)
                current_image_idx += 1
        else:
            # 没有上下文信息，使用简单方法：每隔N段插入一张图片
            print(f"没有上下文信息，使用均匀分布插入图片")
            insert_interval = max(1, len(src_doc.paragraphs) // len(image_list))
            print(f"段落总数: {len(src_doc.paragraphs)}, 图片数: {len(image_list)}, 插入间隔: {insert_interval}")
            
            for elem in body:
                if elem.tag.endswith('p'):
                    if para_idx < len(src_doc.paragraphs):
                        src_para = src_doc.paragraphs[para_idx]
                        text = src_para.text.strip()
                        style_to_apply = get_paragraph_style(src_para)
                        
                        new_para = template_doc.add_paragraph()
                        if text:
                            new_para.add_run(text)
                            if style_to_apply and style_to_apply in [s.name for s in template_doc.styles]:
                                new_para.style = template_doc.styles[style_to_apply]
                        
                        # 每隔N段插入一张图片
                        if para_idx > 0 and para_idx % insert_interval == 0 and image_inserted_count[0] < len(image_list):
                            insert_next_image(template_doc, new_para)
                        
                        para_idx += 1
                elif elem.tag.endswith('tbl'):
                    if table_idx < len(src_doc.tables):
                        tbl = src_doc.tables[table_idx]
                        new_table = template_doc.add_table(rows=len(tbl.rows), cols=len(tbl.columns))
                        new_table.style = template_doc.styles['Table Grid']
                        for i, src_row in enumerate(tbl.rows):
                            dst_row = new_table.rows[i]
                            for j, src_cell in enumerate(src_row.cells):
                                dst_cell = dst_row.cells[j]
                                for para in src_cell.paragraphs:
                                    dst_para = dst_cell.add_paragraph()
                                    for style_name in ['正文', 'Normal']:
                                        if style_name in [s.name for s in template_doc.styles]:
                                            dst_para.style = template_doc.styles[style_name]
                                            break
                                for run in para.runs:
                                    dst_run = dst_para.add_run(run.text)
                                    if run.bold:
                                        dst_run.bold = True
                                    if run.italic:
                                        dst_run.italic = True
                                    if run.font.size:
                                        dst_run.font.size = run.font.size
                            if dst_cell.paragraphs and dst_cell.paragraphs[0].text == "":
                                p = dst_cell.paragraphs[0]._element
                                p.getparent().remove(p)
                        format_table(new_table)
                        print(f"复制表格 {table_idx + 1}，已设置列宽和边框")
                        table_idx += 1
    else:
        # 使用正常的方法：只处理包含图片标记的段落
        for elem in body:
            if elem.tag.endswith('p'):
                if para_idx < len(src_doc.paragraphs):
                    process_para(src_doc.paragraphs[para_idx], template_doc)
                    para_idx += 1
            elif elem.tag.endswith('tbl'):
                if table_idx < len(src_doc.tables):
                    tbl = src_doc.tables[table_idx]
                    new_table = template_doc.add_table(rows=len(tbl.rows), cols=len(tbl.columns))
                    new_table.style = template_doc.styles['Table Grid']
                    for i, src_row in enumerate(tbl.rows):
                        dst_row = new_table.rows[i]
                        for j, src_cell in enumerate(src_row.cells):
                            dst_cell = dst_row.cells[j]
                            for para in src_cell.paragraphs:
                                dst_para = dst_cell.add_paragraph()
                                for style_name in ['正文', 'Normal']:
                                    if style_name in [s.name for s in template_doc.styles]:
                                        dst_para.style = template_doc.styles[style_name]
                                        break
                                for run in para.runs:
                                    dst_run = dst_para.add_run(run.text)
                                    if run.bold:
                                        dst_run.bold = True
                                    if run.italic:
                                        dst_run.italic = True
                                    if run.font.size:
                                        dst_run.font.size = run.font.size
                            if dst_cell.paragraphs and dst_cell.paragraphs[0].text == "":
                                p = dst_cell.paragraphs[0]._element
                                p.getparent().remove(p)
                    format_table(new_table)
                    print(f"复制表格 {table_idx + 1}，已设置列宽和边框")
                    table_idx += 1

    # 如果还有剩余的图片没插入，在文档末尾插入
    remaining = len(image_list) - image_inserted_count[0] - image_skipped_count[0]
    if remaining > 0:
        print(f"\n在文档末尾插入剩余的 {remaining} 个图片")
        for i in range(image_inserted_count[0] + image_skipped_count[0], len(image_list)):
            image_path = image_list[i]
            new_para = template_doc.add_paragraph()
            try:
                from PIL import Image as PILImage
                try:
                    with PILImage.open(image_path) as img:
                        width_px, height_px = img.size
                except:
                    width_px, height_px = 600, 400
                
                w = min(5.77, width_px / 96.0)
                h = (w / width_px) * height_px if width_px else 1.0
                
                with open(image_path, 'rb') as img_file:
                    run = new_para.add_run()
                    run.add_picture(img_file, width=Inches(w), height=Inches(h))

                # 清除 Word 自动添加的图片描述，确保 name 属性有效
                clear_image_description(run)

                print(f"在文档末尾插入图片: {os.path.basename(image_path)} ({w:.2f}x{h:.2f} 英寸)")
                image_inserted_count[0] += 1
                
                for style_name in ['图中', '图片居中', '图片', '正文', 'Normal']:
                    if style_name in [s.name for s in template_doc.styles]:
                        new_para.style = template_doc.styles[style_name]
                        break
            except Exception as e:
                print(f"插入图片失败 {os.path.basename(image_path)}: {e}")
                image_skipped_count[0] += 1

    template_doc.save(output_docx_path)
    print(f"\n文档已保存: {output_docx_path}")
    print(f"成功插入 {image_inserted_count[0]} 个图片，跳过 {image_skipped_count[0]} 个图片")
    
    # 验证输出文档是否包含图片
    verify_doc = Document(output_docx_path)
    image_count_in_output = 0
    for para in verify_doc.paragraphs:
        for run in para.runs:
            if hasattr(run, '_element'):
                drawings = run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing')
                if drawings:
                    image_count_in_output += len(drawings)
    print(f"输出文档中验证到的图片数量: {image_count_in_output}")
    
    # 保留图片目录用于缓存（不删除），这样下次使用缓存时图片已经准备好
    # 只有在output目录清理时才删除图片目录
