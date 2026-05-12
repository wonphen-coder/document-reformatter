# -*- coding: utf-8 -*-
"""
document-reformatter v3.5 - 核心转换模块
提供统一的文档转换接口，支持多种格式和模板

v3.5 (2026-05-09):
  - 新增方案C：按XML锚点精准定位图片插入，彻底解决 markitdown 漏提图片问题
    * extract_image_anchor_map: 解析 document.xml.rels + document.xml 提取锚点
    * insert_images_by_anchor: 用锚点文字匹配，在正确位置插入图片引用
    * clean_pandoc_images: 清理 pandoc 自带的图片属性残留
  - 修复 image_handler.py v3.4: 添加 v:fill 支持，提取VML图片填充（修复rId16丢失）
  - 修复 core_converter.py: 解决 output_format 为空的pandoc转换bug
  - 完善 clean_md.py v3.5: 支持 image_anchor_map 参数，自动调用方案C
"""

import os
import sys
import shutil
import tempfile
import hashlib
import datetime
import subprocess
from pathlib import Path

# 添加当前目录到 sys.path
SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(SCRIPT_DIR))

from document_handler import generate_output_filename
from clean_md import clean_markdown, clean_markdown_pdf
from table_cleaner import clean_tables
from image_handler import replace_images_in_md

try:
    import pypandoc
    PANDOC_AVAILABLE = True
except ImportError:
    PANDOC_AVAILABLE = False

# 尝试导入 Docling
try:
    from docling.document_converter import DocumentConverter
    from docling_core.types.doc import PictureItem, TableItem
    DOCLING_AVAILABLE = True
except ImportError:
    DOCLING_AVAILABLE = False


def get_file_md5(file_path):
    """计算文件的 MD5 哈希值"""
    md5_hash = hashlib.md5()
    with open(file_path, "rb") as f:
        for byte_block in iter(lambda: f.read(4096), b""):
            md5_hash.update(byte_block)
    return md5_hash.hexdigest()


def get_template_md5(template_path):
    """计算模板的 MD5 哈希值"""
    if template_path and os.path.exists(template_path):
        return get_file_md5(template_path)
    return "no_template"


def check_pandoc():
    """检查 pandoc 是否可用"""
    if not PANDOC_AVAILABLE:
        return False
    try:
        subprocess.run(['pandoc', '--version'], capture_output=True, encoding='utf-8', errors='replace', check=True)
        return True
    except (subprocess.CalledProcessError, FileNotFoundError, UnicodeDecodeError):
        return False


def convert_doc_to_docx(input_path, output_dir):
    """
    将 DOC 文件转换为 DOCX 格式
    
    Args:
        input_path: DOC 文件路径
        output_dir: 输出目录
    
    Returns:
        转换后的 DOCX 文件路径
    """
    if os.name == 'nt':  # Windows
        try:
            import win32com.client
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            
            doc = word.Documents.Open(os.path.abspath(input_path))
            base_name = os.path.splitext(os.path.basename(input_path))[0]
            output_path = os.path.join(output_dir, f"{base_name}.docx")
            
            doc.SaveAs(os.path.abspath(output_path), FileFormat=16)  # 16 = wdFormatXMLDocument (docx)
            doc.Close()
            word.Quit()
            
            print(f"DOC 转 DOCX 完成: {output_path}")
            return output_path
        except Exception as e:
            print(f"使用 Word 转换失败: {e}")
            # 如果 Word 不可用，尝试使用 pandoc
            if check_pandoc():
                return convert_with_pandoc(input_path, output_dir, 'docx')
            raise Exception("无法转换 DOC 文件：Word 不可用且 pandoc 转换失败")
    else:  # Linux/Mac
        try:
            result = subprocess.run(
                ['libreoffice', '--headless', '--convert-to', 'docx', '--outdir', output_dir, input_path],
                capture_output=True,
                encoding='utf-8',
                errors='replace',
                check=True
            )
            base_name = os.path.splitext(os.path.basename(input_path))[0]
            output_path = os.path.join(output_dir, f"{base_name}.docx")
            print(f"DOC 转 DOCX 完成: {output_path}")
            return output_path
        except Exception as e:
            print(f"使用 LibreOffice 转换失败: {e}")
            if check_pandoc():
                return convert_with_pandoc(input_path, output_dir, 'docx')
            raise Exception("无法转换 DOC 文件：LibreOffice 不可用且 pandoc 转换失败")


def convert_with_pandoc(input_path, output_dir, output_format):
    """
    使用 pandoc 进行格式转换
    
    Args:
        input_path: 输入文件路径
        output_dir: 输出目录
        output_format: 输出格式
    
    Returns:
        转换后的文件路径
    """
    if not check_pandoc():
        raise Exception("pandoc 不可用，无法进行转换")
    
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    output_ext = f".{output_format}"
    output_path = os.path.join(output_dir, f"{base_name}{output_ext}")
    
    try:
        # 使用 pypandoc 进行转换
        result = pypandoc.convert_file(
            input_path,
            output_format,
            outputfile=output_path,
            extra_args=['--standalone']
        )
        print(f"pandoc 转换完成: {output_path}")
        return output_path
    except Exception as e:
        print(f"pandoc 转换失败: {e}")
        raise


def extract_text_with_markitdown(input_path):
    """
    使用 markitdown 提取文本并转换为 Markdown
    
    Args:
        input_path: 输入文件路径
    
    Returns:
        Markdown 内容字符串
    """
    try:
        from markitdown import MarkItDown
        converter = MarkItDown()
        result = converter.convert(input_path)
        return result.text_content
    except Exception as e:
        print(f"markitdown 转换失败: {e}")
        return None


def get_file_hash(input_path):
    """
    计算文件的哈希值（基于修改时间和大小）
    
    Args:
        input_path: 文件路径
        
    Returns:
        哈希值字符串
    """
    import hashlib
    stat = os.stat(input_path)
    # 组合文件大小、修改时间和文件名，生成唯一标识
    file_info = f"{os.path.basename(input_path)}:{stat.st_size}:{stat.st_mtime}"
    return hashlib.md5(file_info.encode()).hexdigest()


def convert_to_markdown(input_path, output_dir, is_pdf=False):
    """
    将文档转换为 Markdown 格式
    
    Args:
        input_path: 输入文件路径
        output_dir: 输出目录
        is_pdf: 是否为 PDF 文件
    
    Returns:
        Markdown 文件路径
    """
    os.makedirs(output_dir, exist_ok=True)
    
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    md_path = os.path.join(output_dir, f"{base_name}.md")
    
    if is_pdf:
        # PDF 缓存机制
        file_hash = get_file_hash(input_path)
        # 缓存目录放在用户目录的 .document_reformatter 下
        cache_dir = os.path.join(os.path.expanduser('~'), '.document_reformatter', 'pdf_cache', file_hash)
        cached_md_path = os.path.join(cache_dir, f"{base_name}.md")
        cached_images_dir = os.path.join(cache_dir, 'images')
        cached_media_dir = os.path.join(cache_dir, 'media')
        
        # 检查缓存是否可用
        if os.path.exists(cached_md_path):
            print(f"使用 PDF 缓存: {file_hash}")
            # 从缓存读取 Markdown
            with open(cached_md_path, 'r', encoding='utf-8') as f:
                md_content = f.read()
            # 保存到目标位置
            with open(md_path, 'w', encoding='utf-8') as f:
                f.write(md_content)
            # 复制缓存的图片（如果有）
            for cache_img_dir in [cached_images_dir, cached_media_dir]:
                if os.path.exists(cache_img_dir):
                    img_dir_name = os.path.basename(cache_img_dir)
                    dest_images_dir = os.path.join(output_dir, img_dir_name)
                    if os.path.exists(dest_images_dir):
                        shutil.rmtree(dest_images_dir)
                    shutil.copytree(cache_img_dir, dest_images_dir)
                    print(f"已从缓存复制图片到: {dest_images_dir}")
                    break
            return md_path
        
        # 缓存未命中，进行正常的 PDF 转换
        try:
            # 创建临时目录结构
            with tempfile.TemporaryDirectory() as temp_input_dir:
                # 复制 PDF 到临时输入目录
                temp_pdf_path = os.path.join(temp_input_dir, os.path.basename(input_path))
                shutil.copy2(input_path, temp_pdf_path)
                
                # 创建临时输出目录
                temp_output_dir = tempfile.mkdtemp()
                try:
                    # 运行 marker CLI（显式指定 UTF-8 编码，避免 Windows GBK 解码错误）
                    result = subprocess.run(
                        ['marker', '--output_format', 'markdown', '--output_dir', temp_output_dir, temp_input_dir],
                        capture_output=True,
                        encoding='utf-8',
                        errors='replace',
                        check=True,
                        timeout=300  # 5分钟超时
                    )
                    
                    # 查找生成的 markdown 文件
                    output_md_path = os.path.join(temp_output_dir, f"{base_name}.md")
                    if not os.path.exists(output_md_path):
                        # 也可能在子目录中
                        for root, dirs, files in os.walk(temp_output_dir):
                            for file in files:
                                if file.endswith('.md'):
                                    output_md_path = os.path.join(root, file)
                                    break
                    
                    if os.path.exists(output_md_path):
                        # 读取生成的 markdown
                        with open(output_md_path, 'r', encoding='utf-8') as f:
                            md_content = f.read()
                        
                        # 检查并处理图片：Marker 把图片放在与 Markdown 同一目录中
                        md_dir = os.path.dirname(output_md_path)
                        image_files = [f for f in os.listdir(md_dir) if f.lower().endswith(('.jpg', '.jpeg', '.png', '.gif', '.bmp'))]
                        
                        # 更新 Markdown 中的图片引用，添加 'images/' 前缀
                        if image_files:
                            import re
                            # 匹配图片引用，例如: ![](_page_9_Figure_1.jpeg)
                            for img_file in image_files:
                                # 确保不重复替换
                                old_ref = f'![]({img_file})'
                                new_ref = f'![](images/{img_file})'
                                md_content = md_content.replace(old_ref, new_ref)
                                # 也匹配带 alt 文本的
                                old_ref_pattern = re.compile(r'!\[.*?\]\(' + re.escape(img_file) + r'\)')
                                md_content = old_ref_pattern.sub(f'![](images/{img_file})', md_content)
                            print(f"已更新 {len(image_files)} 个图片引用，添加 'images/' 前缀")
                        
                        # 保存到目标位置
                        with open(md_path, 'w', encoding='utf-8') as f:
                            f.write(md_content)
                        
                        # 保存到缓存
                        os.makedirs(cache_dir, exist_ok=True)
                        with open(cached_md_path, 'w', encoding='utf-8') as f:
                            f.write(md_content)
                        
                        print(f"Marker PDF 转换完成: {md_path}")
                        
                        # 复制图片到输出目录和缓存
                        if image_files:
                            dest_images_dir = os.path.join(output_dir, 'images')
                            cache_img_dir = os.path.join(cache_dir, 'images')
                            
                            # 确保目录存在
                            os.makedirs(dest_images_dir, exist_ok=True)
                            os.makedirs(cache_img_dir, exist_ok=True)
                            
                            # 复制图片
                            for img_file in image_files:
                                src_path = os.path.join(md_dir, img_file)
                                shutil.copy2(src_path, os.path.join(dest_images_dir, img_file))
                                shutil.copy2(src_path, os.path.join(cache_img_dir, img_file))
                            
                            print(f"已复制 {len(image_files)} 个图片到: {dest_images_dir}")
                        
                        return md_path
                    else:
                        print(f"Marker 未生成预期的 markdown 文件")
                finally:
                    # 清理临时输出目录
                    if os.path.exists(temp_output_dir):
                        shutil.rmtree(temp_output_dir, ignore_errors=True)
        except subprocess.TimeoutExpired:
            print(f"Marker PDF 转换超时")
        except Exception as e:
            print(f"Marker PDF 转换失败: {e}")
        
        # 降级到 markitdown
        print("降级到 markitdown 引擎...")
        md_content = extract_text_with_markitdown(input_path)
        if md_content:
            with open(md_path, 'w', encoding='utf-8') as f:
                f.write(md_content)
            print(f"markitdown 转换完成: {md_path}")
            return md_path
    else:
        # 非 PDF 文件优先使用 Docling（如果可用），否则降级到 markitdown
        input_ext = os.path.splitext(input_path)[1].lower()
        
        # 对于 DOCX 文件，优先使用 Docling
        if input_ext == '.docx' and DOCLING_AVAILABLE:
            try:
                from docling_handler import convert_to_markdown_with_docling
                # DOCX 文件使用 output_dir 而不是 temp_dir，确保图片在同一目录
                result = convert_to_markdown_with_docling(input_path, output_dir)
                if result and result[0]:
                    md_path_from_docling, md_content, image_info = result
                    print(f"Docling 转换完成: {md_path_from_docling}")
                    return md_path_from_docling
            except Exception as e:
                print(f"Docling 转换失败，降级到 markitdown: {e}")
        
        # 降级到 markitdown
        md_content = extract_text_with_markitdown(input_path)
        if md_content:
            with open(md_path, 'w', encoding='utf-8') as f:
                f.write(md_content)
            print(f"markitdown 转换完成: {md_path}")
            return md_path
        
        # 降级到 pandoc
        if check_pandoc():
            return convert_with_pandoc(input_path, output_dir, 'markdown')
    
    raise Exception("无法将文件转换为 Markdown")


def analyze_markdown_image_positions(md_content):
    """
    分析markdown内容，找出包含图片的行索引及其上下文

    Note: 保留此函数供外部调用兼容性，但当前转换流程不再使用。
    图片插入已由 pandoc 直接处理，无需二次复制定位。
    """
    image_info = []
    lines = md_content.split('\n')

    def find_non_empty_line(start_idx, direction):
        """在指定方向查找第一个非空行"""
        idx = start_idx
        while 0 <= idx < len(lines):
            stripped = lines[idx].strip()
            if stripped and not (stripped.startswith('![') and '](' in stripped):
                return stripped[:50]
            idx += direction
        return None

    for i, line in enumerate(lines):
        if '![' in line and '](' in line:
            if 'images/image_' in line or 'data:image/' in line:
                prev_text = find_non_empty_line(i-1, -1)
                next_text = find_non_empty_line(i+1, 1)
                image_info.append({
                    'line_index': i,
                    'prev_text': prev_text,
                    'next_text': next_text
                })
    print(f"Markdown 中找到 {len(image_info)} 个图片")
    for i, info in enumerate(image_info):
        print(f"  {i+1}. 行 {info['line_index']}, 前文: '{info['prev_text']}', 后文: '{info['next_text']}'")
    return image_info


def apply_template_and_convert(md_path, template_path, output_path, output_format, source_docx_path=None):
    """
    应用模板并转换为目标格式

    pandoc + --reference-doc 直接输出最终文件，再后处理样式映射。

    Args:
        md_path: Markdown 文件路径
        template_path: 模板文件路径
        output_path: 输出文件路径
        output_format: 输出格式
        source_docx_path: 原始源 DOCX 文件路径（用于保留表格合并单元格）

    Returns:
        输出文件路径
    """
    if not check_pandoc():
        raise Exception("pandoc 不可用，无法完成转换")

    if not output_format or output_format == 'docx':
        # DOCX: pandoc + --reference-doc 直接生成
        md_dir = os.path.dirname(os.path.abspath(md_path))
        original_cwd = os.getcwd()
        try:
            os.chdir(md_dir)
            if template_path and os.path.exists(template_path):
                pypandoc.convert_file(
                    md_path,
                    'docx',
                    outputfile=output_path,
                    extra_args=['--reference-doc=' + template_path]
                )
                print(f"pandoc 工作目录: {md_dir}")
                print(f"pandoc 转换完成: {output_path}")
            else:
                pypandoc.convert_file(md_path, 'docx', outputfile=output_path)
                print(f"转换完成（无模板）: {output_path}")
        finally:
            os.chdir(original_cwd)

        # 后处理：段落样式映射 + 表格格式（合并为一次读写，避免文件锁）
        if template_path and os.path.exists(template_path):
            _postprocess_docx_all(output_path, source_docx_path=source_docx_path)
    else:
        # 其他格式直接转换
        if not output_format:
            output_format = 'docx'  # 强制默认格式
        md_dir = os.path.dirname(os.path.abspath(md_path))
        original_cwd = os.getcwd()
        try:
            os.chdir(md_dir)
            pypandoc.convert_file(md_path, 'docx', outputfile=output_path)  # 硬编码格式
        finally:
            os.chdir(original_cwd)
        print(f"转换完成: {output_path}")

    return output_path


def _postprocess_docx_all(docx_path, source_docx_path=None):
    """
    合并的后处理：段落样式映射 + 表格格式，一次读写完成（避免文件锁）。

    Args:
        docx_path: pandoc 输出的 DOCX 文件路径
        source_docx_path: 原始源 DOCX 文件路径（用于保留表格合并单元格）
    """
    import zipfile as _zf
    from lxml import etree as _etree
    from copy import deepcopy

    W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    _NS = '{' + W_NS + '}'

    with _zf.ZipFile(docx_path, 'r') as zin:
        doc_xml = zin.read('word/document.xml')
        styles_xml = zin.read('word/styles.xml')
        items = {name: zin.read(name) for name in zin.namelist()}

    # ── 表格合并保留：从源文件替换表格 XML ──
    source_tables = []
    if source_docx_path and os.path.exists(source_docx_path):
        try:
            with _zf.ZipFile(source_docx_path, 'r') as src_zin:
                src_doc_xml = src_zin.read('word/document.xml')
            src_root = _etree.fromstring(src_doc_xml)
            source_tables = [deepcopy(tbl) for tbl in src_root.iter(f'{_NS}tbl')]
            if source_tables:
                print(f"后处理: 从源文件提取 {len(source_tables)} 个表格（含合并单元格）")
        except Exception as e:
            print(f"后处理: 提取源表格失败: {e}")
            source_tables = []

    # ── 从 styles.xml 获取样式映射 ──
    styles_root = _etree.fromstring(styles_xml)
    style_map = {}
    for style_elem in styles_root.iter(f'{_NS}style'):
        name_elem = style_elem.find(f'{_NS}name')
        sid = style_elem.get(f'{_NS}styleId')
        name = name_elem.get(f'{_NS}val') if name_elem is not None else ''
        if name in ('段落', '图中') and sid:
            style_map[name] = sid

    has_par = '段落' in style_map
    has_img = '图中' in style_map

    # 跳过样式（标题、表格、列表、引用等，这些不应被映射为"段落"）
    skip_styles = {'a5', 'aff5', 'af7', 'a6'}  # Table Grid, Normal Table等
    for i in range(1, 10):
        skip_styles.add(str(i))  # heading 1-9
    skip_styles.update([
        'TOC', 'TOC1', 'TOC2', 'TOC3', 'TOC Heading',
        'ac', 'aff1', 'afd', 'aff',  # Quote, caption, header, footer
        'ae', 'aa', 'afb', 'af9', 'afa',  # 文章标题, 一级标题, 封面等
        'WPSOffice1', 'WPSOffice2', 'WPSOffice3',
        'af0',  # List Paragraph
        'a0',   # 有序编号
        'a1',   # 无序编号
        'a2',   # 并列项
        'a3',   # 正文编号
        'af2',  # Subtle Emphasis
        'af3',  # No Spacing
    ])

    doc_root = _etree.fromstring(doc_xml)
    style_stats = {'段落': 0, '图中': 0}

    # ── 段落样式映射 ──
    if has_par or has_img:
        for p in doc_root.iter(f'{_NS}p'):
            pPr = p.find(f'{_NS}pPr')
            if pPr is None:
                continue
            pStyle = pPr.find(f'{_NS}pStyle')
            if pStyle is None:
                continue
            current_style = pStyle.get(f'{_NS}val', '')

            if current_style in skip_styles:
                continue
            parent = p.getparent()
            if parent is not None and parent.tag == f'{_NS}tc':
                continue
            # 有编号定义的段落（列表）也不映射
            if pPr.find(f'{_NS}numPr') is not None:
                continue

            has_drawing = any(
                r.find(f'.//{_NS}drawing') is not None
                for r in p.findall(f'{_NS}r')
            )

            if has_drawing and has_img:
                pStyle.set(f'{_NS}val', style_map['图中'])
                style_stats['图中'] += 1
            elif not has_drawing and has_par:
                # 未知正文样式 → 全部映射为"段落"
                pStyle.set(f'{_NS}val', style_map['段落'])
                style_stats['段落'] += 1

    # ── 表格格式 ──
    # 如果有源表格，先替换 pandoc 生成的表格（保留合并单元格）
    if source_tables:
        body = doc_root.find(f'{_NS}body')
        sectPr = body.find(f'{_NS}sectPr')

        # ── 建立源表格上下文索引 ──
        # 从源文档的 body 序列中提取每个表格的前文文本和首行文本
        source_table_contexts = []
        if source_docx_path and os.path.exists(source_docx_path):
            try:
                with _zf.ZipFile(source_docx_path, 'r') as src_zin:
                    src_doc_xml2 = src_zin.read('word/document.xml')
                src_root2 = _etree.fromstring(src_doc_xml2)
                src_body2 = src_root2.find(f'{_NS}body')
                for elem in src_body2:
                    if elem.tag == f'{_NS}tbl':
                        # 前一段落文本
                        prev_text = ''
                        prev = elem.getprevious()
                        if prev is not None and prev.tag == f'{_NS}p':
                            prev_text = ''.join(
                                t.text or '' for t in prev.iter(f'{_NS}t')
                            ).strip()
                        # 首行文本
                        first_row = ''
                        first_tr = elem.find(f'{_NS}tr')
                        if first_tr is not None:
                            first_row = ''.join(
                                t.text or '' for t in first_tr.iter(f'{_NS}t')
                            ).strip()
                        source_table_contexts.append({
                            'prev_text': prev_text,
                            'first_row': first_row,
                        })
            except Exception as e:
                print(f"后处理: 构建表格上下文索引失败: {e}")

        # ── 收集 pandoc 输出表格位置 ──
        existing_tbls = list(body.findall(f'{_NS}tbl'))
        # 构建 pandoc 表格的位置映射：index -> element
        # 为每个 pandoc 表格也提取上下文
        pandoc_tbl_contexts = []
        for tbl in existing_tbls:
            prev_text = ''
            prev = tbl.getprevious()
            if prev is not None and prev.tag == f'{_NS}p':
                prev_text = ''.join(
                    t.text or '' for t in prev.iter(f'{_NS}t')
                ).strip()
            first_row = ''
            first_tr = tbl.find(f'{_NS}tr')
            if first_tr is not None:
                first_row = ''.join(
                    t.text or '' for t in first_tr.iter(f'{_NS}t')
                ).strip()
            pandoc_tbl_contexts.append({
                'element': tbl,
                'prev_text': prev_text,
                'first_row': first_row,
            })

        # ── 逐一替换：按上下文匹配源表格到 pandoc 表格的位置 ──
        matched_pandoc = set()
        replacements = []  # (pandoc_tbl_element, source_table_element)

        for si, src_ctx in enumerate(source_table_contexts):
            if si >= len(source_tables):
                break
            best_pi = -1
            best_score = 0

            for pi, pctx in enumerate(pandoc_tbl_contexts):
                if pi in matched_pandoc:
                    continue
                score = 0
                # 首行文本匹配（权重最高）
                if src_ctx['first_row'] and pctx['first_row']:
                    # 去掉空格比较
                    if src_ctx['first_row'].replace(' ', '') == pctx['first_row'].replace(' ', ''):
                        score += 100
                    elif src_ctx['first_row'][:20] in pctx['first_row']:
                        score += 50
                # 前文匹配
                if src_ctx['prev_text'] and pctx['prev_text']:
                    if src_ctx['prev_text'] in pctx['prev_text'] or pctx['prev_text'] in src_ctx['prev_text']:
                        score += 30
                    # 模糊匹配：前文前20字符
                    if src_ctx['prev_text'][:20].strip() and src_ctx['prev_text'][:20].strip() in pctx['prev_text']:
                        score += 20
                if score > best_score:
                    best_score = score
                    best_pi = pi

            if best_pi >= 0 and best_score > 0:
                replacements.append((pandoc_tbl_contexts[best_pi]['element'], source_tables[si]))
                matched_pandoc.add(best_pi)
            else:
                # 无法匹配，追加到 sectPr 前
                replacements.append((None, source_tables[si]))

        # ── 执行替换 ──
        for pandoc_tbl, src_tbl in replacements:
            if pandoc_tbl is not None:
                parent = pandoc_tbl.getparent()
                if parent is not None:
                    parent.replace(pandoc_tbl, deepcopy(src_tbl))
            else:
                # fallback: 插到 sectPr 前
                if sectPr is not None:
                    sectPr.addprevious(deepcopy(src_tbl))
                else:
                    body.append(deepcopy(src_tbl))

        print(f"后处理: 已替换 {len(replacements)} 个表格（{len(matched_pandoc)} 按上下文定位，{len(replacements) - len(matched_pandoc)} 追加末尾）")

    table_stats = {'count': 0, 'header_bold': 0, 'cells': 0}
    for tbl in doc_root.iter(f'{_NS}tbl'):
        table_stats['count'] += 1
        tblPr = tbl.find(f'{_NS}tblPr')
        if tblPr is None:
            tblPr = _etree.SubElement(tbl, f'{_NS}tblPr')

        # 移除原有样式和边框
        old_style = tblPr.find(f'{_NS}tblStyle')
        if old_style is not None:
            tblPr.remove(old_style)
        old_borders = tblPr.find(f'{_NS}tblBorders')
        if old_borders is not None:
            tblPr.remove(old_borders)

        # 直接添加全边框（不依赖样式 ID）
        borders = _etree.SubElement(tblPr, f'{_NS}tblBorders')
        for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
            b = _etree.SubElement(borders, f'{_NS}{border_name}')
            b.set(f'{_NS}val', 'single')
            b.set(f'{_NS}sz', '4')
            b.set(f'{_NS}space', '0')
            b.set(f'{_NS}color', '000000')

        # autofit
        old_layout = tblPr.find(f'{_NS}tblLayout')
        if old_layout is not None:
            tblPr.remove(old_layout)
        _etree.SubElement(tblPr, f'{_NS}tblLayout').set(f'{_NS}type', 'autofit')

        # 页面宽度
        old_width = tblPr.find(f'{_NS}tblW')
        if old_width is not None:
            tblPr.remove(old_width)
        tblW = _etree.SubElement(tblPr, f'{_NS}tblW')
        tblW.set(f'{_NS}type', 'pct')
        tblW.set(f'{_NS}w', '5000')

        # 标题行 + 所有单元格格式
        rows = tbl.findall(f'{_NS}tr')
        for row_idx, tr in enumerate(rows):
            cells = tr.findall(f'{_NS}tc')
            for tc in cells:
                tcPr = tc.find(f'{_NS}tcPr')
                if tcPr is None:
                    tcPr = _etree.SubElement(tc, f'{_NS}tcPr')
                    tc.remove(tcPr)
                    tc.insert(0, tcPr)

                # 左对齐
                for p_el in tc.findall(f'{_NS}p'):
                    pPr_el = p_el.find(f'{_NS}pPr')
                    if pPr_el is None:
                        pPr_el = _etree.SubElement(p_el, f'{_NS}pPr')
                        p_el.remove(pPr_el)
                        p_el.insert(0, pPr_el)
                    old_jc = pPr_el.find(f'{_NS}jc')
                    if old_jc is not None:
                        pPr_el.remove(old_jc)
                    _etree.SubElement(pPr_el, f'{_NS}jc').set(f'{_NS}val', 'left')

                # 垂直居中
                old_vAlign = tcPr.find(f'{_NS}vAlign')
                if old_vAlign is not None:
                    tcPr.remove(old_vAlign)
                _etree.SubElement(tcPr, f'{_NS}vAlign').set(f'{_NS}val', 'center')

                # 单元格边框（确保 Word 正确显示）
                old_tcBorders = tcPr.find(f'{_NS}tcBorders')
                if old_tcBorders is not None:
                    tcPr.remove(old_tcBorders)
                tcBorders = _etree.SubElement(tcPr, f'{_NS}tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right']:
                    b = _etree.SubElement(tcBorders, f'{_NS}{border_name}')
                    b.set(f'{_NS}val', 'single')
                    b.set(f'{_NS}sz', '4')
                    b.set(f'{_NS}space', '0')
                    b.set(f'{_NS}color', '000000')

                # 标题行加粗 + 灰底
                if row_idx == 0:
                    old_shd = tcPr.find(f'{_NS}shd')
                    if old_shd is not None:
                        tcPr.remove(old_shd)
                    shd = _etree.SubElement(tcPr, f'{_NS}shd')
                    shd.set(f'{_NS}val', 'clear')
                    shd.set(f'{_NS}color', 'auto')
                    shd.set(f'{_NS}fill', 'D9D9D9')

                    for p_el in tc.findall(f'{_NS}p'):
                        for r_el in p_el.findall(f'{_NS}r'):
                            rPr = r_el.find(f'{_NS}rPr')
                            if rPr is None:
                                rPr = _etree.SubElement(r_el, f'{_NS}rPr')
                                r_el.remove(rPr)
                                r_el.insert(0, rPr)
                            if rPr.find(f'{_NS}b') is None:
                                _etree.SubElement(rPr, f'{_NS}b')
                            table_stats['header_bold'] += 1

                table_stats['cells'] += 1

    # ── 一次写入 ──
    new_xml = _etree.tostring(doc_root, xml_declaration=True, encoding='UTF-8', standalone=True)
    items['word/document.xml'] = new_xml

    tmp_path = docx_path + '.tmp'
    with _zf.ZipFile(tmp_path, 'w', _zf.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    os.replace(tmp_path, docx_path)

    print(f"后处理: 段落→段落 {style_stats['段落']}段, 段落→图中 {style_stats['图中']}段")
    if table_stats['count'] > 0:
        print(f"  表格: {table_stats['count']}个, 标题加粗+灰底 {table_stats['header_bold']}格, 全部左对齐+垂直居中")


def _postprocess_docx_styles(docx_path):
    """
    后处理 pandoc 输出的 DOCX，将段落样式映射到模板自定义样式（纯 lxml + zipfile）。

    规则：
    - 包含图片的 Normal 段落 → "图中"（居中）
    - 有文本的 Normal 段落 → "段落"（首行缩进2字符）
    - 标题段落不动
    """
    import zipfile
    from lxml import etree

    W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    NS = '{' + W_NS + '}'

    with zipfile.ZipFile(docx_path, 'r') as zin:
        doc_xml = zin.read('word/document.xml')
        styles_xml = zin.read('word/styles.xml')

    # 从 styles.xml 中查找 "段落"、"图中" 的 styleId
    styles_root = etree.fromstring(styles_xml)
    style_map = {}  # name -> styleId
    for style_elem in styles_root.iter(f'{NS}style'):
        name_elem = style_elem.find(f'{NS}name')
        if name_elem is not None:
            name = name_elem.get(f'{NS}val')
            sid = style_elem.get(f'{NS}styleId')
            if name in ('段落', '图中') and sid:
                style_map[name] = sid

    has_par = '段落' in style_map
    has_img = '图中' in style_map

    if not has_par and not has_img:
        print('模板中未找到"段落"或"图中"样式，跳过后处理')
        return

    # 已知不需要映射的样式（标题、目录、引用等）
    skip_styles = {'a5', 'aff5', 'af7', 'a6'}  # Table Grid, Normal Table, 表格样式
    # heading 样式 id: 1-9
    for i in range(1, 10):
        skip_styles.add(str(i))
    skip_styles.update(['TOC', 'TOC1', 'TOC2', 'TOC3', 'TOC Heading',
                        'ac', 'aff1', 'afd', 'aff',  # Quote, caption, header, footer
                        'ae', 'aa', 'afb', 'af9', 'afa',  # 文章标题, 一级标题, 封面等
                        'WPSOffice1', 'WPSOffice2', 'WPSOffice3'])

    # pandoc 内置样式 → 模板样式的映射（直接按 styleId）
    # 这些样式不在模板 styles.xml 中，需要手动映射
    pandoc_to_template = {
        'Compact': style_map.get('段落', 'a8'),
        'BodyText': style_map.get('段落', 'a8'),
        'FirstParagraph': style_map.get('段落', 'a8'),
        'Normal': style_map.get('段落', 'a8'),
        'List Paragraph': 'af0',  # List Paragraph 保持
    }

    doc_root = etree.fromstring(doc_xml)
    stats = {'段落': 0, '图中': 0}

    for p in doc_root.iter(f'{NS}p'):
        pPr = p.find(f'{NS}pPr')
        if pPr is None:
            continue

        # 获取当前样式
        pStyle = pPr.find(f'{NS}pStyle')
        if pStyle is None:
            continue
        current_style = pStyle.get(f'{NS}val', '')

        # 跳过标题、表格、引用等已知不需要映射的样式
        if current_style in skip_styles:
            continue

        # 跳过表格中的段落（tc/p）
        parent = p.getparent()
        if parent is not None and parent.tag == f'{NS}tc':
            continue

        # 检查是否包含图片
        has_drawing = any(
            r.find(f'.//{NS}drawing') is not None
            for r in p.findall(f'{NS}r')
        )

        if has_drawing and has_img:
            pStyle.set(f'{NS}val', style_map['图中'])
            stats['图中'] += 1
        elif not has_drawing:
            # 有文本才改（空段落不动）
            text = ''.join(
                (r.findtext(f'{NS}t') or '') for r in p.findall(f'{NS}r')
            ).strip()
            if text:
                # 先查 pandoc 内置样式映射，再查模板样式
                if current_style in pandoc_to_template:
                    pStyle.set(f'{NS}val', pandoc_to_template[current_style])
                    stats['段落'] += 1
                elif has_par:
                    pStyle.set(f'{NS}val', style_map['段落'])
                    stats['段落'] += 1

    new_xml = etree.tostring(doc_root, xml_declaration=True, encoding='UTF-8', standalone=True)

    import tempfile
    items = {}
    with zipfile.ZipFile(docx_path, 'r') as zin:
        items = {name: zin.read(name) for name in zin.namelist()}
    items['word/document.xml'] = new_xml

    tmp_path = docx_path + '.tmp'
    with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    os.replace(tmp_path, docx_path)

    print(f"样式后处理: Normal→段落 {stats['段落']}段, Normal→图中 {stats['图中']}段")


def _postprocess_docx_tables(docx_path):
    """
    后处理 pandoc 输出的 DOCX 中的表格（纯 lxml + zipfile，不依赖 python-docx）：

    1. 修复边框：设为 Table Grid 样式（全边框）
    2. 列宽：设为 autofit（按内容自动调整）
    3. 表格宽度：设为页面宽度（pct=5000 = 100%）
    4. 标题行加粗 + 浅灰背景（D9D9D9）
    5. 所有单元格：左对齐 + 垂直居中
    """
    import zipfile
    from lxml import etree
    from copy import deepcopy

    W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    NS = '{' + W_NS + '}'

    # 读取 document.xml
    with zipfile.ZipFile(docx_path, 'r') as zin:
        doc_xml = zin.read('word/document.xml')

    root = etree.fromstring(doc_xml)
    changed = False
    stats = {'count': 0, 'borders': 0, 'header_bold': 0, 'cells': 0}

    for tbl in root.iter(f'{NS}tbl'):
        stats['count'] += 1
        tblPr = tbl.find(f'{NS}tblPr')
        if tblPr is None:
            tblPr = etree.SubElement(tbl, f'{NS}tblPr')

        # 1. 设置 Table Grid 样式（全边框）
        tblPr.set(f'{NS}style', 'aff5')  # Table Grid 样式 ID
        stats['borders'] += 1

        # 2. autofit
        old_layout = tblPr.find(f'{NS}tblLayout')
        if old_layout is not None:
            tblPr.remove(old_layout)
        layout = etree.SubElement(tblPr, f'{NS}tblLayout')
        layout.set(f'{NS}type', 'autofit')

        # 3. 页面宽度
        old_width = tblPr.find(f'{NS}tblW')
        if old_width is not None:
            tblPr.remove(old_width)
        tblW = etree.SubElement(tblPr, f'{NS}tblW')
        tblW.set(f'{NS}type', 'pct')
        tblW.set(f'{NS}w', '5000')

        # 4. 标题行加粗 + 浅灰背景；所有单元格左对齐 + 垂直居中
        rows = tbl.findall(f'{NS}tr')
        for row_idx, tr in enumerate(rows):
            cells = tr.findall(f'{NS}tc')
            for tc in cells:
                tcPr = tc.find(f'{NS}tcPr')
                if tcPr is None:
                    tcPr = etree.SubElement(tc, f'{NS}tcPr')
                    # tcPr 必须是 tc 的第一个子元素
                    tc.remove(tcPr)
                    tc.insert(0, tcPr)

                # 左对齐（对段落内的 pPr 设置）
                for p in tc.findall(f'{NS}p'):
                    pPr = p.find(f'{NS}pPr')
                    if pPr is None:
                        pPr = etree.SubElement(p, f'{NS}pPr')
                        p.remove(pPr)
                        p.insert(0, pPr)
                    old_jc = pPr.find(f'{NS}jc')
                    if old_jc is not None:
                        pPr.remove(old_jc)
                    etree.SubElement(pPr, f'{NS}jc').set(f'{NS}val', 'left')

                # 垂直居中
                old_vAlign = tcPr.find(f'{NS}vAlign')
                if old_vAlign is not None:
                    tcPr.remove(old_vAlign)
                etree.SubElement(tcPr, f'{NS}vAlign').set(f'{NS}val', 'center')

                # 标题行：加粗 + 浅灰背景
                if row_idx == 0:
                    # 浅灰背景
                    old_shd = tcPr.find(f'{NS}shd')
                    if old_shd is not None:
                        tcPr.remove(old_shd)
                    shd = etree.SubElement(tcPr, f'{NS}shd')
                    shd.set(f'{NS}val', 'clear')
                    shd.set(f'{NS}color', 'auto')
                    shd.set(f'{NS}fill', 'D9D9D9')

                    # 加粗
                    for p in tc.findall(f'{NS}p'):
                        for r in p.findall(f'{NS}r'):
                            rPr = r.find(f'{NS}rPr')
                            if rPr is None:
                                rPr = etree.SubElement(r, f'{NS}rPr')
                                r.remove(rPr)
                                r.insert(0, rPr)
                            old_b = rPr.find(f'{NS}b')
                            if old_b is None:
                                etree.SubElement(rPr, f'{NS}b')
                            stats['header_bold'] += 1

                stats['cells'] += 1

        changed = True

    if changed:
        import tempfile
        new_xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        with zipfile.ZipFile(docx_path, 'r') as zin:
            items = {name: zin.read(name) for name in zin.namelist()}
        items['word/document.xml'] = new_xml
        # 写入临时文件再替换，避免锁冲突
        tmp_path = docx_path + '.tmp'
        with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name, data in items.items():
                zout.writestr(name, data)
        os.replace(tmp_path, docx_path)

    print(f"表格后处理: {stats['count']}个表格, 边框=Table Grid, autofit, 100%宽度")
    print(f"  标题行加粗+灰底: {stats['header_bold']}个单元格")
    print(f"  左对齐+垂直居中: {stats['cells']}个单元格")


def convert_document(
    input_path,
    output_format='docx',
    template_name='技术方案排版模板',
    output_dir=None,
    custom_template_path=None,
    progress_callback=None
):
    """
    统一的文档转换接口

    Args:
        input_path: 输入文件路径
        output_format: 输出格式 (docx, pdf, odt, html, markdown, epub, tex, pptx)
        template_name: 模板名称
        output_dir: 输出目录，默认为输入文件所在目录
        custom_template_path: 自定义模板路径
        progress_callback: 进度回调函数

    Returns:
        转换后的文件路径
    """
    def report_progress(step, message):
        if progress_callback:
            progress_callback(f"[{step}/8] {message}")
        print(f"[{step}/8] {message}")

    # 验证输入文件
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {input_path}")

    # 设置输出目录
    if output_dir is None:
        output_dir = str(input_path.parent)
    os.makedirs(output_dir, exist_ok=True)

    # 获取模板路径
    if custom_template_path and os.path.exists(custom_template_path):
        template_path = custom_template_path
    else:
        # 从内置模板中选择
        skill_dir = Path(__file__).parent.parent
        template_map = {
            '技术方案排版模板': '技术方案排版模板.docx',
            '机关公文排版模板': '机关公文排版模板.docx',
            '专硕论文排版模板': '专硕论文排版模板.docx'
        }
        template_file = template_map.get(template_name, '技术方案排版模板.docx')
        template_path = skill_dir / 'references' / template_file

        if not template_path.exists():
            template_path = None

    report_progress(1, f"开始转换: {input_path.name}")

    # 1. DOC 转 DOCX（如需要）
    current_path = str(input_path)
    if input_path.suffix.lower() == '.doc' and input_path.suffix.lower() != '.docx':
        report_progress(1, "转换为 DOCX 格式...")
        current_path = convert_doc_to_docx(str(input_path), output_dir)
        report_progress(1, f"DOC 转换完成: {current_path}")

    # 2. 确定是否为 PDF
    is_pdf = input_path.suffix.lower() == '.pdf'

    # 3. 转换为 Markdown
    report_progress(2, "提取文本内容...")

    # 检查是否使用 Docling（DOCX 文件且 Docling 可用）
    is_docx = current_path.lower().endswith('.docx')
    use_docling = is_docx and DOCLING_AVAILABLE

    def process_markdown(md_path):
        """处理 Markdown 的通用逻辑"""
        nonlocal output_format
        report_progress(3, "Markdown 转换完成")

        # 4. 提取图片
        report_progress(4, "提取图片...")
        images_dir = os.path.join(output_dir, 'images')
        os.makedirs(images_dir, exist_ok=True)

        extracted_images = []
        image_anchor_map = None

        # 检查 Markdown 是否由 Docling 生成（包含 picture-X.png 格式）
        with open(md_path, 'r', encoding='utf-8') as f:
            md_content_check = f.read()
        is_docling_md = '-picture-' in md_content_check or 'picture-' in md_content_check

        # 对于 PDF 文件，图片可能已经在临时目录的 images 中，需要复制到输出目录
        if is_pdf:
            # 检查临时 Markdown 所在目录是否有 images 文件夹
            temp_md_dir = os.path.dirname(md_path)
            temp_images_dir = os.path.join(temp_md_dir, 'images')
            if os.path.exists(temp_images_dir):
                # 复制临时目录中的图片到输出目录
                import shutil
                if os.path.exists(images_dir):
                    shutil.rmtree(images_dir)
                shutil.copytree(temp_images_dir, images_dir)
                print(f"已从临时目录复制 {len(os.listdir(temp_images_dir))} 个图片到: {images_dir}")
                # 构建图片列表
                for f in os.listdir(images_dir):
                    if f.endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp')):
                        extracted_images.append({'path': os.path.join(images_dir, f)})
        elif is_docling_md:
            # Docling 已提取图片，使用这些图片
            print("检测到 Docling 生成的 Markdown，使用 Docling 提取的图片")
            if os.path.exists(images_dir):
                extracted_images = [
                    {'path': os.path.join(images_dir, f)}
                    for f in os.listdir(images_dir)
                    if f.endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp'))
                ]
                print(f"Docling 图片列表: {len(extracted_images)} 个图片")
            # Docling 已处理好图片位置，禁用方案C锚点处理
            image_anchor_map = None
        elif current_path.endswith('.docx') or current_path.endswith('.doc'):
            try:
                from image_handler import extract_images_from_docx
                extracted_images = extract_images_from_docx(current_path, images_dir)
            except Exception as e:
                print(f"提取图片失败: {e}")

            # 方案C：提取图片锚点映射（仅非 Docling 场景）
            if current_path.endswith('.docx') or current_path.endswith('.doc'):
                try:
                    from image_handler import extract_image_anchor_map
                    image_anchor_map = extract_image_anchor_map(current_path)
                    if image_anchor_map:
                        print(f"[方案C] 已提取 {len(image_anchor_map)} 个图片锚点")
                except Exception as e:
                    print(f"[方案C] 锚点提取失败: {e}")
                    image_anchor_map = None

        # 5. 清洗 Markdown
        report_progress(5, "清洗 Markdown 内容...")
        with open(md_path, 'r', encoding='utf-8') as f:
            md_content = f.read()

        image_files = [img['path'] for img in extracted_images] if extracted_images else None

        if is_pdf:
            cleaned_md = clean_markdown_pdf(md_content, template_name, 'images', image_files, image_anchor_map)
        else:
            cleaned_md = clean_markdown(md_content, template_name, 'images', image_files, image_anchor_map)

        # 6. 清洗表格
        report_progress(6, "清洗表格格式...")
        cleaned_md = clean_tables(cleaned_md)

        # 保存清洗后的 Markdown
        cleaned_md_path = os.path.join(output_dir, 'cleaned.md')
        with open(cleaned_md_path, 'w', encoding='utf-8') as f:
            f.write(cleaned_md)

        # 7. 生成输出文件名
        report_progress(7, "生成输出文件名...")
        output_filename = generate_output_filename(
            str(input_path),
            output_dir,
            output_format
        )

        # 8. pandoc 转换
        report_progress(8, "pandoc 转换并应用模板...")
        if not output_format:
            output_format = 'docx'

        final_output = apply_template_and_convert(
            cleaned_md_path,
            str(template_path) if template_path else None,
            output_filename,
            output_format,
            source_docx_path=current_path
        )

        report_progress(9, f"转换完成: {os.path.basename(final_output)}")

        # 9. SmartArt 处理
        if output_format == 'docx' and os.path.exists(final_output):
            try:
                from smartart_handler import handle_smartart
                handle_smartart(str(input_path), final_output)
            except ImportError:
                pass
            except Exception as e:
                print(f"[SmartArt] 处理失败: {e}")

        return final_output

    # 执行转换
    if use_docling:
        md_path = convert_to_markdown(current_path, output_dir, is_pdf)
        if not md_path or not os.path.exists(md_path):
            raise Exception("Markdown 转换失败")
        return process_markdown(md_path)
    else:
        with tempfile.TemporaryDirectory() as temp_dir:
            md_path = convert_to_markdown(current_path, temp_dir, is_pdf)
            if not md_path or not os.path.exists(md_path):
                raise Exception("Markdown 转换失败")
            return process_markdown(md_path)


def main():
    """命令行入口"""
    if len(sys.argv) < 2:
        print("用法: python core_converter.py <input_file> [output_format] [template_name]")
        print("示例: python core_converter.py test.pdf docx 技术方案排版模板")
        sys.exit(1)

    input_file = sys.argv[1]
    output_format = sys.argv[2] if len(sys.argv) > 2 else "docx"
    template_name = sys.argv[3] if len(sys.argv) > 3 else "技术方案排版模板"

    def progress(msg):
        print(f"[进度] {msg}")

    try:
        result = convert_document(
            input_path=input_file,
            output_format=output_format,
            template_name=template_name,
            progress_callback=progress
        )
        print(f"\n转换成功: {result}")
    except Exception as e:
        print(f"\n转换失败: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
