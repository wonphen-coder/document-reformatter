# -*- coding: utf-8 -*-
"""
Markdown 清洗与结构修正模块 v3.5
修正标题层级、图片顺序、表格格式等问题。

v3.5 (2026-05-09):
  - 按XML图片顺序强制重排Markdown中的图片引用
  - 缺失图片引用自动插入正确位置
  - 配合 image_handler.py v3.4，正确处理v:fill图片
v3.5.1 (2026-05-10):
  - 添加 PDF 段落合并功能，解决 PDF 转 MD 后文本换行问题
  - 改进空格处理，支持合并同一自然段的文本
"""

import re
import os

# 从改进的推断模块导入
try:
    from infer_style_from_text import (
        is_heading_pattern,
        get_heading_level,
        should_exclude_as_heading,
        clean_and_infer_markdown,
        correct_docx_headings,
    )
except ImportError:
    from scripts.infer_style_from_text import (
        is_heading_pattern,
        get_heading_level,
        should_exclude_as_heading,
        clean_and_infer_markdown,
        correct_docx_headings,
    )

# 英文标点 → 中文标点映射
EN_TO_CN_PUNCTUATION = {
    ',': '，',
    '.': '。',
    '!': '！',
    '?': '？',
    ':': '：',
    ';': '；',
    '(': '（',
    ')': '）',
    '[': '【',
    ']': '】',
    '{': '｛',
    '}': '｝',
    '<': '《',
    '>': '》',
    '"': '\u201c',
    "'": '\u2018',
    '--': '——',
    '...': '……'
}

# ─── 段落 / 表格 / 列表 / 标题 判断工具 ───────────────────────────

def is_table_line(line):
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    if stripped == '|':
        return False
    parts = [p.strip() for p in stripped.split('|') if p.strip()]
    if len(parts) == 0:
        return False
    for p in parts:
        if p and p not in ('-', '--', ':', '-:', ':-'):
            cleaned = p.replace('-', '').replace(':', '').replace(' ', '')
            if cleaned != '':
                return True
    return False


def is_table_separator(line):
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    parts = [p.strip() for p in stripped.split('|') if p != '']
    if len(parts) == 0:
        return False
    for p in parts:
        cleaned = p.replace(':', '').replace(' ', '')
        if cleaned == '' or cleaned in ('-', '--', ':', '-:', ':-'):
            continue
        if all(c in '-:' for c in cleaned):
            continue
        return False
    return True


def is_empty_table_row(line):
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    parts = [p.strip() for p in stripped.split('|') if p.strip()]
    return len(parts) == 0 or all(p == '' for p in parts)


def is_table_content_line(line):
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    if stripped == '|':
        return False
    parts = [p.strip() for p in stripped.split('|') if p.strip()]
    if len(parts) == 0:
        return True
    for p in parts:
        if p and p not in ('-', '--', ':', '-:', ':-'):
            cleaned = p.replace('-', '').replace(':', '').replace(' ', '')
            if cleaned != '':
                return True
    return False


def is_list_item(line):
    stripped = line.strip()
    if re.match(r'^-+\s', stripped):
        return True
    if re.match(r'^\d+\.\s', stripped):
        return True
    return False


def is_heading_line(line):
    stripped = line.strip()
    return stripped.startswith('#') and re.match(r'^#{1,6}\s', stripped)


def split_content_preserving_tables(md_content):
    """
    将 Markdown 内容分割为 (type, content) 列表
    type ∈ {'paragraph', 'heading', 'list', 'table'}
    """
    lines = md_content.split('\n')
    result = []
    current_paragraph_lines = []
    in_table = False
    table_lines = []
    current_list_lines = []

    def save_paragraph():
        nonlocal current_paragraph_lines
        if current_paragraph_lines:
            para_text = '\n'.join(current_paragraph_lines)
            if para_text.strip():
                result.append(('paragraph', para_text))
            current_paragraph_lines = []

    def save_list():
        nonlocal current_list_lines
        if current_list_lines:
            list_text = '\n'.join(current_list_lines)
            if list_text.strip():
                result.append(('list', list_text))
            current_list_lines = []

    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if is_table_line(line) or is_table_separator(line) or is_empty_table_row(line):
            save_paragraph()
            save_list()
            if not in_table:
                in_table = True
                table_lines = []
            table_lines.append(line)
            if i + 1 < len(lines):
                next_line = lines[i + 1]
                if not (is_table_line(next_line) or is_table_separator(next_line) or is_empty_table_row(next_line)):
                    result.append(('table', '\n'.join(table_lines)))
                    table_lines = []
                    in_table = False
        else:
            if in_table and table_lines:
                result.append(('table', '\n'.join(table_lines)))
                table_lines = []
                in_table = False
            if not stripped:
                save_paragraph()
                save_list()
            elif is_heading_line(stripped):
                save_paragraph()
                save_list()
                result.append(('heading', stripped))
            elif is_list_item(stripped):
                save_paragraph()
                if current_list_lines:
                    prev_stripped = current_list_lines[-1].strip()
                    if not is_list_item(prev_stripped):
                        save_list()
                current_list_lines.append(stripped)
            else:
                save_list()
                current_paragraph_lines.append(stripped)
        i += 1

    save_paragraph()
    save_list()
    if in_table and table_lines:
        result.append(('table', '\n'.join(table_lines)))

    return result


# ─── 文本清洗工具 ─────────────────────────────────────────────────────

def clean_heading_text(text):
    """清理标题文本中的多余空格（保持 # 标记，清理中文标点和汉字之间的空格）"""
    # 中文标点列表，避免正则中的字符类问题
    chinese_punc_list = ['，', '。', '！', '？', '、', '；', '：', '"', '"', "'", "'", '（', '）', '【', '】', '《', '》']
    
    text = text.rstrip()
    
    # 提取 # 标记和标题内容
    match = re.match(r'^(\s*)(#{1,6})(\s+)(.*?)(\s*)$', text)
    if match:
        leading_spaces = match.group(1)
        hashes = match.group(2)
        content = match.group(4)
        
        # 清理标题内容中的多余空格
        # 处理多余空格：多个空格替换为单个空格
        cleaned_content = re.sub(r'\s+', ' ', content)
        # 处理中文标点前后的空格
        for punc in chinese_punc_list:
            cleaned_content = cleaned_content.replace(' ' + punc, punc)
            cleaned_content = cleaned_content.replace(punc + ' ', punc)
        # 删除中文汉字之间的空格
        cleaned_content = re.sub(r'([\u4e00-\u9fff])\s+([\u4e00-\u9fff])', r'\1\2', cleaned_content)
        # 处理数字、字母与中文之间的空格（保留一个空格）
        cleaned_content = re.sub(r'([a-zA-Z0-9])\s+([\u4e00-\u9fff])', r'\1 \2', cleaned_content)
        cleaned_content = re.sub(r'([\u4e00-\u9fff])\s+([a-zA-Z0-9])', r'\1 \2', cleaned_content)
        cleaned_content = cleaned_content.strip()
        
        return f'{leading_spaces}{hashes} {cleaned_content}'
    
    return text


def clean_list_text(text):
    lines = text.split('\n')
    cleaned = []
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        if re.match(r'^\s*[-*+]\s', line):
            line = re.sub(r'^(\s*)([*+-])(\s+)(.*?)(\s*)$', r'\1\2 \4', line)
        elif re.match(r'^\s*\d+\.\s', line):
            line = re.sub(r'^(\s*)(\d+)(\.)(\s+)(.*?)(\s*)$', r'\1\2.\4\5', line)
        cleaned.append(line)
    return '\n'.join(cleaned)


def merge_paragraphs(text):
    """
    合并同一段落的文本，删除换行，保留段落之间的空行
    用于处理 PDF 转换后被分割的行
    智能判断是否保留空格：只有在数字/字母和中文之间才保留
    """
    lines = text.split('\n')
    result = []
    current_paragraph = []

    def is_ascii_alnum(c):
        """判断是否是 ASCII 字母或数字（不含中文）"""
        return '0' <= c <= '9' or 'a' <= c <= 'z' or 'A' <= c <= 'Z'

    def should_add_space(prev_line, curr_line):
        """判断是否需要在 prev_line 和 curr_line 之间添加空格"""
        if not prev_line or not curr_line:
            return False
        last_char = prev_line[-1]
        first_char = curr_line[0]
        # 数字/字母 后面接中文，或者中文后面接数字/字母：保留空格
        if (is_ascii_alnum(last_char) and '\u4e00' <= first_char <= '\u9fff') or \
           ('\u4e00' <= last_char <= '\u9fff' and is_ascii_alnum(first_char)):
            return True
        # 其他情况（中文之间）：不保留空格
        return False
    
    def should_end_paragraph(line):
        """判断该行是否应该结束一个段落（即下一行可能开始新段）"""
        stripped = line.strip()
        if not stripped:
            return False
        # 如果行以标点结束，很可能是段落结尾
        last_char = stripped[-1]
        if last_char in '。！？；：……':
            return True
        # 如果行较短（少于8个字符）且内容看起来像标题，也可能是段落结尾
        if len(stripped) <= 10:
            if stripped.startswith(('第', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十')):
                return True
            if re.match(r'^\d+[.、）]', stripped):
                return True
        return False

    for line in lines:
        stripped = line.strip()

        # 如果是表格行、标题行、空行或者列表行，先保存当前段落
        if (
            not stripped
            or stripped.startswith('#')
            or is_table_line(line)
            or is_table_separator(line)
            or re.match(r'^\s*[-*+]\s', stripped)
            or re.match(r'^\s*\d+\.\s', stripped)
            or stripped.startswith('```')
        ):
            if current_paragraph:
                # 合并当前段落的行，智能判断空格（只比较相邻行）
                merged = current_paragraph[0]
                for i in range(1, len(current_paragraph)):
                    if should_add_space(current_paragraph[i-1], current_paragraph[i]):
                        merged += ' ' + current_paragraph[i]
                    else:
                        merged += current_paragraph[i]
                merged = re.sub(r'\s+', ' ', merged)
                result.append(merged)
                current_paragraph = []
            result.append(line)
            continue

        # 正常文本行，添加到当前段落
        if current_paragraph:
            # 如果前一行看起来像是段落结尾，先保存当前段
            prev_line = current_paragraph[-1]
            if should_end_paragraph(prev_line):
                # 合并当前段落
                merged = current_paragraph[0]
                for i in range(1, len(current_paragraph)):
                    if should_add_space(current_paragraph[i-1], current_paragraph[i]):
                        merged += ' ' + current_paragraph[i]
                    else:
                        merged += current_paragraph[i]
                merged = re.sub(r'\s+', ' ', merged)
                result.append(merged)
                current_paragraph = [stripped]
            else:
                current_paragraph.append(stripped)
        else:
            current_paragraph.append(stripped)

    # 处理最后一段
    if current_paragraph:
        merged = current_paragraph[0]
        for i in range(1, len(current_paragraph)):
            if should_add_space(current_paragraph[i-1], current_paragraph[i]):
                merged += ' ' + current_paragraph[i]
            else:
                merged += current_paragraph[i]
        merged = re.sub(r'\s+', ' ', merged)
        result.append(merged)

    return '\n'.join(result)


def clean_paragraph_text(text):
    """清理单行文本中的多余空格（标点前后、中文汉字之间）"""
    # 中文标点列表，避免正则中的字符类问题
    chinese_punc_list = ['，', '。', '！', '？', '、', '；', '：', '"', '"', "'", "'", '（', '）', '【', '】', '《', '》']
    
    # 处理多余空格：多个空格替换为单个空格
    text = re.sub(r'\s+', ' ', text)
    # 处理中文标点前后的空格
    # 中文标点前的空格：删除
    for punc in chinese_punc_list:
        text = text.replace(' ' + punc, punc)
    # 中文标点后的空格：删除
    for punc in chinese_punc_list:
        text = text.replace(punc + ' ', punc)
    # 删除中文汉字之间的空格
    text = re.sub(r'([\u4e00-\u9fff])\s+([\u4e00-\u9fff])', r'\1\2', text)
    # 处理数字、字母与中文之间的空格（保留一个空格）
    text = re.sub(r'([a-zA-Z0-9])\s+([\u4e00-\u9fff])', r'\1 \2', text)
    text = re.sub(r'([\u4e00-\u9fff])\s+([a-zA-Z0-9])', r'\1 \2', text)
    text = text.rstrip()
    return text


def remove_extra_spaces(text):
    text = re.sub(r'[ \t]+', ' ', text)
    lines = text.split('\n')
    lines = [line.strip() for line in lines]
    result = []
    prev_empty = False
    for line in lines:
        if line == '':
            if not prev_empty:
                result.append('')
                prev_empty = True
        else:
            result.append(line)
            prev_empty = False
    return '\n'.join(result)


def is_table_row(line):
    stripped = line.strip()
    return stripped.startswith('|') and stripped.endswith('|')


def is_table_separator_line(line):
    """检查是否为表格分隔行（如 | --- | --- |）"""
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    parts = [p.strip() for p in stripped.split('|') if p.strip()]
    for p in parts:
        cleaned = p.replace(':', '').replace(' ', '')
        if cleaned == '' or cleaned in ('-', '--', ':', '-:', ':-'):
            continue
        if all(c in '-:' for c in cleaned):
            continue
        return False
    return True

# 别名，用于兼容旧代码
is_table_separator = is_table_separator_line


def convert_punctuation_line(line):
    stripped = line.strip()
    if not stripped:
        return line
    if is_table_separator_line(line):
        return line
    if stripped.startswith('```') or stripped.endswith('```'):
        return line
    if stripped.startswith('`') and stripped.endswith('`') and stripped.count('`') >= 2:
        return line
    if re.match(r'^\s*!\[.*?\]\([^)]+\)\s*$', stripped):
        return line
    has_html_tag = '<' in line and '>' in line
    if has_html_tag:
        return convert_punctuation_with_html(line)
    if '](' in line:
        return convert_punctuation_with_refs(line)
    return convert_punctuation_simple(line)


def convert_punctuation_with_html(line):
    html_pattern = re.compile(r'<[^>]+>')
    placeholder_map = {}

    def protect_html(match):
        html_content = match.group(0)
        placeholder = f'___HTML_{len(placeholder_map)}___'
        placeholder_map[placeholder] = html_content
        return placeholder

    temp_line = html_pattern.sub(protect_html, line)
    temp_line = convert_punctuation_simple(temp_line)
    for placeholder, html_content in placeholder_map.items():
        temp_line = temp_line.replace(placeholder, html_content)
    return temp_line


def convert_punctuation_with_refs(line):
    result = []
    last_end = 0
    pattern = re.compile(r'(!?)\[([^\]]*)\]\(([^)]+)\)')
    for match in pattern.finditer(line):
        if match.start() > last_end:
            result.append(convert_punctuation_simple(line[last_end:match.start()]))
        result.append(match.group(0))
        last_end = match.end()
    if last_end < len(line):
        result.append(convert_punctuation_simple(line[last_end:]))
    return ''.join(result)


def convert_punctuation_simple(text):
    text = re.sub(r'\.{3,}', '……', text)
    text = re.sub(r'--+', '——', text)
    text = re.sub(r'(?<![0-9])\.(?=\s|$|\n)', '。', text)
    for en_punc, cn_punc in sorted(EN_TO_CN_PUNCTUATION.items(), key=lambda x: -len(x[0])):
        if en_punc == '.':
            continue
        text = text.replace(en_punc, cn_punc)
    return text


def convert_punctuation(text):
    lines = text.split('\n')
    converted = []
    for line in lines:
        converted.append(convert_punctuation_line(line))
    return '\n'.join(converted)


# ─── 图片引用转换 ─────────────────────────────────────────────────────

def convert_data_images_to_standard_format(md_content, image_dir="images", image_files=None, validate_order=True):
    """
    将 Markdown 中的 data:image 格式或相对路径引用转换为标准的图片引用格式
    
    改进（v3.4）：按XML图片顺序强制重排，解决markitdown漏提取的问题
    改进（v3.5+）：识别 Docling 生成的 Markdown，避免在末尾重复插入图片
    改进（v3.5.8）：处理 Marker 生成的相对路径图片引用
    
    Args:
        md_content: Markdown 内容
        image_dir: 图片目录，默认 "images"
        image_files: 图片文件名列表（按XML顺序）
        validate_order: 是否验证图片顺序
    
    Returns:
        转换后的 Markdown 内容
    """
    import os
    import re
    
    # 检查是否包含标准的 Markdown 图片引用（Marker 或 Docling 生成的）
    standard_image_pattern = r'!\[[^\]]*\]\([^)]+\)'
    standard_image_matches = list(re.finditer(standard_image_pattern, md_content))
    
    if standard_image_matches:
        print(f"检测到 Markdown 中已包含 {len(standard_image_matches)} 个图片引用")
        
        # 检查是否需要更新路径（Marker 生成的相对路径需要加上 image_dir）
        lines = md_content.split('\n')
        new_lines = []
        for line in lines:
            # 检查是否是图片引用
            image_match = re.search(r'!\[[^\]]*\]\(([^)]+)\)', line)
            if image_match:
                img_path = image_match.group(1)
                # 如果路径没有包含目录前缀（如 images/ 或 ./），就加上 image_dir
                if not ('/' in img_path or '\\' in img_path):
                    # 这是一个简单的文件名，需要添加 image_dir 前缀
                    new_img_ref = f'![](' + os.path.join(image_dir, img_path) + ')'
                    new_line = re.sub(r'!\[[^\]]*\]\([^)]+\)', new_img_ref, line)
                    print(f"  更新图片引用: {img_path} -> {os.path.join(image_dir, img_path)}")
                    new_lines.append(new_line)
                else:
                    # 路径已经完整，保持原样
                    new_lines.append(line)
            else:
                new_lines.append(line)
        return '\n'.join(new_lines)
    
    # 匹配 data:image/ 格式
    data_pattern = r'!\[[^\]]*\]\(data:image/[^)]+\)'
    
    # 查找所有 data:image 引用
    data_matches = list(re.finditer(data_pattern, md_content))
    
    if not data_matches:
        print("未找到 data:image 引用")
        # 如果提供了图片文件列表，在 Markdown 末尾添加所有图片引用
        if image_files:
            print(f"  在 Markdown 末尾添加 {len(image_files)} 个图片引用")
            for i, img_path in enumerate(image_files):
                actual_filename = os.path.basename(img_path)
                md_content += f"\n\n![]({image_dir}/{actual_filename})"
        return md_content
    
    print(f"在 Markdown 中找到 {len(data_matches)} 个 data:image 引用")
    if image_files:
        print(f"提供了 {len(image_files)} 个图片文件（XML顺序）")
        for i, img in enumerate(image_files[:10]):
            print(f"  XML顺序 {i}: {os.path.basename(img)}")
    
    # 关键改进（v3.4）：
    # 如果提供了图片文件列表，按照XML顺序强制重排图片引用
    if image_files and len(image_files) > 0:
        print(f"按XML顺序重排图片引用...")
        
        # 1. 先移除 Markdown 中所有的 data:image 引用
        # 记录它们的位置（行号），以便后续插入
        lines = md_content.split('\n')
        data_line_indices = []  # 存储包含 data:image 的行索引
        
        for i, line in enumerate(lines):
            if re.search(data_pattern, line):
                data_line_indices.append(i)
        
        print(f"  找到 {len(data_line_indices)} 行包含 data:image 引用")
        
        # 2. 按照XML顺序，生成正确的图片引用
        if len(image_files) > len(data_matches):
            missing_count = len(image_files) - len(data_matches)
            print(f"  缺失 {missing_count} 个图片引用，将按XML顺序插入")
            
            # 生成所有图片引用（按XML顺序）
            image_refs = []
            for i, img_path in enumerate(image_files):
                actual_filename = os.path.basename(img_path)
                image_refs.append(f"![]({image_dir}/{actual_filename})")
            
            # 替换已有的 data:image 引用
            new_lines = []
            data_idx = 0
            for i, line in enumerate(lines):
                if re.search(data_pattern, line) and data_idx < len(image_refs):
                    new_line = re.sub(data_pattern, image_refs[data_idx], line)
                    new_lines.append(new_line)
                    print(f"  行 {i}: 替换为 XML顺序 {data_idx} -> {image_refs[data_idx]}")
                    data_idx += 1
                else:
                    new_lines.append(line)
            
            # 在最后一个 data:image 引用的位置之后插入剩余图片
            if data_idx < len(image_refs) and data_line_indices:
                insert_pos = data_line_indices[-1] + 1
                for j in range(data_idx, len(image_refs)):
                    new_lines.insert(insert_pos, image_refs[j])
                    print(f"  在行 {insert_pos} 插入: {image_refs[j]}")
                    insert_pos += 1
            
            md_content = '\n'.join(new_lines)
        else:
            # 如果图片数量匹配，直接按顺序替换
            for i, match in enumerate(data_matches):
                if i < len(image_files):
                    actual_filename = os.path.basename(image_files[i])
                    replacement = f"![]({image_dir}/{actual_filename})"
                    md_content = md_content.replace(match.group(0), replacement, 1)
                    print(f"  替换 data:image 引用 {i+1}/{len(data_matches)}: -> {replacement}")
    
    return md_content


# ─── 主清洗入口（改进版）────────────────────────────────────────────

def clean_markdown(md_content, template_type=None, image_dir=None, image_files=None, image_anchor_map=None):
    """
    清洗 Markdown 内容（非 PDF 场景）
    - 保留表格结构
    - 标点转换
    - 转换 data:image 引用为标准格式
    - 最后用推断规则校正标题级别
    """
    # 方案C：如果有锚点映射，强制按锚点在正确位置插入图片
    # 注意：有锚点映射时，跳过旧的逻辑（避免重复插入）
    if image_anchor_map:
        try:
            from image_handler import insert_images_by_anchor
            md_content = insert_images_by_anchor(md_content, image_anchor_map, image_dir or 'images')
            print(f"[方案C] 已按锚点映射插入 {len(image_anchor_map)} 个图片")
        except Exception as e:
            print(f"[方案C] 锚点插入失败，降级为常规流程: {e}")
            # 降级：使用旧逻辑
            if image_dir:
                md_content = convert_data_images_to_standard_format(md_content, image_dir, image_files)
    else:
        # 如果没有锚点映射，使用旧的逻辑
        if image_dir:
            md_content = convert_data_images_to_standard_format(md_content, image_dir, image_files)

    parts = split_content_preserving_tables(md_content)
    result = []
    for part_type, part_content in parts:
        if part_type == 'table':
            result.append(part_content)
        elif part_type == 'heading':
            cleaned = clean_heading_text(part_content)
            cleaned = convert_punctuation(cleaned)
            result.append(cleaned)
        elif part_type == 'list':
            cleaned = clean_list_text(part_content)
            cleaned = convert_punctuation(cleaned)
            result.append(cleaned)
        else:
            cleaned = clean_paragraph_text(part_content)
            cleaned = convert_punctuation(cleaned)
            result.append(cleaned)

    md = '\n\n'.join(result)
    md = re.sub(r'\n{3,}', '\n\n', md)
    lines = md.split('\n')
    lines = [line.rstrip() for line in lines]
    md = '\n'.join(lines)

    # 用推断规则校正标题级别（DOCX→MD 校正）
    md = correct_docx_headings(md, template_type)

    if not md.endswith('\n'):
        md += '\n'
    return md


def clean_markdown_pdf(md_content, template_type=None, image_dir=None, image_files=None, image_anchor_map=None):
    """
    针对 PDF 转换的 MD 进行深度清洗
    - 合并同一段落的文本
    - 清除多余空格
    - 标点转换
    - 转换 data:image 引用
    - 如果提供锚点映射，按锚点插入图片（方案C）
    - 对无 # 标记的文本也尝试识别为标题（PDF→MD 特有）
    """
    # 先合并 PDF 转换后被分割的行
    md_content = merge_paragraphs(md_content)
    md_content = remove_extra_spaces(md_content)
    md_content = clean_markdown(md_content, template_type, image_dir, image_files, image_anchor_map)

    # PDF 场景：对全文再做一次推断（处理无 # 标记的标题行）
    md_content = clean_and_infer_markdown(md_content, template_type, is_pdf=True)

    # 最后再清理一次正文段落中的多余空格（特别是中文汉字之间的空格）
    lines = md_content.split('\n')
    result = []
    for line in lines:
        stripped = line.strip()
        # 跳过标题行（保持标题格式）
        if stripped.startswith('#'):
            result.append(line)
        elif not stripped:
            result.append(line)
        else:
            # 清理单行文本中的多余空格
            cleaned_line = clean_paragraph_text(line)
            result.append(cleaned_line)
    md_content = '\n'.join(result)

    return md_content


if __name__ == '__main__':
    test_md = """# 测试文档

这是一个测试文档。

## 二级标题

* 列表项1
* 列表项2

1. 有序列表1
2. 有序列表2

| 表头1 | 表头2 |
| --- | --- |
| 内容1 | 内容2 |

## 1.1 三级标题测试

正文段落。
"""
    print('原始 Markdown:')
    print(test_md)
    print('\n清洗后的 Markdown:')
    result = clean_markdown(test_md, template_type='技术方案排版模板')
    print(result)
