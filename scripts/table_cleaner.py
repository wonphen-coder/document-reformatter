# -*- coding: utf-8 -*-
"""
表格清洗模块
专门处理 Markdown 中的表格格式
"""

import re


def is_table_separator(line):
    """检查是否为表格分隔行"""
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    parts = [p.strip() for p in stripped.split('|') if p != '']
    for p in parts:
        if p and p not in ('-', '--', ':', '-:', ':-'):
            cleaned = p.replace('-', '').replace(':', '').replace(' ', '')
            if cleaned != '':
                return False
    return True


def is_empty_table_row(line):
    """检查是否为空表格行"""
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    parts = [p.strip() for p in stripped.split('|') if p.strip()]
    return len(parts) == 0


def is_valid_table_content(line):
    """检查是否为有效的表格内容行"""
    stripped = line.strip()
    if not (stripped.startswith('|') and stripped.endswith('|')):
        return False
    if stripped == '|':
        return False
    return True


def clean_table_rows(lines, start_idx):
    """
    清洗一组表格行
    
    Args:
        lines: 所有行
        start_idx: 表格起始索引
    
    Returns:
        (清洗后的行列表, 下一行索引)
    """
    table_rows = []
    i = start_idx

    while i < len(lines):
        line = lines[i].rstrip()

        if is_valid_table_content(line):
            table_rows.append(line)
            i += 1
        elif is_table_separator(line):
            table_rows.append(line)
            i += 1
        elif is_empty_table_row(line):
            i += 1  # 跳过空行
        else:
            break

    if len(table_rows) == 0:
        return None, start_idx

    cleaned_table = []
    has_content = False
    
    # 首先检查是否有内容行
    for row in table_rows:
        if is_valid_table_content(row) and not is_table_separator(row):
            has_content = True
            break
    
    for idx, row in enumerate(table_rows):
        if is_table_separator(row):
            # 保留分隔行：如果有内容行，或者前面已经有内容
            if has_content or (cleaned_table and not is_table_separator(cleaned_table[-1])):
                cleaned_table.append(row)
            elif idx == 0 and has_content:
                cleaned_table.append(row)
        elif is_valid_table_content(row):
            cleaned_table.append(row)

    return cleaned_table, i


def clean_table_content(line):
    """
    清洗单个表格单元格的内容
    
    Args:
        line: 表格行
    
    Returns:
        清洗后的行
    """
    # 清理多余的空格
    line = re.sub(r'\s+', ' ', line)
    line = line.strip()
    
    # 保留前导和尾随的 |
    if not line.startswith('|'):
        line = '|' + line
    if not line.endswith('|'):
        line = line + '|'
    
    return line


def clean_tables(md_content):
    """
    清洗 Markdown 中的表格
    
    Args:
        md_content: Markdown 内容
    
    Returns:
        清洗后的 Markdown 内容
    """
    lines = md_content.split('\n')
    result = []
    i = 0

    while i < len(lines):
        line = lines[i].rstrip()

        if is_valid_table_content(line) or is_table_separator(line):
            # 发现表格，收集并清洗
            table_rows, next_idx = clean_table_rows(lines, i)
            if table_rows:
                # 清洗每个表格行
                for table_row in table_rows:
                    cleaned_row = clean_table_content(table_row)
                    result.append(cleaned_row)
                i = next_idx
            else:
                result.append(line)
                i += 1
            # 在表格后添加空行
            if i < len(lines) and lines[i].strip():
                result.append('')
            continue

        result.append(line)
        i += 1

    # 移除连续的空行
    content = '\n'.join(result)
    content = re.sub(r'\n{3,}', '\n\n', content)
    
    return content


def clean_markdown_with_sections(md_content):
    """
    带分节的 Markdown 清洗（保留表格结构）
    
    Args:
        md_content: Markdown 内容
    
    Returns:
        清洗后的内容
    """
    return clean_tables(md_content)


if __name__ == '__main__':
    import sys

    if len(sys.argv) != 3:
        print("用法: python table_cleaner.py <输入md文件> <输出md文件>")
        sys.exit(1)

    input_path = sys.argv[1]
    output_path = sys.argv[2]

    with open(input_path, 'r', encoding='utf-8') as f:
        content = f.read()

    cleaned = clean_tables(content)

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(cleaned)

    print(f"表格清洗完成：{output_path}")
