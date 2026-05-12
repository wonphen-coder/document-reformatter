# -*- coding: utf-8 -*-
"""
样式映射模块 - 基于 JSON 配置的通用样式映射引擎

功能：
1. 分析 pandoc 输出的 DOCX 中的段落样式分布
2. 对比模板中的可用样式，生成映射草案
3. 根据用户确认的映射表，执行样式替换
"""

import json
import zipfile
import os
from lxml import etree

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = '{' + W_NS + '}'


def analyze_pandoc_styles(pandoc_docx_path):
    """
    分析 pandoc 输出的 DOCX 中的段落样式分布（含列表识别）

    段落特征维度：样式ID + 是否有编号(numPr) + 是否有图片(drawing) + 编号层级(ilvl)
    列表识别：有 numPr 且文本非空 → 区分有序/无序（通过 numId 查 numbering.xml）
    """
    with zipfile.ZipFile(pandoc_docx_path) as z:
        doc_xml = z.read('word/document.xml')
        # 读取 numbering.xml 用于区分有序/无序
        numbering_xml = None
        try:
            numbering_xml = z.read('word/numbering.xml')
        except KeyError:
            pass

    doc_root = etree.fromstring(doc_xml)
    segments = {}

    # 解析 numbering.xml，获取 abstractNumId → 有序/无序
    num_type_map = {}  # numId -> 'ordered'|'unordered'
    if numbering_xml is not None:
        num_root = etree.fromstring(numbering_xml)
        # 构建 abstractNumId → type
        abstract_types = {}
        for abstract in num_root.iter(f'{NS}abstractNum'):
            abs_id = abstract.get(f'{NS}abstractNumId')
            # 检查是否有 level with numFmt (decimal=有序, bullet=无序)
            has_decimal = False
            has_bullet = False
            for lvl in abstract.iter(f'{NS}lvl'):
                numFmt = lvl.find(f'{NS}numFmt')
                if numFmt is not None:
                    fmt = numFmt.get(f'{NS}val', '')
                    if fmt == 'decimal':
                        has_decimal = True
                    elif fmt == 'bullet':
                        has_bullet = True
            if has_decimal and not has_bullet:
                abstract_types[abs_id] = 'ordered'
            elif has_bullet and not has_decimal:
                abstract_types[abs_id] = 'unordered'
            else:
                abstract_types[abs_id] = 'mixed'

        # 构建 numId → type
        for num_elem in num_root.iter(f'{NS}num'):
            num_id = num_elem.get(f'{NS}numId')
            absRef = num_elem.find(f'{NS}abstractNumId')
            if absRef is not None:
                abs_id = absRef.get(f'{NS}val')
                num_type_map[num_id] = abstract_types.get(abs_id, 'unknown')

    for p in doc_root.iter(f'{NS}p'):
        pPr = p.find(f'{NS}pPr')
        if pPr is None:
            continue

        # 样式
        pStyle = pPr.find(f'{NS}pStyle')
        style_id = pStyle.get(f'{NS}val', '') if pStyle is not None else ''

        # 编号
        numPr = pPr.find(f'{NS}numPr')
        has_num = numPr is not None
        ilvl = ''
        num_type = ''  # ordered/unordered/unknown
        if has_num:
            ilvl_elem = numPr.find(f'{NS}ilvl')
            ilvl = ilvl_elem.get(f'{NS}val', '0') if ilvl_elem is not None else '0'
            numId_elem = numPr.find(f'{NS}numId')
            num_id = numId_elem.get(f'{NS}val', '') if numId_elem is not None else ''
            num_type = num_type_map.get(num_id, 'unknown')

        # 图片
        has_drawing = any(r.find(f'.//{NS}drawing') is not None for r in p.findall(f'{NS}r'))

        # 文本
        text = ''.join(t.text or '' for r in p.findall(f'{NS}r') for t in [r.find(f'{NS}t')] if t is not None).strip()

        # 粗体
        has_bold = any(r.find(f'{NS}rPr/{NS}b') is not None for r in p.findall(f'{NS}r'))

        key = (style_id, has_num, has_drawing, ilvl if has_num else '', num_type)
        if key not in segments:
            segments[key] = {'count': 0, 'samples': [], 'has_bold': 0, 'has_empty': 0}
        segments[key]['count'] += 1
        if has_bold:
            segments[key]['has_bold'] += 1
        if not text:
            segments[key]['has_empty'] += 1
        if len(segments[key]['samples']) < 3 and text:
            segments[key]['samples'].append(text[:50])

    return segments


def get_template_styles(template_docx_path):
    """
    从模板中提取段落样式定义
    
    Args:
        template_docx_path: 模板 DOCX 文件路径
    
    Returns:
        styles: dict, key=style_id -> {name, basedOn, type}
    """
    with zipfile.ZipFile(template_docx_path) as z:
        styles_xml = z.read('word/styles.xml')
    
    root = etree.fromstring(styles_xml)
    styles = {}
    
    for style_elem in root.iter(f'{NS}style'):
        stype = style_elem.get(f'{NS}type')
        sid = style_elem.get(f'{NS}styleId')
        name_elem = style_elem.find(f'{NS}name')
        name = name_elem.get(f'{NS}val') if name_elem is not None else ''
        basedOn_elem = style_elem.find(f'{NS}basedOn')
        basedOn = basedOn_elem.get(f'{NS}val') if basedOn_elem is not None else '-'
        
        if stype == 'paragraph' and sid:
            styles[sid] = {
                'name': name,
                'basedOn': basedOn,
                'type': stype
            }
    
    return styles


def generate_mapping_draft(segments, template_styles, doc_title=""):
    """
    根据段落分析和模板样式，生成映射草案。
    返回格式化的文本表格 + 结构化映射数据。
    """
    # 模板可用样式名称列表
    tpl_names = {sid: info['name'] for sid, info in template_styles.items()}

    mapping_rules = []
    total_paragraphs = 0

    for (style_id, has_num, has_drawing, ilvl, num_type), info in segments.items():
        total_paragraphs += info['count']
        style_name = template_styles.get(style_id, {}).get('name', style_id)

        # 确定特征描述和默认目标
        if has_drawing:
            feature = '图片'
            target_id = 'af8'
            locked = False
            desc = '图中'
        elif has_num:
            if num_type == 'ordered':
                feature = f'有序列表 ilvl={ilvl}'
                target_id = 'a0'  # 有序编号
                locked = False
                desc = '有序编号'
            elif num_type == 'unordered':
                feature = f'无序列表 ilvl={ilvl}'
                # 先检查模板中是否有 'a1'（无序编号）样式，如果没有则使用段落样式
                if 'a1' in tpl_names:
                    target_id = 'a1'  # 无序编号
                    desc = '无序编号'
                else:
                    target_id = 'a8'  # 段落
                    desc = '段落（无序列表）'
                locked = False
            else:
                feature = f'列表(类型未知) ilvl={ilvl}'
                target_id = 'af0'  # List Paragraph
                locked = False
                desc = '列表段落'
        elif style_name.startswith('heading'):
            feature = '标题'
            target_id = style_id
            locked = True
            desc = style_name
        else:
            feature = '普通段落'
            target_id = 'a8'  # 段落
            locked = False
            desc = '段落'

        target_name = tpl_names.get(target_id, target_id)

        mapping_rules.append({
            'pandoc_style': style_name,
            'pandoc_style_id': style_id,
            'feature': feature,
            'segment_count': info['count'],
            'default_target': target_name,
            'target_style_id': target_id,
            'description': desc,
            'locked': locked,
            'samples': info['samples'],
        })

    table_rules = {
        'style': 'Table Grid', 'style_id': 'aff5',
        'header_bold': True, 'header_bg': 'D9D9D9',
        'layout': 'autofit', 'width': '100%',
        'alignment': 'left', 'valign': 'center'
    }

    draft = {
        'doc_title': doc_title,
        'template': '技术方案排版模板',
        'style_mapping': {
            'pandoc_to_template': mapping_rules,
            'table_rules': table_rules
        },
        'summary': {
            'total_paragraphs': total_paragraphs,
            'mappings': len(mapping_rules),
            'locked_mappings': sum(1 for r in mapping_rules if r['locked']),
            'user_editable_mappings': sum(1 for r in mapping_rules if not r['locked'])
        }
    }

    return draft


def format_mapping_table(draft):
    """
    将映射草案格式化为可读的文本表格，供用户确认或修改。

    返回 Markdown 格式的表格字符串。
    """
    lines = []
    lines.append(f"## {draft['doc_title']} — 样式映射表")
    lines.append("")
    lines.append("| 序号 | 特征 | pandoc样式 | → | 目标样式 | 段落数 | 示例 |")
    lines.append("|------|------|-----------|---|---------|--------|------|")

    for i, rule in enumerate(draft['style_mapping']['pandoc_to_template'], 1):
        lock = '🔒' if rule['locked'] else '✏️'
        samples = '; '.join(rule['samples'][:2])
        lines.append(
            f"| {i} | {lock} {rule['feature']} | `{rule['pandoc_style']}` | → | **{rule['default_target']}** | {rule['segment_count']} | {samples} |"
        )

    lines.append("")
    lines.append("**表格规则**: Table Grid（全边框）+ 标题行加粗灰底 + autofit + 100%宽度")
    lines.append("")
    lines.append("---")
    lines.append("🔒 = 标题锁定不可改 | ✏️ = 可修改目标样式")
    lines.append("")
    lines.append("请回复修改意见，例如：")
    lines.append('  - `3→段落`（把第3行的目标改为"段落"）')
    lines.append('  - `有序列表→有序编号加粗`')
    lines.append('  - `无序列表→并列项`')
    lines.append('  - `无修改，生成文档`')

    return '\n'.join(lines)


def parse_user_mapping_edits(draft, user_text):
    """
    解析用户的修改意见，更新映射草案。

    支持格式：
    - "3→段落" 或 "3->段落"：修改第N行的目标
    - "有序列表→有序编号加粗"：按特征关键词修改
    - "无序列表→并列项"：按特征关键词修改
    - "图片→图中"：按特征关键词修改
    - "无修改" 或 "no change"：不修改

    Returns:
        updated_draft: 更新后的映射草案
        changes: list of str，变更说明
    """
    changes = []
    rules = draft['style_mapping']['pandoc_to_template']

    # 构建模板样式名称→ID反查
    template_styles = {}  # name -> id（简化的，从 rules 中收集）
    for r in rules:
        template_styles[r['default_target']] = r['target_style_id']

    for line in user_text.strip().split('\n'):
        line = line.strip()
        if not line or line.startswith('#') or line.startswith('---'):
            continue
        if '无修改' in line or 'no change' in line.lower():
            continue

        # 格式1: "N→样式名" 或 "N->样式名"
        import re
        m = re.match(r'^(\d+)\s*[→->]+\s*(.+)$', line)
        if m:
            idx = int(m.group(1)) - 1
            target_name = m.group(2).strip()
            if 0 <= idx < len(rules):
                # 查找目标样式ID
                target_id = None
                for sid, name in template_styles.items():
                    if name == target_name:
                        target_id = sid
                        break
                # 也支持直接用ID
                if target_id is None:
                    for r in rules:
                        if r['target_style_id'] == target_name or r['default_target'] == target_name:
                            target_id = r['target_style_id']
                            break
                if target_id is None:
                    # 尝试直接作为ID
                    target_id = target_name

                old_target = rules[idx]['default_target']
                rules[idx]['target_style_id'] = target_id
                rules[idx]['default_target'] = target_name
                rules[idx]['locked'] = False  # 用户修改后解锁
                changes.append(f"行{idx+1}: {rules[idx]['feature']} {old_target} → {target_name}")
            continue

        # 格式2: "特征关键词→样式名"
        m = re.match(r'^(有序列表|无序列表|图片|普通段落)\s*[→->]+\s*(.+)$', line)
        if m:
            feature_key = m.group(1)
            target_name = m.group(2).strip()
            # 查找目标ID
            target_id = None
            for sid, name in template_styles.items():
                if name == target_name:
                    target_id = sid
                    break
            if target_id is None:
                target_id = target_name

            for r in rules:
                if feature_key in r['feature']:
                    old_target = r['default_target']
                    r['target_style_id'] = target_id
                    r['default_target'] = target_name
                    r['locked'] = False
                    changes.append(f"{r['feature']} ({r['pandoc_style']}): {old_target} → {target_name}")

    return draft, changes
    
    # 表格规则（固定）
    table_rules = {
        'style': 'Table Grid',
        'style_id': 'aff5',
        'header_bold': True,
        'header_bg': 'D9D9D9',
        'layout': 'autofit',
        'width': '100%',
        'alignment': 'left',
        'valign': 'center'
    }
    
    draft = {
        'doc_title': doc_title,
        'template': '技术方案排版模板',
        'style_mapping': {
            'pandoc_to_template': mapping_rules,
            'table_rules': table_rules
        },
        'summary': {
            'total_paragraphs': total_paragraphs,
            'mappings': len(mapping_rules),
            'locked_mappings': sum(1 for r in mapping_rules if r['locked']),
            'user_editable_mappings': sum(1 for r in mapping_rules if not r['locked'])
        }
    }
    
    return draft


def apply_style_mapping(pandoc_docx_path, mapping_json_path):
    """
    根据映射配置执行样式替换
    
    Args:
        pandoc_docx_path: pandoc 输出的 DOCX 文件路径（将被原地修改）
        mapping_json_path: 映射配置 JSON 文件路径
    
    Returns:
        stats: dict, 包含处理统计信息
    """
    # 读取映射配置
    with open(mapping_json_path, 'r', encoding='utf-8') as f:
        config = json.load(f)
    
    # 构建映射表
    style_map = {}
    for rule in config['style_mapping']['pandoc_to_template']:
        pandoc_id = rule['pandoc_style_id']
        target_id = rule['target_style_id']
        if pandoc_id and target_id:
            style_map[pandoc_id] = target_id
    
    # 读取 pandoc 输出
    with zipfile.ZipFile(pandoc_docx_path) as z:
        doc_xml = z.read('word/document.xml')
        items = {name: z.read(name) for name in z.namelist()}
    
    doc_root = etree.fromstring(doc_xml)
    stats = {'mapped': 0, 'skipped': 0, 'images': 0, 'tables': 0}
    
    # 处理段落
    for p in doc_root.iter(f'{NS}p'):
        pPr = p.find(f'{NS}pPr')
        if pPr is None:
            continue
        
        pStyle = pPr.find(f'{NS}pStyle')
        if pStyle is None:
            continue
        
        current_style = pStyle.get(f'{NS}val', '')
        
        # 检查是否是图片段落
        has_drawing = any(r.find(f'.//{NS}drawing') is not None for r in p.findall(f'{NS}r'))
        
        if has_drawing:
            # 图片段落 → 图中
            pStyle.set(f'{NS}val', 'af8')
            stats['images'] += 1
        elif current_style in style_map:
            pStyle.set(f'{NS}val', style_map[current_style])
            stats['mapped'] += 1
        else:
            stats['skipped'] += 1
    
    # 保存
    new_xml = etree.tostring(doc_root, xml_declaration=True, encoding='UTF-8', standalone=True)
    items['word/document.xml'] = new_xml
    
    # 写入临时文件再替换，避免锁冲突
    tmp_path = pandoc_docx_path + '.tmp'
    with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    os.replace(tmp_path, pandoc_docx_path)
    
    # 处理表格（如果配置了）
    table_rules = config['style_mapping'].get('table_rules')
    if table_rules:
        from core_converter import _postprocess_docx_tables
        _postprocess_docx_tables(pandoc_docx_path)
        stats['tables'] = 1  # 简化统计
    
    return stats


def analyze_and_generate_draft(pandoc_docx_path, template_docx_path, doc_title="", output_json_path=None):
    """
    一站式分析：解析 pandoc 输出 + 模板，生成映射草案
    
    Args:
        pandoc_docx_path: pandoc 输出的 DOCX 文件路径
        template_docx_path: 模板 DOCX 文件路径
        doc_title: 文档标题
        output_json_path: 输出 JSON 文件路径（可选）
    
    Returns:
        draft: dict, 映射草案
    """
    segments = analyze_pandoc_styles(pandoc_docx_path)
    template_styles = get_template_styles(template_docx_path)
    draft = generate_mapping_draft(segments, template_styles, doc_title)
    
    if output_json_path:
        with open(output_json_path, 'w', encoding='utf-8') as f:
            json.dump(draft, f, ensure_ascii=False, indent=2)
        print(f"映射草案已保存: {output_json_path}")
    
    return draft


# 示例用法
if __name__ == '__main__':
    import sys
    
    if len(sys.argv) < 3:
        print("用法: python style_mapper.py <pandoc_docx> <template_docx> [output.json]")
        sys.exit(1)
    
    pandoc_path = sys.argv[1]
    template_path = sys.argv[2]
    output_path = sys.argv[3] if len(sys.argv) > 3 else None
    
    draft = analyze_and_generate_draft(pandoc_path, template_path, output_json_path=output_path)
    
    print("\n=== 映射草案摘要 ===")
    print(f"文档: {draft['doc_title']}")
    print(f"总段落数: {draft['summary']['total_paragraphs']}")
    print(f"映射规则数: {draft['summary']['mappings']}")
    print(f"锁定映射: {draft['summary']['locked_mappings']}")
    print(f"用户可编辑: {draft['summary']['user_editable_mappings']}")
