import sys
import os
import copy
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Twips
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
import pypandoc

# 新增：从源表格复制表格（保留合并单元格）
def copy_table_with_merge(source_table, target_doc):
    """
    从源表格复制 XML 到目标文档，完整保留合并单元格（vMerge/gridSpan）
    :param source_table: 源表格对象
    :param target_doc: 目标 Document 对象
    :return: 新创建的表格对象
    """
    from lxml import etree
    
    # 获取源表格的 XML 元素
    src_tbl = source_table._element
    
    # 深度复制 XML（避免修改源文档）
    import copy
    new_tbl = copy.deepcopy(src_tbl)
    
    # 插入到目标文档的 body 末尾
    target_doc.element.body.append(new_tbl)
    
    # 返回新创建的表格对象
    new_table = target_doc.tables[-1]
    return new_table


def docx_to_md(docx_path, md_path):
    doc = Document(docx_path)
    md_content = []
    image_idx = 1

    for para in doc.paragraphs:
        style_name = para.style.name
        text = para.text
        
        if style_name.startswith('heading') or style_name.startswith('Heading'):
            level = int(style_name.split(' ')[1])
            md_content.append('#' * level + ' ' + text.strip())
        else:
            if text.strip():
                md_content.append(text.strip())
            else:
                md_content.append('')
            
            if hasattr(para._element, 'drawing_lst') and para._element.drawing_lst:
                for drawing in para._element.drawing_lst:
                    blips = list(drawing.iter(qn('a:blip')))
                    for blip in blips:
                        embed = blip.get(qn('r:embed'))
                        if embed and embed in doc.part.rels:
                            image_part = doc.part.related_parts[embed]
                            image_path = f"image_{image_idx}.png"
                            image_idx += 1
                            with open(image_path, 'wb') as f:
                                f.write(image_part.blob)
                            md_content.append(f"![Image]({image_path})")
                            md_content.append('')  # 图片后加空行，防止 pypandoc 合并段落

    for table in doc.tables:
        table_md = []
        header_row = []
        for cell in table.rows[0].cells:
            header_row.append(cell.text.strip())
        table_md.append('| ' + ' | '.join(header_row) + ' |')
        table_md.append('| ' + ' | '.join(['---' for _ in header_row]) + ' |')
        
        for row in table.rows[1:]:
            row_cells = []
            for cell in row.cells:
                row_cells.append(cell.text.strip())
            table_md.append('| ' + ' | '.join(row_cells) + ' |')
        
        md_content.extend(table_md)
        md_content.append('')  # 表格后加空行，防止与后续内容合并

    with open(md_path, 'w', encoding='utf-8') as f:
        content = '\n'.join(md_content)
        f.write(content)
    print(f"已转换为Markdown：{md_path}")


def apply_styles_to_document(source_doc, template_doc):
    template_styles = {s.name: s for s in template_doc.styles}
    
    for i, para in enumerate(source_doc.paragraphs):
        if i < len(template_doc.paragraphs):
            target_para = template_doc.paragraphs[i]
        else:
            target_para = template_doc.add_paragraph()
        
        target_para.text = para.text
        
        style_name = para.style.name
        if style_name in template_styles:
            target_para.style = template_styles[style_name]
        elif style_name.lower().startswith('heading'):
            try:
                level = int(style_name.split(' ')[-1])
                heading_style = f'Heading {level}'
                if heading_style in template_styles:
                    target_para.style = template_styles[heading_style]
            except:
                pass
    
    return template_doc


def copy_tables(source_doc, target_doc):
    while len(target_doc.tables) < len(source_doc.tables):
        pass
    
    for i, table in enumerate(source_doc.tables):
        if i < len(target_doc.tables):
            target_table = target_doc.tables[i]
            for row_idx, row in enumerate(table.rows):
                if row_idx < len(target_table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        if cell_idx < len(target_table.rows[row_idx].cells):
                            target_table.rows[row_idx].cells[cell_idx].text = cell.text


def md_to_docx(md_path, template_path, output_path):
    temp_docx = 'temp_output.docx'
    pypandoc.convert_file(md_path, 'docx', outputfile=temp_docx)

    temp_doc = Document(temp_docx)
    
    template_doc = Document(template_path)
    
    source_paras = temp_doc.paragraphs
    source_tables = temp_doc.tables
    
    template_paras = template_doc.paragraphs
    
    for i, para in enumerate(source_paras):
        if i < len(template_paras):
            target_para = template_paras[i]
        else:
            target_para = template_doc.add_paragraph()
        
        target_para.text = para.text
        
        style_name = para.style.name
        style_names_lower = [s.name.lower() for s in template_doc.styles]
        
        if style_name in style_names_lower:
            for s in template_doc.styles:
                if s.name.lower() == style_name.lower():
                    target_para.style = s
                    break
        elif style_name.lower().startswith('heading'):
            try:
                level = int(style_name.split(' ')[-1])
                heading_style = f'Heading {level}'
                for s in template_doc.styles:
                    if s.name == heading_style:
                        target_para.style = s
                        break
            except:
                pass
    
    while len(template_doc.tables) < len(source_tables):
        pass
    
    for i, table in enumerate(source_tables):
        if i < len(template_doc.tables):
            target_table = template_doc.tables[i]
            for row_idx, row in enumerate(table.rows):
                if row_idx < len(target_table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        if cell_idx < len(target_table.rows[row_idx].cells):
                            target_table.rows[row_idx].cells[cell_idx].text = cell.text

    template_doc.save(output_path)
    if os.path.exists(temp_docx):
        os.remove(temp_docx)
    print(f"已转换为Word：{output_path}")


def clean_temp_files():
    temp_files = ['temp_conversion.md', 'temp_output.docx']
    for file in temp_files:
        if os.path.exists(file):
            os.remove(file)
    
    image_files = [f for f in os.listdir('.') if f.startswith('image_') and f.endswith('.png')]
    for file in image_files:
        if os.path.exists(file):
            os.remove(file)


def convert_with_md(source_path, template_path, output_path, preserve_merge=True):
    """
    转换 DOCX 到 DOCX：
    1. 始终用 pypandoc + 模板保留样式
    2. 如果 preserve_merge=True，用源文件表格 XML 替换（保留合并）
    """
    md_path = 'temp_conversion.md'
    
    # Step 1: 源文件 -> Markdown（提取内容）
    docx_to_md(source_path, md_path)
    
    # Step 2: Markdown -> DOCX（用模板保留样式）
    temp_docx = 'temp_output.docx'
    try:
        pypandoc.convert_file(md_path, 'docx', outputfile=temp_docx,
                              extra_args=['--reference-doc', template_path])
        print(f"✓ 已通过 pypandoc 转换（应用模板样式）")
    except Exception as e:
        print(f"✗ pypandoc 转换失败: {e}")
        return
    
    # Step 3: 如果需要保留合并，用源文件表格替换输出文件的表格
    if preserve_merge:
        output_doc = Document(temp_docx)
        body = output_doc.element.body
        
        # 删除输出文件中的所有表格（pypandoc 生成的表格没有合并）
        tbls_to_remove = list(body.findall('.//' + qn('w:tbl')))
        for tbl in tbls_to_remove:
            tbl.getparent().remove(tbl)
        
        # 把源文件的表格 XML 复制过来（插入到文档末尾）
        src_doc = Document(source_path)
        for src_table in src_doc.tables:
            new_tbl = copy.deepcopy(src_table._element)
            body.append(new_tbl)
        
        output_doc.save(output_path)
        print(f"✓ 已保留表格合并单元格（表格在文档末尾）")
    else:
        # 不保留合并，直接保存 pypandoc 的输出
        import shutil
        if os.path.exists(temp_docx):
            shutil.move(temp_docx, output_path)
    
    # 清理临时文件
    clean_temp_files()
    if os.path.exists(temp_docx):
        os.remove(temp_docx)
    
    print(f"转换完成：{output_path}")


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='转换 DOCX 到 DOCX（保留样式和表格合并）')
    parser.add_argument('source', help='源 DOCX 文件路径')
    parser.add_argument('template', help='模板 DOCX 文件路径')
    parser.add_argument('output', help='输出 DOCX 文件路径')
    parser.add_argument('--no-merge', action='store_true', help='不保留合并单元格（使用原 markdown 流程）')
    
    args = parser.parse_args()
    
    preserve_merge = not args.no_merge
    convert_with_md(args.source, args.template, args.output, preserve_merge)
