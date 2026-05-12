# -*- coding: utf-8 -*-
"""
smartart_handler.py - SmartArt 检测、渲染与注入模块

双平台：
  Windows: Word COM → ExportAsFixedFormat(PDF) → pdf2image 提取页面
  Linux:   LibreOffice → PDF → pdftoppm/pdftocairo/pypdf 提取页面

流程：
  1. detect_smartart(docx) — XML 层面检测 SmartArt 及上下文
  2. render_smartart(docx, out_dir) — 平台自适应渲染为 PNG
  3. inject_smartart(output_docx, source_docx, images_dir) — 注入到输出 DOCX
"""

import os
import sys
import re
import shutil
import subprocess
import tempfile
import zipfile
import textwrap
from pathlib import Path
from lxml import etree

# ── Office XML 命名空间 ──
NS = {
    'w':   'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'mc':  'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'dgm': 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
    'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'a':   'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'wp':  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'ct':  'http://schemas.openxmlformats.org/package/2006/content-types',
    'pkg': 'http://schemas.openxmlformats.org/package/2006/relationships',  # document.xml.rels namespace
}

PKG_NS = '{' + NS['pkg'] + '}'  # document.xml.rels namespace

W = '{' + NS['w'] + '}'
R = '{' + NS['r'] + '}'
A = '{' + NS['a'] + '}'
PIC = '{' + NS['pic'] + '}'
WP = '{' + NS['wp'] + '}'
DGM = '{' + NS['dgm'] + '}'
CT = '{' + NS['ct'] + '}'


# ==============================================================
# 1. 检测
# ==============================================================

def detect_smartart(docx_path: str) -> dict:
    """
    检测 DOCX 中的所有 SmartArt 图形。
    
    Returns:
        {'has_smartart': bool, 'count': int,
         'details': [{
             'para_index': int,       # 在 body/paragraphs 中的位置
             'context_before': str,   # 前一段落文本
             'context_after': str,    # 后一段落文本
             'extent_cx': int,        # SmartArt 宽度 (EMU)
             'extent_cy': int,        # SmartArt 高度 (EMU)
             'diagram_files': [str],  # word/diagrams/ 中的文件
         }]}
    """
    with zipfile.ZipFile(docx_path, 'r') as z:
        diagram_files = [n for n in z.namelist() if n.startswith('word/diagrams/')]
        if not diagram_files:
            return {'has_smartart': False, 'count': 0, 'details': []}

        doc_xml = z.read('word/document.xml')
        root = etree.fromstring(doc_xml)
        paragraphs = list(root.iter(f'{W}p'))
        details = []

        for idx, para in enumerate(paragraphs):
            # 在段落中搜索 dgm 命名空间元素
            has_dgm = False
            for elem in para.iter():
                if elem.tag.startswith(DGM):
                    has_dgm = True
                    break
            if not has_dgm:
                continue

            # 上下文
            context_before = ''
            context_after = ''
            if idx > 0:
                context_before = _get_text(paragraphs[idx - 1])
            if idx < len(paragraphs) - 1:
                context_after = _get_text(paragraphs[idx + 1])

            # SmartArt 尺寸
            extent_cx, extent_cy = _get_smartart_extent(para)

            details.append({
                'para_index': idx,
                'context_before': context_before,
                'context_after': context_after,
                'extent_cx': extent_cx or 5486400,
                'extent_cy': extent_cy or 2266950,
                'diagram_files': diagram_files,
            })

        return {'has_smartart': len(details) > 0, 'count': len(details), 'details': details}


def _get_text(para):
    texts = [t.text or '' for t in para.iter(f'{W}t')]
    return ''.join(texts)


def _get_smartart_extent(para):
    """从段落的 <wp:extent> 提取 SmartArt 尺寸"""
    for elem in para.iter():
        if elem.tag == f'{WP}extent':
            cx = int(elem.get('cx', 0))
            cy = int(elem.get('cy', 0))
            return cx, cy
    return None, None


# ==============================================================
# 2. 渲染 — Windows (Word COM)
# ==============================================================

def render_smartart_windows(docx_path: str, output_dir: str) -> list:
    """
    Windows: VBScript 调用 Word COM → ExportAsFixedFormat(PDF)
           → PyMuPDF 分析页面文本块定位 SmartArt 区域 → 裁剪为 PNG
    
    Returns: [{'index': 1, 'image_path': str, 'context_before': str,
               'context_after': str, 'extent_cx': int, 'extent_cy': int}]
    """
    os.makedirs(output_dir, exist_ok=True)
    detection = detect_smartart(docx_path)
    if not detection['has_smartart']:
        return []

    # 1) VBScript: DOCX → PDF
    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, '_smartart_temp.pdf')
        _export_docx_to_pdf_vbs(docx_path, pdf_path)

        if not os.path.exists(pdf_path) or os.path.getsize(pdf_path) == 0:
            print("  [SmartArt] PDF 导出失败")
            return []

        # 2) PyMuPDF 渲染 + 裁剪
        try:
            import fitz
        except ImportError:
            print("  [SmartArt] 需要安装 PyMuPDF: pip install PyMuPDF")
            return []

        pdf = fitz.open(pdf_path)
        if pdf.page_count == 0:
            return []

        rendered = []
        for i, detail in enumerate(detection['details']):
            context_before = detail['context_before']
            context_after = detail['context_after']
            extent_cx = detail['extent_cx']
            extent_cy = detail['extent_cy']

            # 2a) 找出包含 context_before 的页面
            smartart_page = _find_smartart_page(pdf, context_before)
            if smartart_page is None:
                # fallback: 按段落比例估算
                smartart_page = _estimate_page(pdf, detail['para_index'], docx_path)
                print(f"  [SmartArt] 未找到上下文\"{context_before[:20]}...\"，估算为第 {smartart_page + 1} 页")
            else:
                print(f"  [SmartArt] 上下文\"{context_before[:20]}...\" 在第 {smartart_page + 1} 页")

            # 2b) 裁剪 SmartArt 区域
            img_path = _crop_smartart(pdf, smartart_page, context_before, context_after,
                                      output_dir, i + 1)
            if not img_path:
                print(f"  [SmartArt] 裁剪失败，使用整页渲染")
                # fallback: 整页
                page = pdf[smartart_page]
                pix = page.get_pixmap(dpi=200)
                img_path = os.path.join(output_dir, f"smartart_{i + 1}.png")
                pix.save(img_path)

            rendered.append({
                'index': i + 1,
                'image_path': img_path,
                'context_before': context_before,
                'context_after': context_after,
                'extent_cx': extent_cx,
                'extent_cy': extent_cy,
            })
            print(f"  SmartArt #{i + 1}: {img_path} ({os.path.getsize(img_path)} bytes)")

        pdf.close()
        return rendered


def _export_docx_to_pdf_vbs(docx_path: str, pdf_path: str):
    """
    使用 VBScript 调用 Word COM 将 DOCX 导出为 PDF。
    
    VBScript 参数传递对中文路径支持不佳，先复制到 ASCII 临时路径。
    """
    # 如果路径含非ASCII字符，复制到纯ASCII临时路径
    import shutil as _shutil
    _input_path = docx_path
    _tmp_copy = False
    try:
        _input_path.encode('ascii')
    except (UnicodeEncodeError, UnicodeDecodeError):
        _input_path = os.path.join(tempfile.gettempdir(),
                                    f'_wb_smartart_src_{Path(docx_path).stem}.docx'
                                    if Path(docx_path).stem.isascii()
                                    else '_wb_smartart_src.docx')
        _shutil.copy2(docx_path, _input_path)
        _tmp_copy = True

    vbs_code = textwrap.dedent("""\
        On Error Resume Next
        Dim w, d, fso
        Set fso = CreateObject("Scripting.FileSystemObject")
        Set w = CreateObject("Word.Application")
        If Err.Number <> 0 Then WScript.Echo "ERR:" & Err.Description: WScript.Quit 1
        w.Visible = False
        w.DisplayAlerts = 0
        Set d = w.Documents.Open(fso.GetAbsolutePathName("{input}"))
        If Err.Number <> 0 Then WScript.Echo "ERR_OPEN:" & Err.Description: w.Quit: WScript.Quit 1
        d.ExportAsFixedFormat fso.GetAbsolutePathName("{output}"), 17, False, 0, 0, 0, 0, 0, True, False, 0, True, True, False
        If Err.Number <> 0 Then WScript.Echo "ERR_EXPORT:" & Err.Description
        d.Close False
        w.Quit
        WScript.Echo "OK"
    """).format(
        input=_input_path.replace('/', '\\'),
        output=pdf_path.replace('/', '\\')
    )

    vbs_file = os.path.join(tempfile.gettempdir(), '_wb_smartart_export.vbs')
    with open(vbs_file, 'w', encoding='utf-8') as f:
        f.write(vbs_code)

    result = subprocess.run(
        ['cscript', '//nologo', vbs_file],
        capture_output=True, text=False, timeout=120
    )
    # 解码输出，处理 GBK 编码问题
    stdout = result.stdout.decode('utf-8', errors='replace') if isinstance(result.stdout, bytes) else (result.stdout or '')
    stderr = result.stderr.decode('utf-8', errors='replace') if isinstance(result.stderr, bytes) else (result.stderr or '')
    if 'ERR' in stdout or 'ERR' in stderr:
        print(f"  [SmartArt] VBScript 错误: {stdout.strip()}")
        raise RuntimeError(f"VBScript export failed: {stdout}")

    os.remove(vbs_file)

    # 清理临时复制
    if _tmp_copy and os.path.exists(_input_path):
        try: os.remove(_input_path)
        except: pass


def _find_smartart_page(pdf, context_before: str, max_search_chars=30) -> int | None:
    """在 PDF 中查找包含上下文文本的页面"""
    needle = context_before[:max_search_chars].strip()
    if not needle:
        return None
    for page_num in range(pdf.page_count):
        page_text = pdf[page_num].get_text()
        if needle in page_text:
            return page_num
    # 模糊匹配
    words = set(needle) - {'的', '了', '是', '在', '有', '和', '与', '为', '以'}
    best_page = None
    best_score = 0
    for page_num in range(pdf.page_count):
        page_text = pdf[page_num].get_text()
        hits = sum(1 for w in words if w in page_text)
        if hits > best_score:
            best_score = hits
            best_page = page_num
    if best_score >= 3:
        return best_page
    return None


def _estimate_page(pdf, para_index: int, docx_path: str) -> int:
    """按段落比例估算 SmartArt 所在的 PDF 页面"""
    with zipfile.ZipFile(docx_path, 'r') as z:
        doc_xml = z.read('word/document.xml')
        body = etree.fromstring(doc_xml).find(f'{W}body')
        total_paras = len(list(body.iter(f'{W}p'))) if body is not None else 200
    total_pages = max(pdf.page_count, 1)
    return min(max(0, int(para_index / max(total_paras, 1) * total_pages)), total_pages - 1)


def _crop_smartart(pdf, page_num: int, context_before: str, context_after: str,
                   output_dir: str, img_index: int) -> str | None:
    """
    从 PDF 页面中裁剪 SmartArt 区域。
    使用 PyMuPDF 分析文本块位置，在前后文之间区域裁剪。
    """
    page = pdf[page_num]
    blocks = page.get_text("blocks")
    # blocks: [(x0, y0, x1, y1, text, block_type, ...), ...]

    # 找前后文块
    before_y1 = None
    after_y0 = None

    needle_before = context_before[:30].strip()
    needle_after = context_after[:30].strip()

    for b in blocks:
        text = b[4].strip()
        if needle_before and needle_before in text:
            before_y1 = b[3]  # bottom y
        if needle_after and needle_after in text:
            if after_y0 is None:
                after_y0 = b[1]  # top y

    if before_y1 is not None and after_y0 is not None and before_y1 < after_y0:
        # 有前后文，裁剪中间区域
        scale = 200 / 72  # DPI / 72
        top = int((before_y1 - 5) * scale)
        bottom = int((after_y0 + 5) * scale)

        if bottom - top < 50:  # 太小可能是定位不准
            return _crop_full_width(page, top, top + 700, output_dir, img_index)  # 700pt ≈ 19.4cm

        pix = page.get_pixmap(dpi=200)
        from PIL import Image
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)

        left = int(50 * scale)
        right = int((page.rect.width - 50) * scale)
        cropped = img.crop((left, top, right, bottom))

        out_path = os.path.join(output_dir, f"smartart_{img_index}.png")
        cropped.save(out_path)
        return out_path

    # 只有前文或没有上下文宽
    if before_y1 is not None:
        return _crop_full_width(page, int((before_y1 - 5) * 200/72),
                                int((before_y1 + 500) * 200/72), output_dir, img_index)

    return None


def _crop_full_width(page, top_px: int, bottom_px: int, output_dir: str, img_index: int) -> str:
    """在指定垂直范围内裁剪全宽度"""
    pix = page.get_pixmap(dpi=200)
    from PIL import Image
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    left = int(50 * 200 / 72)
    right = int((page.rect.width - 50) * 200 / 72)
    cropped = img.crop((left, max(0, top_px), right, min(pix.height, bottom_px)))
    out_path = os.path.join(output_dir, f"smartart_{img_index}.png")
    cropped.save(out_path)
    return out_path


# ==============================================================
# 3. 渲染 — Linux (LibreOffice)
# ==============================================================

def render_smartart_libreoffice(docx_path: str, output_dir: str) -> list:
    """
    Linux: LibreOffice → PDF → PyMuPDF 裁剪 SmartArt 区域
    """
    os.makedirs(output_dir, exist_ok=True)
    abs_docx = os.path.abspath(docx_path)
    detection = detect_smartart(docx_path)
    if not detection['has_smartart']:
        return []

    rendered = []
    with tempfile.TemporaryDirectory() as tmp:
        # 1) LibreOffice → PDF
        try:
            subprocess.run(
                ['libreoffice', '--headless', '--convert-to', 'pdf',
                 '--outdir', tmp, abs_docx],
                capture_output=True, check=True, timeout=180
            )
        except:
            print("  [SmartArt] LibreOffice 转换失败")
            return []

        pdf_files = sorted([f for f in os.listdir(tmp) if f.endswith('.pdf')])
        if not pdf_files:
            return []
        pdf_path = os.path.join(tmp, pdf_files[0])

        # 2) PyMuPDF 裁剪
        try:
            import fitz
        except ImportError:
            print("  [SmartArt] 需要安装 PyMuPDF")
            return []

        pdf = fitz.open(pdf_path)
        if pdf.page_count == 0:
            return []

        for i, detail in enumerate(detection['details']):
            context_before = detail['context_before']
            context_after = detail['context_after']

            page_num = _find_smartart_page(pdf, context_before)
            if page_num is None:
                page_num = _estimate_page(pdf, detail['para_index'], docx_path)

            img_path = _crop_smartart(pdf, page_num, context_before, context_after,
                                      output_dir, i + 1)
            if img_path is None:
                page = pdf[page_num]
                pix = page.get_pixmap(dpi=150)
                img_path = os.path.join(output_dir, f"smartart_{i + 1}.png")
                pix.save(img_path)

            rendered.append({
                'index': i + 1,
                'image_path': img_path,
                'context_before': context_before,
                'context_after': context_after,
                'extent_cx': detail['extent_cx'],
                'extent_cy': detail['extent_cy'],
            })

        pdf.close()
        return rendered


def render_smartart(docx_path: str, output_dir: str) -> list:
    """平台自适应的渲染入口"""
    if os.name == 'nt':
        return render_smartart_windows(docx_path, output_dir)
    else:
        return render_smartart_libreoffice(docx_path, output_dir)


# ==============================================================
# 4. 注入 — 将 SmartArt PNG 插入输出 DOCX
# ==============================================================

def inject_smartart(output_docx_path: str, source_docx_path: str,
                    images: list = None, output_images_dir: str = None) -> str:
    """
    将渲染好的 SmartArt PNG 注入到输出 DOCX 的正确位置。
    
    位置策略：在输出 DOCX 中找到 context_before 文本对应的段落，
    在其后插入 SmartArt 图片段落。
    
    Args:
        output_docx_path: 已生成的输出 DOCX 路径
        source_docx_path: 源 DOCX 路径（用于检测 SmartArt）
        images: 渲染好的 SmartArt 图片列表，不传则自动渲染
        output_images_dir: 图片目录
    
    Returns:
        output_docx_path (原地修改)
    """
    if images is None:
        if output_images_dir is None:
            output_images_dir = os.path.join(os.path.dirname(output_docx_path), 'images_smartart')
        images = render_smartart(source_docx_path, output_images_dir)

    if not images:
        return output_docx_path

    print(f"\n[SmartArt] 注入 {len(images)} 张图片到输出文档...")

    for img in images:
        _inject_single_image(output_docx_path, img)

    print("[SmartArt] 注入完成")
    return output_docx_path


def _find_next_rId(items):
    """从现有 rels 中找下一个可用的 rId"""
    rels_xml = items.get('word/_rels/document.xml.rels', b'')
    rels_root = etree.fromstring(rels_xml)
    max_id = 0
    # document.xml.rels 使用 package namespace，不是 officeDocument
    for rel in rels_root:
        rid = rel.get('Id', '')
        m = re.search(r'rId(\d+)', rid)
        if m:
            max_id = max(max_id, int(m.group(1)))
    return max_id + 1


def _find_image_rIds(items, img_filename):
    """检查图片是否已在 rels 中有条目"""
    rels_xml = items.get('word/_rels/document.xml.rels', b'')
    rels_root = etree.fromstring(rels_xml)
    for rel in rels_root.iter(f'{R}Relationship'):
        if rel.get('Target', '').endswith(img_filename):
            return rel.get('Id')
    return None


def _inject_single_image(output_docx_path: str, img_info: dict):
    """
    在输出 DOCX 中找到 context_before 段落，在其后插入 SmartArt 图片。
    """
    img_path = img_info['image_path']
    context_before = img_info.get('context_before', '')
    context_after = img_info.get('context_after', '')
    extent_cx = img_info.get('extent_cx', 5486400)
    extent_cy = img_info.get('extent_cy', 2266950)
    img_idx = img_info.get('index', 1)

    img_filename = os.path.basename(img_path)
    # 确保唯一文件名
    base, ext = os.path.splitext(img_filename)
    img_filename = f"{base}_injected{ext}"

    with zipfile.ZipFile(output_docx_path, 'r') as zin:
        names = zin.namelist()
        items = {}
        for name in names:
            items[name] = zin.read(name)

    # ── 1) 查找插入位置 ──
    doc_xml = items['word/document.xml']
    root = etree.fromstring(doc_xml)
    body = root.find(f'{W}body')
    if body is None:
        print("  [SmartArt] 无法定位 body")
        return

    paras = list(body.iter(f'{W}p'))

    # 找 context_before 匹配的段落（带后文验证）
    insert_after_idx = _find_context_para(paras, context_before, context_after)
    target_para = paras[insert_after_idx] if 0 <= insert_after_idx < len(paras) else None
    if target_para is None:
        # fallback: 在文档末尾插入
        insert_after_idx = len(paras) - 1
        print(f"  未找到上下文段落，插入到末尾")
    else:
        print(f"  找到上下文段落 #{insert_after_idx}: \"{context_before[:40]}...\"")

    # ── 2) 添加图片到 media ──
    media_key = f'word/media/{img_filename}'
    with open(img_path, 'rb') as f:
        items[media_key] = f.read()

    # ── 3) 更新 [Content_Types].xml ──
    ct_key = '[Content_Types].xml'
    ct_xml = items.get(ct_key, b'').decode('utf-8')
    png_override = (f'<Override PartName="/word/media/{img_filename}" '
                    f'ContentType="image/png"/>')
    if png_override not in ct_xml:
        ct_xml = ct_xml.replace('</Types>', f'{png_override}\n</Types>')
        items[ct_key] = ct_xml.encode('utf-8')

    # ── 4) 更新 word/_rels/document.xml.rels ──
    rels_key = 'word/_rels/document.xml.rels'
    rels_xml = items.get(rels_key, b'').decode('utf-8')
    img_rid = f'rId{_find_next_rId(items)}'
    img_rel = (f'<Relationship Id="{img_rid}" '
               f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
               f'Target="media/{img_filename}"/>')
    if img_rid not in rels_xml:
        rels_xml = rels_xml.replace('</Relationships>', f'{img_rel}\n</Relationships>')
        items[rels_key] = rels_xml.encode('utf-8')

    # ── 5) 在目标段落之后插入图片段落 ──
    img_para = _build_image_paragraph(img_rid, extent_cx, extent_cy, img_idx)
    parent = target_para.getparent() if target_para is not None else body
    if parent is not None:
        # 找到目标段落的索引
        children = list(parent)
        try:
            pos = children.index(target_para) + 1
        except ValueError:
            pos = len(children)
        parent.insert(pos, img_para)

    # ── 6) 写入 ──
    new_doc_xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    items['word/document.xml'] = new_doc_xml

    tmp_path = output_docx_path + '.smartart_tmp'
    with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    os.replace(tmp_path, output_docx_path)
    print(f"  SmartArt 图片已插入: {img_filename}")


def _find_context_para(paras, context_before, context_after, max_scan=5):
    """
    在段落列表中查找 SmartArt 前文匹配的最佳位置。
    
    策略：
    1. 先找 context_before 和 context_after 都匹配的段落（精确）
    2. 再找仅 context_before 精确匹配的段落（跳过 TOC/目录区域）
    3. 最后模糊匹配
    """
    before_needle = context_before[:30].strip()
    after_needle = context_after[:30].strip()

    best_idx = 0
    best_score = 0

    for i, p in enumerate(paras):
        texts = [t.text or '' for t in p.iter(f'{W}t')]
        text = ''.join(texts)

        # 检查后文是否匹配
        after_matches = False
        if after_needle:
            for k in range(1, max_scan + 1):
                if i + k < len(paras):
                    next_texts = [t.text or '' for t in paras[i + k].iter(f'{W}t')]
                    next_text = ''.join(next_texts)
                    if after_needle in next_text:
                        after_matches = True
                        break

        if before_needle in text:
            if after_matches:
                # 最佳：前后文都匹配
                return i
            else:
                # 仅前文匹配 - 继续扫描找更好的
                if i > best_idx:  # 取靠后的（跳过 TOC）
                    best_idx = i
                    best_score = 5

    if best_score >= 5:
        return best_idx

    # 最坏情况：在文档末尾插入
    if len(paras) > 0:
        return len(paras) - 1
    return 0


def _build_image_paragraph(rid, cx, cy, idx):
    """构建包含图片的 OOXML 段落元素"""
    from lxml import etree as _etree

    # 注册命名空间以确保 XML 序列化正确
    for _ns, _uri in [
        ('a', NS['a']),
        ('r', NS['r']),
        ('pic', NS['pic']),
        ('wp', NS['wp']),
        ('w', NS['w']),
    ]:
        _etree.register_namespace(_ns, _uri)

    # 段落
    para = _etree.Element(f'{W}p')
    pPr = etree.SubElement(para, f'{W}pPr')
    etree.SubElement(pPr, f'{W}jc', {f'{W}val': 'center'})
    etree.SubElement(pPr, f'{W}spacing', {f'{W}before': '120', f'{W}after': '120'})

    run = etree.SubElement(para, f'{W}r')
    rPr = etree.SubElement(run, f'{W}rPr')
    etree.SubElement(rPr, f'{W}noProof')

    drawing = etree.SubElement(run, f'{W}drawing')

    # inline
    inline = etree.SubElement(drawing, f'{WP}inline',
                              {'distT': '0', 'distB': '0', 'distL': '0', 'distR': '0'})
    etree.SubElement(inline, f'{WP}extent', {'cx': str(cx), 'cy': str(cy)})
    etree.SubElement(inline, f'{WP}effectExtent', {'l': '0', 't': '0', 'r': '0', 'b': '0'})
    etree.SubElement(inline, f'{WP}docPr', {'id': str(idx), 'name': f'SmartArt_{idx}'})

    cNv = etree.SubElement(inline, f'{WP}cNvGraphicFramePr')
    gl = etree.SubElement(cNv, f'{A}graphicFrameLocks')
    gl.set(f'{A}noChangeAspect', '1')

    graphic = etree.SubElement(inline, f'{A}graphic')
    gd = etree.SubElement(graphic, f'{A}graphicData',
                          {'uri': 'http://schemas.openxmlformats.org/drawingml/2006/picture'})

    pic = etree.SubElement(gd, f'{PIC}pic')

    # nvPicPr
    nv = etree.SubElement(pic, f'{PIC}nvPicPr')
    etree.SubElement(nv, f'{PIC}cNvPr', {'id': '0', 'name': f'Picture {idx}'})
    etree.SubElement(nv, f'{PIC}cNvPicPr')

    # blipFill
    bf = etree.SubElement(pic, f'{PIC}blipFill')
    blip = etree.SubElement(bf, f'{A}blip')
    blip.set(f'{R}embed', rid)
    stretch = etree.SubElement(bf, f'{A}stretch')
    etree.SubElement(stretch, f'{A}fillRect')

    # spPr
    sp = etree.SubElement(pic, f'{PIC}spPr')
    xfrm = etree.SubElement(sp, f'{A}xfrm')
    etree.SubElement(xfrm, f'{A}off', {'x': '0', 'y': '0'})
    etree.SubElement(xfrm, f'{A}ext', {'cx': str(cx), 'cy': str(cy)})
    geom = etree.SubElement(sp, f'{A}prstGeom', {'prst': 'rect'})
    etree.SubElement(geom, f'{A}avLst')

    return para


# ==============================================================
# 5. 一站式接口
# ==============================================================

def handle_smartart(source_docx_path: str, output_docx_path: str) -> str:
    """
    一站式 SmartArt 处理：检测 → 渲染 → 注入
    
    Args:
        source_docx_path: 源 DOCX
        output_docx_path: 已生成的输出 DOCX（会被原地修改）
    
    Returns:
        output_docx_path
    """
    # 1) 检测
    detection = detect_smartart(source_docx_path)
    if not detection['has_smartart']:
        return output_docx_path

    print(f"[SmartArt] 检测到 {detection['count']} 个 SmartArt 图形")

    # 2) 渲染
    tmp_images_dir = os.path.join(
        os.path.dirname(output_docx_path),
        f'.smartart_render_{Path(output_docx_path).stem}'
    )
    os.makedirs(tmp_images_dir, exist_ok=True)

    images = render_smartart(source_docx_path, tmp_images_dir)
    if not images:
        print("[SmartArt] 渲染失败，跳过注入")
        return output_docx_path

    # 3) 注入
    inject_smartart(output_docx_path, source_docx_path, images=images)

    # 清洗临时目录
    try: shutil.rmtree(tmp_images_dir)
    except: pass

    return output_docx_path


# ==============================================================
# 命令行测试
# ==============================================================

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("用法:")
        print("  python smartart_handler.py detect <docx>          # 检测")
        print("  python smartart_handler.py render <docx> <out>    # 渲染")
        print("  python smartart_handler.py inject <out> <src>     # 注入")
        sys.exit(1)

    cmd = sys.argv[1]

    if cmd == 'detect':
        r = detect_smartart(sys.argv[2])
        print(f"检测结果: 有={r['has_smartart']}, 数量={r['count']}")
        for d in r['details']:
            print(f"  para #{d['para_index']}: \"{d['context_before'][:60]}\" "
                  f"尺寸={d['extent_cx']}x{d['extent_cy']}")

    elif cmd == 'render':
        out = sys.argv[3] if len(sys.argv) > 3 else tempfile.mkdtemp()
        images = render_smartart(sys.argv[2], out)
        print(f"渲染结果: {len(images)} 张图片")
        for img in images:
            print(f"  #{img['index']}: {img['image_path']}")

    elif cmd == 'inject':
        inject_smartart(sys.argv[2], sys.argv[3])

    elif cmd == 'all':
        handle_smartart(sys.argv[2], sys.argv[3])
        print(f"完成: {sys.argv[3]}")
