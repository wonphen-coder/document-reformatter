from docx.shared import Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 页面宽度设置（A4纸减去左右边距，约5.77英寸）
PAGE_WIDTH = 5.77

def calculate_column_widths(table):
    """
    计算表格列宽
    首先根据内容调整列宽，然后统一调整到与输出模板页面同宽
    :param table: 表格对象
    :return: 列宽列表（英寸）
    """
    num_cols = len(table.columns)
    num_rows = len(table.rows)

    if num_cols == 0 or num_rows == 0:
        return []

    # 1. 首先根据内容计算每列的最小宽度
    col_widths = [0] * num_cols
    
    # 字符宽度估算（英寸）
    avg_char_width = 0.055  # 平均字符宽度
    min_col_width = 0.3     # 最小列宽（英寸）
    
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            # 计算单元格文本长度
            text_length = len(cell.text)
            # 估算所需宽度
            estimated_width = text_length * avg_char_width
            # 取最大值
            col_widths[i] = max(col_widths[i], estimated_width)

    # 2. 确保每列至少有最小宽度
    for i in range(num_cols):
        col_widths[i] = max(col_widths[i], min_col_width)

    # 3. 计算总宽度
    total_content_width = sum(col_widths)
    
    if total_content_width == 0:
        # 如果没有内容，平均分配宽度
        return [Inches(PAGE_WIDTH / num_cols)] * num_cols
    
    # 4. 如果内容总宽度小于页面宽度，先按比例放大到接近页面宽度
    if total_content_width < PAGE_WIDTH:
        # 计算放大比例，使总宽度接近页面宽度但保留一定边距
        target_width = PAGE_WIDTH * 0.95  # 保留5%边距
        scale_factor = target_width / total_content_width

        # 按比例调整所有列宽
        col_widths_inches = []
        total_adjusted_width = 0

        # 调整前n-1列
        for i in range(num_cols - 1):
            adjusted_width = col_widths[i] * scale_factor
            col_widths_inches.append(Inches(adjusted_width))
            total_adjusted_width += adjusted_width

        # 最后一列调整为剩余宽度，确保总和接近页面宽度
        last_col_width = target_width - total_adjusted_width
        col_widths_inches.append(Inches(max(last_col_width, min_col_width)))

        return col_widths_inches
    
    # 5. 如果内容总宽度大于页面宽度，压缩到页面宽度
    scale_factor = PAGE_WIDTH / total_content_width

    col_widths_inches = []
    total_adjusted_width = 0

    # 调整前n-1列
    for i in range(num_cols - 1):
        adjusted_width = col_widths[i] * scale_factor
        col_widths_inches.append(Inches(max(adjusted_width, min_col_width)))
        total_adjusted_width += adjusted_width

    # 最后一列调整为剩余宽度，确保总和为页面宽度
    last_col_width = PAGE_WIDTH - total_adjusted_width
    col_widths_inches.append(Inches(max(last_col_width, min_col_width)))

    return col_widths_inches


def set_column_widths(table, widths):
    """
    设置表格列宽
    :param table: 表格对象
    :param widths: 列宽列表
    """
    if not widths:
        return

    for row in table.rows:
        for i, cell in enumerate(row.cells):
            if i < len(widths):
                cell.width = widths[i]


def set_table_borders(table):
    """
    设置表格所有边框
    :param table: 表格对象
    """
    tbl = table._element
    tblPr = tbl.tblPr

    # 设置表格边框类型为"全部边框"
    tblBorders = OxmlElement('w:tblBorders')

    # 上边框
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single')
    top.set(qn('w:sz'), '4')
    top.set(qn('w:space'), '0')
    top.set(qn('w:color'), '000000')
    tblBorders.append(top)

    # 下边框
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '4')
    bottom.set(qn('w:space'), '0')
    bottom.set(qn('w:color'), '000000')
    tblBorders.append(bottom)

    # 左边框
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '4')
    left.set(qn('w:space'), '0')
    left.set(qn('w:color'), '000000')
    tblBorders.append(left)

    # 右边框
    right = OxmlElement('w:right')
    right.set(qn('w:val'), 'single')
    right.set(qn('w:sz'), '4')
    right.set(qn('w:space'), '0')
    right.set(qn('w:color'), '000000')
    tblBorders.append(right)

    # 内部水平边框
    hInside = OxmlElement('w:insideH')
    hInside.set(qn('w:val'), 'single')
    hInside.set(qn('w:sz'), '4')
    hInside.set(qn('w:space'), '0')
    hInside.set(qn('w:color'), '000000')
    tblBorders.append(hInside)

    # 内部垂直边框
    vInside = OxmlElement('w:insideV')
    vInside.set(qn('w:val'), 'single')
    vInside.set(qn('w:sz'), '4')
    vInside.set(qn('w:space'), '0')
    vInside.set(qn('w:color'), '000000')
    tblBorders.append(vInside)

    tblPr.append(tblBorders)


def format_table(table):
    """
    格式化表格：调整列宽并设置边框
    :param table: 表格对象
    """
    # 计算并设置列宽
    col_widths = calculate_column_widths(table)
    if col_widths:
        set_column_widths(table, col_widths)

    # 设置所有边框
    set_table_borders(table)