import re

# 模板类型常量
TEMPLATE_TECH = '技术方案排版模板'
TEMPLATE_GOV = '机关公文排版模板'
TEMPLATE_THESIS = '专硕论文排版模板'


def should_exclude_as_heading(text, max_length=50):
    s = text.strip()
    if not s:
        return True
    if len(s) > max_length:
        return True
    # 不再排除以标点结尾的文本，因为"2.1 什么是xxx？"是有效的标题格式
    # 只要标点数量不超过阈值即可
    punct_count = sum(1 for c in s if c in '，。；：！？、""\'\'（）【】《》')
    # 标点数量超过阈值时排除（包含编号的标题不受此限制）
    if re.match(r'^\d+\.\d+', s):
        pass  # 带编号的标题不受标点数量限制
    elif punct_count > 3:
        return True
    # 日期相关的排除（更全面的匹配）
    date_patterns = [
        r'^\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?',
        r'^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}',
        r'^\d{4}\s*年$',  # "2017年"或"2017 年"
        r'^\d{4}\s*年度$',
        r'^\d{4}\s*年\s*度$',
        r'^\d{4}\s*年\s*第',
    ]
    for p in date_patterns:
        if re.match(p, s):
            return True
    # 检查是否是单独的数字+简短词语（可能不是标题）
    # 例如"120 接口"、"2017 年"这种可能不是一级标题
    m = re.match(r'^(\d+)\s+(\S+)$', s)
    if m:
        num_part = m.group(1)
        word_part = m.group(2)
        # 如果数字超过3位（如"120"）且后面只有1-2个词语，可能不是标题
        if len(num_part) >= 3 and len(word_part) <= 6:
            return True
        # 如果数字是年份（4位数字），也很可能不是标题
        if len(num_part) == 4 and 1900 <= int(num_part) <= 2100:
            return True
    if re.search(r'(http|www\.|\.com|\.cn|@)', s):
        return True
    if re.search(r'[@#$%^&=]', s):
        return True
    m = re.match(r'^(\d+)[）\)]', s)
    if m:
        remaining = s[len(m.group(0)):].strip()
        if len(remaining) > 30:
            return True
    if re.search(r'\.{3,}\s*\d+\s*$', s):
        return True
    return False


def get_heading_level(text, template_type=None):
    """
    推断文本的标题级别（核心函数）
    返回：int 1-9 表示标题级别，None 表示不是标题
    推断优先级：
        0. 模板特化规则（最高优先级）
        1. 第X章 / 第X节 / 第X篇 / 第X部分
        2. 阿拉伯数字编号深度推断（1. →2，1.1→3，1.1.1→4）
        3. 中文数字 / 英文编号
        4. 附件 / 附录
    """
    s = text.strip()
    if not s:
        return None

    # 清理 HTML 标签（如 <span id="page-7-0"></span>），同时处理标签周围的空白
    s = re.sub(r'\s*<[^>]+>\s*', '', s).strip()
    # 清理 Markdown 加粗标记 **，避免影响识别
    s = re.sub(r'^\*\*', '', s)
    s = re.sub(r'\*\*$', '', s)
    if not s:
        return None

    if should_exclude_as_heading(s):
        return None

    # ─── 0. 模板特化规则（最高优先级）────────────────────
    if template_type == TEMPLATE_GOV:
        if re.match(r'^[一二三四五六七八九十百]+[、．]', s):
            return 1
        if re.match(r'^[（\(][一二三四五六七八九十百]+[）\)]', s):
            return 2
        if re.match(r'^\d+[、．\.]', s):
            return 3
        if re.match(r'^[（\(]\d+[）\)]', s):
            return 4

    if template_type == TEMPLATE_THESIS:
        if re.match(r'^第[一二三四五六七八九十百千万0-9]+章', s):
            return 1
        if re.match(r'^\d+\.\d+\s', s):
            return 2
        if re.match(r'^\d+\.\d+\.\d+\s', s):
            return 3
        if re.match(r'^\d+\.\d+\.\d+\.\d+\s', s):
            return 4

    if template_type == TEMPLATE_TECH:
        if re.match(r'^[一二三四五六七八九十]+[、．]', s):
            return 1
        # 匹配 "1 项目背景" 这种格式（数字后直接跟空格），作为一级标题
        # 但要严格判断：数字后面跟的内容长度足够才是标题，避免"120 接口"这种被误判
        m = re.match(r'^(\d+)\s+([^\d.].+)', s)
        if m and not re.match(r'^\d+\.\d+', s):
            num = m.group(1)
            rest = m.group(2).strip()
            # 严格条件：
            # 1. 数字不能太长（一般一级标题编号是1-2位数字）
            # 2. 后面的内容要足够长（一般标题超过3个汉字）
            if len(num) <= 2 and len(rest) >= 3:
                return 1
        if re.match(r'^[（\(]\d+[）\)]', s):
            return 3

    # ─── 1. 第X章 / 第X节 / 第X篇 / 第X部分 ─────────
    level1_patterns = [
        (1, re.compile(r'^第[一二三四五六七八九十百千万0-9]+[章篇部分]')),
        (1, re.compile(r'^(Abstract|Keywords?|Introduction|Conclusion|References?)$', re.I)),
        (1, re.compile(r'^(摘要|关键字?|关键词|引言|前言|结论|总结|参考文献|致谢|附录)$')),
    ]
    level2_patterns = [
        (2, re.compile(r'^第[一二三四五六七八九十百千万0-9]+节')),
        (2, re.compile(r'^(Section|Chapter)\s+\d+$', re.I)),
    ]
    for level, pattern in level1_patterns:
        if pattern.match(s):
            return level
    for level, pattern in level2_patterns:
        if pattern.match(s):
            return level

    # ─── 2. 阿拉伯数字编号深度推断 ─────────────────────
    # 支持点号后跟空格或直接跟中文（如 "3.3.2 综合运营分析" 或 "3.3.10绩效主题"）
    # 也支持末尾带点的格式（如 "2.2.2. 线上问诊系统" 或 "2.1. 掌上云医院"）
    # 还处理上游提取时产生的重复编号（如 "3.5 3.3.2 综合运营分析"）

    # 先处理末尾带点的格式：去掉末尾的点号再匹配
    s_normalized = re.sub(r'^\d+(\.\d+)+\.\s+', lambda m: m.group(0).replace('. ', ' '), s)

    # 匹配编号格式：数字 + (.数字)+ + 空格或非数字字符
    m = re.match(r'^(\d+)((\.\d+)+)(\s+|(?=[^\d.\s]))', s_normalized)
    if m:
        dot_count = m.group(2).count('.')
        level = dot_count + 1
        # 启发式：如果匹配的编号后面还有编号（如 "1.1.1 2.1 xxx"），
        # 使用后面那个编号的级别，因为上游提取可能把两个编号合并到了一行
        # 例如 "1.1.1 2.1 指导思想" 应该是二级标题（2.1）
        rest = s_normalized[m.end():]
        if rest:
            deeper = re.match(r'(\d+)((\.\d+)+)(\s+|(?=[^\d.\s]))', rest.lstrip())
            if deeper:
                deeper_dots = deeper.group(2).count('.')
                deeper_level = deeper_dots + 1
                # 使用后面编号的级别（更可能是正确的）
                level = deeper_level
        return min(level, 9)

    # ─── 3. 中文数字 / 英文编号 ─────────────────────────
    if re.match(r'^[一二三四五六七八九十百]+[、．]', s):
        return 1
    if re.match(r'^[（\(][一二三四五六七八九十百]+[）\)]', s):
        return 2
    # 数字+顿号/右括号/句号 作为一级标题编号（如 "3、概述"）
    # 但需排除多级编号（如 "3.3.2"），避免误判
    if re.match(r'^\d+[、）\)]', s):
        return 1
    if re.match(r'^[（\(]\d+[）\)]', s):
        return 2

    # ─── 4. 附件 / 附录 ─────────────────────────────────
    if re.match(r'^附件\s*\d*', s):
        return 1
    if re.match(r'^附录\s*[一二三四五六七八九十]?', s):
        return 1

    return None


def is_heading_pattern(text, template_type=None):
    return get_heading_level(text, template_type) is not None


def infer_heading_style(text, template_type=None):
    level = get_heading_level(text, template_type)
    if level:
        return f'Heading {level}'
    s = text.strip()
    if len(s) <= 30 and not should_exclude_as_heading(s, max_length=50):
        if template_type in (TEMPLATE_TECH, TEMPLATE_THESIS):
            return '文章标题'
    return 'paragraph'


def detect_heading_patterns(lines):
    """
    检测文档中的标题模式，确保全文标题层级一致
    返回字典包含检测到的模式
    
    核心思路：一级标题应该是一个简洁的章节标识，而不是一个冗长的句子。
    例如：
    - "第一章 项目概述" (简洁章节名) → 一级
    - "1.1 项目背景" (点号章节) → 二级
    - "9 对具有严重后果的..." (冗长句子) → 不是一级标题
    """
    patterns = {
        'has_chapter_pattern': False,  # 第X章/第X篇（一级标题）
        'has_section_pattern': False,  # 第X节（二级标题）
        'has_arabic_decimal': False,  # 阿拉伯数字点号（2.1, 2.1.1）
        'has_chinese_number': False,  # 中文数字序号（一、二、三、）
        'has_simple_digit_heading': False,  # 单一数字编号（1、2、3、）
        'primary_pattern': 'unknown',  # 主要模式
        'level1_format': None,  # 一级标题的格式：'chapter', 'chinese', 'arabic_decimal', 'simple'
    }

    chapter_re = re.compile(r'^第[一二三四五六七八九十百千万0-9]+[章篇部分]')
    section_re = re.compile(r'^第[一二三四五六七八九十百千万0-9]+节')
    # 判断一级标题的严格标准：内容不能太长，标点不能太多
    def is_likely_level1_heading(text):
        """判断是否像一级标题：简洁、标点少"""
        if not text:
            return False
        # 长度超过20字符的不太可能是一级标题
        if len(text) > 20:
            return False
        # 标点超过1个的不太可能是一级标题（中文标题允许1个顿号）
        punct_count = sum(1 for c in text if c in '，。；：！？、""\'\'（）【】《》')
        if punct_count > 1:
            return False
        return True

    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue

        # 先去掉 Markdown 标题标记 #
        s_clean = stripped
        if s_clean.startswith('#'):
            parts = s_clean.split(' ', 1)
            if len(parts) > 1:
                s_clean = parts[1]
        
        # 清理加粗标记
        s_clean = re.sub(r'^\*\*', '', s_clean)
        s_clean = re.sub(r'\*\*$', '', s_clean)
        
        # 清理 HTML 标签
        s = re.sub(r'\s*<[^>]+>\s*', '', s_clean).strip()
        if not s:
            continue

        # 检测"第X章"模式（一级标题）
        if chapter_re.match(s):
            patterns['has_chapter_pattern'] = True
            patterns['level1_format'] = 'chapter'

        # 检测"第X节"模式（二级标题）
        if section_re.match(s):
            patterns['has_section_pattern'] = True

        # 检测阿拉伯数字点号章节（2.1 或 2.1.1 格式）
        if re.match(r'^\d+\.\d+(\s|\.|\D)', s):
            patterns['has_arabic_decimal'] = True
        if re.match(r'^\d+\.\d+\.\d+(\s|\.|\D)', s):
            patterns['has_arabic_decimal'] = True

        # 检测中文数字序号（一、二、三、）
        if re.match(r'^[一二三四五六七八九十百]+[、．]', s):
            patterns['has_chinese_number'] = True
            if patterns['level1_format'] is None and is_likely_level1_heading(s):
                patterns['level1_format'] = 'chinese'

        # 检测单一数字编号（1、2、3、）- 需要进一步判断
        if re.match(r'^\d+[、.]\s', s) and not re.match(r'^\d+\.\d+', s):
            patterns['has_simple_digit_heading'] = True
            if patterns['level1_format'] is None and is_likely_level1_heading(s):
                patterns['level1_format'] = 'simple'

    # 确定主要使用的标题模式
    if patterns['has_chapter_pattern']:
        patterns['primary_pattern'] = 'chapter'  # 第X章模式
    elif patterns['has_arabic_decimal']:
        patterns['primary_pattern'] = 'arabic'   # 阿拉伯数字点号模式
    elif patterns['has_chinese_number']:
        patterns['primary_pattern'] = 'chinese'  # 中文数字序号模式
    elif patterns['has_simple_digit_heading']:
        patterns['primary_pattern'] = 'simple_digit'  # 单一数字编号模式

    return patterns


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


def get_heading_level_with_context(text, template_type=None, patterns=None):
    """
    结合上下文模式推断标题级别
    patterns: detect_heading_patterns 返回的模式信息
    
    核心思路：
    1. 一级标题应该是简洁的章节标识（≤20字符，≤1个标点）
    2. 但是要结合上下文：如果上一级标题已经是"1.5"（二级），那么"1."格式应该是三级
    3. 同一文档中，相同编号深度应该对应相同的标题级别
    """
    s = text.strip()
    if not s:
        return None

    # 清理 HTML 标签
    s = re.sub(r'\s*<[^>]+>\s*', '', s).strip()
    # 清理加粗标记
    s = re.sub(r'^\*\*', '', s)
    s = re.sub(r'\*\*$', '', s)
    if not s:
        return None

    if should_exclude_as_heading(s):
        return None

    # 一级标题的严格标准
    def is_likely_level1(text):
        """判断是否可能是简洁的一级标题"""
        if len(text) > 20:
            return False
        punct_count = sum(1 for c in text if c in '，。；：！？、""\'\'（）【】《》')
        if punct_count > 1:
            return False
        return True

    # 获取编号的深度（有几个点号）
    def get_number_depth(text):
        """获取编号的深度，例如：'1.' -> 1, '1.1' -> 2, '1.1.1' -> 3"""
        m = re.match(r'^(\d+)((\.\d+)*)', text)
        if m:
            dot_part = m.group(2)
            if dot_part:
                return dot_part.count('.') + 1
            else:
                return 1
        return 0

    # 获取标题的编号部分
    def get_heading_number(text):
        """获取标题的编号部分，例如'1. 卫生行政机构' -> '1.' """
        m = re.match(r'^(\d+[.:：]\s*)', text)
        if m:
            return m.group(1).strip()
        return None

    # 如果检测到文档使用"第X章"模式作为一级标题
    if patterns and patterns.get('primary_pattern') == 'chapter':
        # 第X章 本身是1级标题
        if re.match(r'^第[一二三四五六七八九十百千万0-9]+[章篇部分]', s):
            return 1
        # 1.X.Y 格式（阿拉伯数字点号）- 根据点号数量判断级别
        if re.match(r'^\d+\.\d+', s):
            depth = get_number_depth(s)
            if depth == 2:
                return 2  # 1.1 → 2级
            if depth == 3:
                return 3  # 1.1.1 → 3级
            if depth >= 4:
                return 4  # 1.1.1.1 → 4级
        # 1. 格式（单独数字加句号）
        # 关键：不能仅根据内容是否简洁来判断，而要根据上下文
        # 如果是"第X章"模式，那么"1."格式应该是三级（因为"1.5"已经是二级了）
        heading_num = get_heading_number(s)
        if heading_num:
            # 尝试匹配类似的编号
            num_base = re.match(r'^(\d+)', heading_num).group(1)
            # 在 chapter 模式下，单独数字（如"1."）应该是三级标题
            # 因为 "1.5" 已经是二级了，"1." 不应该和 "1.5" 同级
            return 3
        # 中文数字序号应该降一级（对应第X节）
        if re.match(r'^[一二三四五六七八九十百]+[、．]', s):
            return 2  # 一、→2级
        # 中文数字括号格式应该再降一级
        if re.match(r'^[（\(][一二三四五六七八九十百]+[）\)]', s):
            return 3
        # 阿拉伯数字顿号格式（1、）应该再降一级
        if re.match(r'^\d+[、）\)]', s):
            return 3

    # 如果检测到文档使用阿拉伯数字点号模式作为主要模式
    if patterns and patterns.get('primary_pattern') == 'arabic':
        # 2.1 格式（两级点号）→ 2级标题
        if re.match(r'^\d+\.\d+\s+\S', s) and not re.match(r'^\d+\.\d+\.\d+', s):
            return 2
        # 2.1.1 格式（三级点号）→ 3级标题
        if re.match(r'^\d+\.\d+\.\d+', s):
            # 根据深度判断
            depth = get_number_depth(s)
            if depth == 3:
                return 3  # 1.1.1 → 3级
            if depth >= 4:
                return 4  # 1.1.1.1 → 4级
        # 阿拉伯数字顿号格式（1、）→ 应该降为2级
        if re.match(r'^\d+[、）\)]', s):
            return 2
        # 1. 格式（单独数字加句号）→ 需要严格判断
        if re.match(r'^\d+\.\s', s):
            if is_likely_level1(s):
                return 2
            else:
                return 3

    # 如果检测到文档使用中文数字序号模式作为主要模式
    if patterns and patterns.get('primary_pattern') == 'chinese':
        # 中文数字序号保持为1级
        if re.match(r'^[一二三四五六七八九十百]+[、．]', s):
            return 1
        # 中文数字括号格式 → 2级
        if re.match(r'^[（\(][一二三四五六七八九十百]+[）\)]', s):
            return 2
        # 阿拉伯数字顿号格式（1、）→ 应该降为2级
        if re.match(r'^\d+[、）\)]', s):
            return 2
        # 1. 格式（单独数字加句号） → 2级
        if re.match(r'^\d+\.\s', s):
            if is_likely_level1(s):
                return 2
            else:
                return 3

    # 如果检测到文档使用单一数字编号模式
    if patterns and patterns.get('primary_pattern') == 'simple_digit':
        # 1. 格式（单独数字加句号）
        if re.match(r'^\d+\.\s', s):
            if is_likely_level1(s):
                return 1
            else:
                return 3
        # 1、格式（单独数字加顿号）
        if re.match(r'^\d+[、）\)]', s):
            return 2

    # 否则使用标准的标题推断逻辑
    return get_heading_level(text, template_type)


def clean_and_infer_markdown(markdown_text, template_type=None, is_pdf=False):
    lines = markdown_text.split('\n')

    # 先检测文档的标题模式
    detected_patterns = detect_heading_patterns(lines)

    # 清理 Markdown 图片引用标记，避免影响识别
    lines_clean = []
    for line in lines:
        lines_clean.append(line)
    lines = lines_clean

    result = []
    heading_re = re.compile(r'^(#+)(\s+.+)$')

    for line in lines:
        # 先处理已有的标题
        m = heading_re.match(line)
        if m:
            original_level = len(m.group(1))
            text = m.group(2).strip()
            # 只清洗内容（不修改hashes）
            cleaned_text = text
            # 处理清理文本中的多余空格
            chinese_punc_list = ['，', '。', '！', '！', '？', '？', '、', '；', '：', '"', '"', "'", "'", '（', '）', '【', '】', '《', '》']
            # 处理多余空格
            cleaned_text = re.sub(r'\s+', ' ', cleaned_text)
            # 处理中文标点前后
            for punc in chinese_punc_list:
                cleaned_text = cleaned_text.replace(' ' + punc, punc)
                cleaned_text = cleaned_text.replace(punc + ' ', punc)
            # 清理中文汉字之间的空格
            cleaned_text = re.sub(r'([\u4e00-\u9fff])\s+([\u4e00-\u9fff])', r'\1\2', cleaned_text)
            cleaned_text = cleaned_text.strip()
            
            # 推断标题级别（用清洗后的文本推断
            inferred = get_heading_level_with_context(cleaned_text, template_type, detected_patterns)

            # 应用推断的级别
            if inferred:
                result.append('#' * inferred + ' ' + cleaned_text)
            else:
                # 如果没有推断结果，保持原样
                result.append('#' * original_level + ' ' + cleaned_text)
        else:
            # 非标题行，尝试推断是否是标题（仅 PDF 模式）
            if is_pdf:
                s = line.strip()
                if s and not s.startswith(('|', '>', '-', '*', '`')) and not s.startswith('!['):
                    inferred = get_heading_level_with_context(s, template_type, detected_patterns)
                    if inferred and len(s) <= 50:
                        # 同样先清洗内容
                        cleaned_s = s
                        # 同样处理文本中的空格
                        cleaned_s = re.sub(r'\s+', ' ', cleaned_s)
                        chinese_punc_list = ['，', '。', '！', '？', '、', '；', '：', '"', '"', "'", "'", '（', '）', '【', '】', '《', '》']
                        for punc in chinese_punc_list:
                            cleaned_s = cleaned_s.replace(' ' + punc, punc)
                            cleaned_s = cleaned_s.replace(punc + ' ', punc)
                        cleaned_s = re.sub(r'([\u4e00-\u9fff])\s+([\u4e00-\u9fff])', r'\1\2', cleaned_s)
                        cleaned_s = cleaned_s.strip()
                        
                        result.append('#' * inferred + ' ' + cleaned_s)
                        continue
            result.append(line)

    return '\n'.join(result)


def correct_docx_headings(markdown_text, template_type=None):
    return clean_and_infer_markdown(markdown_text, template_type, is_pdf=False)
