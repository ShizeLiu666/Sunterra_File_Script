"""
标题映射工具
根据文档标准结构定义标题级别
"""

# 标准标题结构（基于目录）
STANDARD_HEADINGS = {
    # H1 标题（章节级）
    'introduction': 1,
    'reference documents': 1,
    'reference': 1,
    'responsibility and authority': 1,
    'responsibility': 1,
    'procedure': 1,
    'legislative updates': 1,
    'compliance with legal and other requirements': 1,
    'compliance': 1,
    'communication and consultation': 1,
    'evaluation of compliance': 1,
    'evaluation': 1,
    
    # H2 标题（小节级）
    'legislation, regulation and standards': 2,
    'legislation': 2,
    'sunterra management system documents': 2,
    'management system documents': 2,
    'corporate hseq manager': 2,
    'corporate': 2,
    'managers and supervisors': 2,
    'managers': 2,
    'supervisors': 2,
    'workers': 2,
    'legislative update and australian standards subscription service': 2,
    'legislative update': 2,
    'breaches': 2,
}


def get_heading_level_by_title(text):
    """
    根据标题文本内容判断级别
    
    Returns:
        int: 标题级别（1, 2, 3），0表示不是标题
    """
    if not text:
        return 0
    
    text_clean = text.strip().lower()
    
    # 移除括号内容
    import re
    text_clean = re.sub(r'\([^)]*\)', '', text_clean).strip()
    
    # 精确匹配
    if text_clean in STANDARD_HEADINGS:
        return STANDARD_HEADINGS[text_clean]
    
    # 模糊匹配（包含关键词）
    for keyword, level in STANDARD_HEADINGS.items():
        if keyword in text_clean or text_clean in keyword:
            # 检查长度差异，避免误匹配
            if abs(len(keyword) - len(text_clean)) < 20:
                return level
    
    return 0
