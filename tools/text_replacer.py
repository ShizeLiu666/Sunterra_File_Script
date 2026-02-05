"""
文本替换工具 - SIMPEC → SUNTERRA
策略: 遍历文档所有文本内容，使用正则表达式词边界匹配，不改变格式
"""
import re
from docx import Document


# 正则模式：匹配 SIMPEC（词边界 + 大小写不敏感）
# \b 确保匹配完整单词，可以正确处理 "SIMPEC." "SIMPEC," "SIMPEC's" 等
SIMPEC_PATTERN = re.compile(r'\bSIMPEC\b', re.IGNORECASE)


def replace_text_with_pattern(text, old_text, new_text):
    """
    使用正则表达式替换文本
    
    Args:
        text: 原始文本
        old_text: 旧文本（如 "SIMPEC"）
        new_text: 新文本（如 "SUNTERRA"）
    
    Returns:
        (替换后的文本, 替换次数)
    """
    if not text:
        return text, 0
    
    # 如果是 SIMPEC，使用预编译的正则（词边界 + 大小写不敏感）
    if old_text.upper() == "SIMPEC":
        return SIMPEC_PATTERN.subn(new_text, text)
    
    # 其他情况，使用转义的精确匹配
    return re.subn(re.escape(old_text), new_text, text)


def replace_text_in_paragraph_safe(paragraph, old_text, new_text):
    """
    安全地在段落中替换文本
    
    策略:
    1. 先尝试在 runs 中替换（保持格式）- 使用正则表达式
    2. 如果段落 XML 中还有残留（域代码等），直接在 XML 中替换
    """
    count = 0
    
    # 方法1: 在 runs 中替换（使用正则）
    for run in paragraph.runs:
        if run.text:
            new_text_run, n = replace_text_with_pattern(run.text, old_text, new_text)
            if n > 0:
                run.text = new_text_run
                count += n
    
    # 方法2: 检查 XML 中是否还有残留（处理域代码等）
    p_element = paragraph._p
    
    # 查找所有 w:t 元素（文本元素）
    for t_elem in p_element.iter():
        tag_name = t_elem.tag.split('}')[-1] if '}' in t_elem.tag else t_elem.tag
        if tag_name == 't':
            if t_elem.text:
                new_text_elem, n = replace_text_with_pattern(t_elem.text, old_text, new_text)
                if n > 0:
                    t_elem.text = new_text_elem
                    count += n
    
    # 查找 w:instrText 元素（域指令文本，如目录中的引用）
    for instr_elem in p_element.iter():
        tag_name = instr_elem.tag.split('}')[-1] if '}' in instr_elem.tag else instr_elem.tag
        if tag_name == 'instrText':
            if instr_elem.text:
                new_text_elem, n = replace_text_with_pattern(instr_elem.text, old_text, new_text)
                if n > 0:
                    instr_elem.text = new_text_elem
                    count += n
    
    return count


def replace_text_in_table(table, old_text, new_text):
    """在表格中替换文本"""
    count = 0
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
            # 处理嵌套表格
            for nested_table in cell.tables:
                count += replace_text_in_table(nested_table, old_text, new_text)
    return count


def replace_text_in_document(doc_path, old_text, new_text, debug=False):
    """
    在整个文档中替换文本
    
    扫描范围:
    - 文档主体段落
    - 表格
    - 页眉
    - 页脚
    
    Args:
        doc_path: 文档路径
        old_text: 旧文本
        new_text: 新文本
        debug: 是否打印调试信息
    
    Returns:
        total_count: 替换总次数
    """
    doc = Document(doc_path)
    total_count = 0
    
    # 1. 文档主体段落
    body_count = 0
    for paragraph in doc.paragraphs:
        body_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
    if debug and body_count > 0:
        print(f"   📄 正文: {body_count} 处")
    total_count += body_count
    
    # 2. 表格
    table_count = 0
    for table in doc.tables:
        table_count += replace_text_in_table(table, old_text, new_text)
    if debug and table_count > 0:
        print(f"   📊 表格: {table_count} 处")
    total_count += table_count
    
    # 3. 页眉页脚
    header_footer_count = 0
    for section in doc.sections:
        # 页眉
        if section.header:
            for paragraph in section.header.paragraphs:
                header_footer_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
            for table in section.header.tables:
                header_footer_count += replace_text_in_table(table, old_text, new_text)
        
        # 页脚
        if section.footer:
            for paragraph in section.footer.paragraphs:
                header_footer_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
            for table in section.footer.tables:
                header_footer_count += replace_text_in_table(table, old_text, new_text)
        
        # 首页页眉页脚
        try:
            if section.different_first_page_header_footer:
                if section.first_page_header:
                    for paragraph in section.first_page_header.paragraphs:
                        header_footer_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
                    for table in section.first_page_header.tables:
                        header_footer_count += replace_text_in_table(table, old_text, new_text)
                if section.first_page_footer:
                    for paragraph in section.first_page_footer.paragraphs:
                        header_footer_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
                    for table in section.first_page_footer.tables:
                        header_footer_count += replace_text_in_table(table, old_text, new_text)
        except:
            pass
        
        # 奇偶页页眉页脚
        try:
            if doc.settings.odd_and_even_pages_header_footer:
                if section.even_page_header:
                    for paragraph in section.even_page_header.paragraphs:
                        header_footer_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
                if section.even_page_footer:
                    for paragraph in section.even_page_footer.paragraphs:
                        header_footer_count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
        except:
            pass
    
    if debug and header_footer_count > 0:
        print(f"   📑 页眉页脚: {header_footer_count} 处")
    total_count += header_footer_count
    
    # 保存
    if total_count > 0:
        doc.save(doc_path)
    
    return total_count
