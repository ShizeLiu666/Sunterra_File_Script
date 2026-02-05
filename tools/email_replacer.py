"""
邮箱地址替换工具
任务: 
  - medicals@simpec.com.au → medicals@sunterra.com.au
  - hr@simpec.com.au → hr@sunterra.com.au
策略: 遍历所有文本内容，直接替换，保持格式
"""
from docx import Document


def replace_text_in_paragraph_safe(paragraph, old_text, new_text):
    """安全地在段落中替换文本，保持格式"""
    count = 0
    
    # 方法1: 在 runs 中替换
    for run in paragraph.runs:
        if old_text in run.text:
            original_count = run.text.count(old_text)
            run.text = run.text.replace(old_text, new_text)
            count += original_count
    
    # 方法2: 检查 XML 中是否还有残留
    p_element = paragraph._p
    for t_elem in p_element.iter():
        tag_name = t_elem.tag.split('}')[-1] if '}' in t_elem.tag else t_elem.tag
        if tag_name == 't':
            if t_elem.text and old_text in t_elem.text:
                original_count = t_elem.text.count(old_text)
                t_elem.text = t_elem.text.replace(old_text, new_text)
                count += original_count
        if tag_name == 'instrText':
            if t_elem.text and old_text in t_elem.text:
                original_count = t_elem.text.count(old_text)
                t_elem.text = t_elem.text.replace(old_text, new_text)
                count += original_count
    
    return count


def replace_text_in_table(table, old_text, new_text):
    """在表格中替换文本"""
    count = 0
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                count += replace_text_in_paragraph_safe(paragraph, old_text, new_text)
            for nested_table in cell.tables:
                count += replace_text_in_table(nested_table, old_text, new_text)
    return count


def replace_emails_in_document(doc_path, email_replacements, debug=False):
    """
    在整个文档中替换邮箱地址
    
    Args:
        doc_path: 文档路径
        email_replacements: 邮箱替换规则列表 [(old_email, new_email), ...]
        debug: 是否打印调试信息
    
    Returns:
        (total_count, email_counts): 总替换数和每个邮箱的详细替换数
    """
    doc = Document(doc_path)
    total_count = 0
    email_counts = {}  # 记录每个邮箱的替换数量
    
    for old_email, new_email in email_replacements:
        email_count = 0
        
        # 1. 正文
        for paragraph in doc.paragraphs:
            email_count += replace_text_in_paragraph_safe(paragraph, old_email, new_email)
        
        # 2. 表格
        for table in doc.tables:
            email_count += replace_text_in_table(table, old_email, new_email)
        
        # 3. 页眉页脚
        for section in doc.sections:
            if section.header:
                for paragraph in section.header.paragraphs:
                    email_count += replace_text_in_paragraph_safe(paragraph, old_email, new_email)
                for table in section.header.tables:
                    email_count += replace_text_in_table(table, old_email, new_email)
            
            if section.footer:
                for paragraph in section.footer.paragraphs:
                    email_count += replace_text_in_paragraph_safe(paragraph, old_email, new_email)
                for table in section.footer.tables:
                    email_count += replace_text_in_table(table, old_email, new_email)
            
            try:
                if section.different_first_page_header_footer:
                    if section.first_page_header:
                        for paragraph in section.first_page_header.paragraphs:
                            email_count += replace_text_in_paragraph_safe(paragraph, old_email, new_email)
                    if section.first_page_footer:
                        for paragraph in section.first_page_footer.paragraphs:
                            email_count += replace_text_in_paragraph_safe(paragraph, old_email, new_email)
            except:
                pass
        
        if email_count > 0:
            email_counts[old_email] = email_count
            total_count += email_count
    
    # 保存
    if total_count > 0:
        doc.save(doc_path)
    
    return total_count, email_counts
