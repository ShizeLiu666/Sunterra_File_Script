"""
空白页移除工具
策略: 
1. 移除会导致空白页的 pageBreakBefore 属性
2. 移除空段落中的显式分页符（当前一个元素也是空段落时）
"""
from docx import Document
from docx.oxml.ns import qn


def element_has_content(elem):
    """判断元素是否有可见内容"""
    tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
    
    if tag == 'tbl':
        return True
    
    if tag == 'p':
        text = ''
        for t in elem.iter():
            t_tag = t.tag.split('}')[-1] if '}' in t.tag else t.tag
            if t_tag == 't' and t.text:
                text += t.text
        if text.strip():
            return True
        
        for child in elem.iter():
            child_tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if child_tag in ('drawing', 'pict'):
                return True
    
    return False


def remove_page_break_before(elem):
    """移除段落的 pageBreakBefore 属性"""
    removed = 0
    for child in list(elem.iter()):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'pageBreakBefore':
            parent = child.getparent()
            if parent is not None:
                parent.remove(child)
                removed += 1
    return removed


def remove_explicit_page_break(elem):
    """移除段落中的显式分页符"""
    removed = 0
    for br in list(elem.iter()):
        tag = br.tag.split('}')[-1] if '}' in br.tag else br.tag
        if tag == 'br':
            br_type = br.get(qn('w:type'))
            if br_type == 'page':
                parent = br.getparent()
                if parent is not None:
                    parent.remove(br)
                    removed += 1
    return removed


def is_empty_paragraph(elem):
    """判断段落是否为空"""
    tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
    if tag != 'p':
        return False
    
    text = ''
    for t in elem.iter():
        t_tag = t.tag.split('}')[-1] if '}' in t.tag else t.tag
        if t_tag == 't' and t.text:
            text += t.text
    
    if text.strip():
        return False
    
    for child in elem.iter():
        child_tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if child_tag in ('drawing', 'pict'):
            return False
    
    return True


def has_explicit_page_break(elem):
    """检查段落是否有显式分页符"""
    for br in elem.iter():
        tag = br.tag.split('}')[-1] if '}' in br.tag else br.tag
        if tag == 'br':
            br_type = br.get(qn('w:type'))
            if br_type == 'page':
                return True
    return False


def remove_blank_pages(doc_path, debug=False):
    """
    移除文档中的空白页
    
    策略:
    1. 移除 pageBreakBefore 当它会导致空白页时
    2. 移除空段落中的显式分页符（当前一个元素也是空段落时）
    
    Args:
        doc_path: 文档路径
        debug: 是否打印调试信息
    
    Returns:
        int: 移除的分页符数量
    """
    doc = Document(doc_path)
    body = doc.element.body
    children = list(body)
    
    removed_count = 0
    current_page_has_content = False
    
    for i, elem in enumerate(children):
        tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        elem_xml = elem.xml if hasattr(elem, 'xml') else ''
        
        # 1. 处理 pageBreakBefore
        if tag == 'p' and 'pageBreakBefore' in elem_xml:
            if not current_page_has_content:
                removed = remove_page_break_before(elem)
                removed_count += removed
                if debug and removed > 0:
                    print(f"   🗑️ [{i}] 移除 pageBreakBefore")
            else:
                current_page_has_content = False
        
        # 2. 处理空段落中的显式分页符
        # 新策略：如果当前是空段落+分页符，且前一个元素也是空段落，则移除
        if tag == 'p' and has_explicit_page_break(elem) and is_empty_paragraph(elem):
            prev_is_empty = False
            if i > 0:
                prev_elem = children[i - 1]
                prev_tag = prev_elem.tag.split('}')[-1] if '}' in prev_elem.tag else prev_elem.tag
                if prev_tag == 'p' and not element_has_content(prev_elem):
                    prev_is_empty = True
            
            if prev_is_empty:
                removed = remove_explicit_page_break(elem)
                removed_count += removed
                if debug and removed > 0:
                    print(f"   🗑️ [{i}] 移除空段落分页符（前一段也是空的）")
            else:
                # 正常分页，重置页面状态
                current_page_has_content = False
        
        # 更新当前页是否有内容
        if element_has_content(elem):
            current_page_has_content = True
        
        # 如果有显式 page break 且未被移除，则进入新页
        if tag == 'p' and has_explicit_page_break(elem):
            current_page_has_content = False
    
    # 保存
    if removed_count > 0:
        doc.save(doc_path)
    
    return removed_count


def has_page_break_before(paragraph):
    """检查段落是否有 pageBreakBefore 属性"""
    if hasattr(paragraph, '_element'):
        elem = paragraph._element
    else:
        elem = paragraph
    
    elem_xml = elem.xml if hasattr(elem, 'xml') else ''
    return 'pageBreakBefore' in elem_xml
