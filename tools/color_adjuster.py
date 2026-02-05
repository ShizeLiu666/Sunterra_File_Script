"""
字体颜色调整工具 - #164f90 → 黑色
策略: 处理直接字体颜色和样式颜色，覆盖段落和表格
"""
from docx import Document
from docx.shared import RGBColor
from docx.oxml.ns import qn


def replace_color_in_styles(doc, old_hex, new_hex):
    """
    替换文档样式中的颜色
    
    Args:
        doc: Document 对象
        old_hex: 旧颜色的 HEX 值（如 "164f90"）
        new_hex: 新颜色的 HEX 值（如 "000000"）
    
    Returns:
        count: 替换次数
    """
    count = 0
    old_hex_lower = old_hex.lower()
    
    # 获取样式部分的 XML
    styles_element = doc.styles.element
    
    # 遍历所有 w:color 元素
    for color_elem in styles_element.iter(qn('w:color')):
        val = color_elem.get(qn('w:val')) or color_elem.get('val')
        if val and val.lower() == old_hex_lower:
            # 替换颜色
            if color_elem.get(qn('w:val')) is not None:
                color_elem.set(qn('w:val'), new_hex.upper())
            else:
                color_elem.set('val', new_hex.upper())
            count += 1
    
    return count


def replace_color_in_run(run, old_hex, new_color):
    """
    替换 run 中的字体颜色
    
    Args:
        run: Run 对象
        old_hex: 旧颜色的 HEX 值（如 "164f90"）
        new_color: 新颜色的 RGBColor 对象
    
    Returns:
        bool: 是否替换成功
    """
    try:
        if run.font.color and run.font.color.rgb:
            if str(run.font.color.rgb).lower() == old_hex.lower():
                run.font.color.rgb = new_color
                return True
        
        # 检查 XML
        rPr = run._element.find(qn('w:rPr'))
        if rPr is not None:
            color_elem = rPr.find(qn('w:color'))
            if color_elem is not None:
                val = color_elem.get(qn('w:val')) or color_elem.get('val')
                if val and val.lower() == old_hex.lower():
                    run.font.color.rgb = new_color
                    return True
    except:
        pass
    return False


def replace_color_in_paragraph(paragraph, old_hex, new_color):
    """
    替换段落中的字体颜色
    
    Args:
        paragraph: Paragraph 对象
        old_hex: 旧颜色的 HEX 值
        new_color: 新颜色的 RGBColor 对象
    
    Returns:
        count: 替换次数
    """
    count = 0
    for run in paragraph.runs:
        if replace_color_in_run(run, old_hex, new_color):
            count += 1
    return count


def replace_color_in_table(table, old_hex, new_color):
    """
    替换表格中的字体颜色
    
    Args:
        table: Table 对象
        old_hex: 旧颜色的 HEX 值
        new_color: 新颜色的 RGBColor 对象
    
    Returns:
        count: 替换次数
    """
    count = 0
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                count += replace_color_in_paragraph(paragraph, old_hex, new_color)
            # 处理嵌套表格
            for nested_table in cell.tables:
                count += replace_color_in_table(nested_table, old_hex, new_color)
    return count


def replace_color_in_document(doc_path, old_hex="164f90", new_hex="000000", debug=False):
    """
    替换整个文档中的字体颜色（包括样式）
    
    扫描范围:
    - 文档样式
    - 文档主体段落
    - 表格
    - 页眉
    - 页脚
    
    Args:
        doc_path: 文档路径
        old_hex: 旧颜色的 HEX 值（默认 "164f90" - 深蓝色）
        new_hex: 新颜色的 HEX 值（默认 "000000" - 黑色）
        debug: 是否打印调试信息
    
    Returns:
        total_count: 替换总次数
    """
    doc = Document(doc_path)
    total_count = 0
    
    # 转换 HEX 为 RGBColor
    new_r = int(new_hex[0:2], 16)
    new_g = int(new_hex[2:4], 16)
    new_b = int(new_hex[4:6], 16)
    new_color = RGBColor(new_r, new_g, new_b)
    
    # 0. 首先替换样式中的颜色
    if debug:
        print("   🔍 检查样式...")
    style_count = replace_color_in_styles(doc, old_hex, new_hex)
    if debug and style_count > 0:
        print(f"   🎨 样式: {style_count} 处")
    total_count += style_count
    
    # 1. 正文
    body_count = 0
    for paragraph in doc.paragraphs:
        body_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
    if debug and body_count > 0:
        print(f"   📄 正文: {body_count} 处")
    total_count += body_count
    
    # 2. 表格
    table_count = 0
    for table in doc.tables:
        table_count += replace_color_in_table(table, old_hex, new_color)
    if debug and table_count > 0:
        print(f"   📊 表格: {table_count} 处")
    total_count += table_count
    
    # 3. 页眉页脚
    hf_count = 0
    for section in doc.sections:
        # 页眉
        if section.header:
            for paragraph in section.header.paragraphs:
                hf_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
            for table in section.header.tables:
                hf_count += replace_color_in_table(table, old_hex, new_color)
        
        # 页脚
        if section.footer:
            for paragraph in section.footer.paragraphs:
                hf_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
            for table in section.footer.tables:
                hf_count += replace_color_in_table(table, old_hex, new_color)
        
        # 首页页眉页脚
        try:
            if section.different_first_page_header_footer:
                if section.first_page_header:
                    for paragraph in section.first_page_header.paragraphs:
                        hf_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
                    for table in section.first_page_header.tables:
                        hf_count += replace_color_in_table(table, old_hex, new_color)
                if section.first_page_footer:
                    for paragraph in section.first_page_footer.paragraphs:
                        hf_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
                    for table in section.first_page_footer.tables:
                        hf_count += replace_color_in_table(table, old_hex, new_color)
        except:
            pass
        
        # 奇偶页页眉页脚
        try:
            if doc.settings.odd_and_even_pages_header_footer:
                if section.even_page_header:
                    for paragraph in section.even_page_header.paragraphs:
                        hf_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
                if section.even_page_footer:
                    for paragraph in section.even_page_footer.paragraphs:
                        hf_count += replace_color_in_paragraph(paragraph, old_hex, new_color)
        except:
            pass
    
    if debug and hf_count > 0:
        print(f"   📑 页眉页脚: {hf_count} 处")
    total_count += hf_count
    
    # 保存
    if total_count > 0:
        doc.save(doc_path)
    
    return total_count
