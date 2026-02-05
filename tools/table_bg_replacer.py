"""
表格背景色替换工具
策略: 全表扫描所有单元格，识别并替换指定的背景色和字体颜色
"""
from docx import Document
from docx.oxml.ns import qn


def replace_table_cell_style(doc_path, old_bg_hex_list, new_bg_hex, old_font_hex=None, new_font_hex=None, debug=False):
    """
    替换表格中所有匹配背景色的单元格
    不限于第一行，扫描所有行的所有单元格
    
    Args:
        doc_path: 文档路径
        old_bg_hex_list: 旧背景色的 HEX 值列表（如 ["164f90", "1f497d"]）
        new_bg_hex: 新背景色的 HEX 值（如 "ffffff"）
        old_font_hex: 旧字体颜色的 HEX 值（可选，如 "ffffff"）
        new_font_hex: 新字体颜色的 HEX 值（可选，如 "000000"）
        debug: 是否打印调试信息
    
    Returns:
        total_count: 替换总次数（背景色 + 字体色）
    """
    doc = Document(doc_path)
    bg_count = 0
    font_count = 0
    
    old_bg_lower_list = [c.lower() for c in old_bg_hex_list]
    old_font_lower = old_font_hex.lower() if old_font_hex else None
    
    for table in doc.tables:
        # 扫描所有行（不只是第一行）
        for row in table.rows:
            for cell in row.cells:
                # 1. 检查并替换背景色
                has_target_bg = False
                tc = cell._tc
                tcPr = tc.find(qn('w:tcPr'))
                if tcPr is not None:
                    shd = tcPr.find(qn('w:shd'))
                    if shd is not None:
                        fill = shd.get(qn('w:fill')) or shd.get('fill')
                        if fill and fill.lower() in old_bg_lower_list:
                            has_target_bg = True
                            # 替换背景色
                            if shd.get(qn('w:fill')) is not None:
                                shd.set(qn('w:fill'), new_bg_hex.upper())
                            else:
                                shd.set('fill', new_bg_hex.upper())
                            bg_count += 1
                
                # 2. 只有背景色匹配时，才替换字体颜色（如果指定了字体颜色替换）
                if has_target_bg and old_font_lower and new_font_hex:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            rPr = run._element.find(qn('w:rPr'))
                            if rPr is not None:
                                color_elem = rPr.find(qn('w:color'))
                                if color_elem is not None:
                                    val = color_elem.get(qn('w:val')) or color_elem.get('val')
                                    if val and val.lower() == old_font_lower:
                                        # 设置新颜色
                                        if color_elem.get(qn('w:val')) is not None:
                                            color_elem.set(qn('w:val'), new_font_hex.upper())
                                        else:
                                            color_elem.set('val', new_font_hex.upper())
                                        
                                        # 移除 themeColor 属性
                                        if color_elem.get(qn('w:themeColor')) is not None:
                                            del color_elem.attrib[qn('w:themeColor')]
                                        if color_elem.get('themeColor') is not None:
                                            del color_elem.attrib['themeColor']
                                        
                                        font_count += 1
    
    if debug:
        if bg_count > 0:
            print(f"   🎨 背景色: {bg_count} 处")
        if font_count > 0:
            print(f"   ✏️ 字体色: {font_count} 处")
    
    if bg_count > 0 or font_count > 0:
        doc.save(doc_path)
    
    return bg_count + font_count
