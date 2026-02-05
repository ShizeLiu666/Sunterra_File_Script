"""
页眉间距调整工具
调整页眉与正文内容之间的距离
"""
from docx import Document
from docx.shared import Pt, Cm, Inches


def adjust_header_content_spacing(doc_path, space_after_pt=12, debug=False):
    """
    调整页眉内容的下间距（让页眉和正文之间有更多空间）
    
    Args:
        doc_path: 文档路径
        space_after_pt: 页眉最后一个段落的下间距（pt）
        debug: 调试模式
        
    Returns:
        dict: 统计信息
    """
    doc = Document(doc_path)
    
    stats = {
        'headers_updated': 0,
    }
    
    for i, section in enumerate(doc.sections):
        header = section.header
        if header and header.paragraphs:
            # 给页眉的最后一个段落添加下间距
            last_para = header.paragraphs[-1]
            old_space = last_para.paragraph_format.space_after
            old_space_pt = old_space.pt if old_space else 0
            
            last_para.paragraph_format.space_after = Pt(space_after_pt)
            stats['headers_updated'] += 1
            
            if debug:
                print(f"   节 {i} 页眉: 下间距 {old_space_pt:.1f}pt -> {space_after_pt}pt")
    
    # 保存
    doc.save(doc_path)
    
    return stats


def adjust_header_spacing(doc_path, top_margin_cm=3.0, header_distance_cm=1.25, debug=False):
    """
    调整页眉与正文内容之间的距离
    
    Args:
        doc_path: 文档路径
        top_margin_cm: 上边距（cm），增加此值会增加页眉下方的空间
        header_distance_cm: 页眉距离（cm），页眉到页面顶部的距离
        debug: 调试模式
        
    Returns:
        dict: 统计信息
    """
    doc = Document(doc_path)
    
    stats = {
        'sections_updated': 0,
        'old_top_margin': 0,
        'new_top_margin': top_margin_cm,
    }
    
    for i, section in enumerate(doc.sections):
        old_top = section.top_margin.cm
        old_header = section.header_distance.cm
        
        if i == 0:
            stats['old_top_margin'] = old_top
        
        # 设置新的边距
        section.top_margin = Cm(top_margin_cm)
        section.header_distance = Cm(header_distance_cm)
        
        stats['sections_updated'] += 1
        
        if debug:
            print(f"   节 {i}: 上边距 {old_top:.2f}cm -> {top_margin_cm:.2f}cm, "
                  f"页眉距离 {old_header:.2f}cm -> {header_distance_cm:.2f}cm")
    
    # 保存
    doc.save(doc_path)
    
    return stats


def get_current_spacing(doc_path):
    """
    获取当前页面间距设置
    
    Args:
        doc_path: 文档路径
        
    Returns:
        dict: 当前设置
    """
    doc = Document(doc_path)
    
    settings = []
    for i, section in enumerate(doc.sections):
        settings.append({
            'section': i,
            'top_margin_cm': section.top_margin.cm,
            'bottom_margin_cm': section.bottom_margin.cm,
            'header_distance_cm': section.header_distance.cm,
            'footer_distance_cm': section.footer_distance.cm,
        })
    
    return settings
