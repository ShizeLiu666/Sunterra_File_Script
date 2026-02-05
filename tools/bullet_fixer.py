"""
Bullet 缩进修复工具
按照企业文档标准设置 bullet 缩进和颜色

标准设置：
- 1.0 Bullet Level 1: bullet@1.0cm, text@1.63cm (hanging=0.63cm)
- 1.0 Bullet Level 2 (嵌套): bullet@1.63cm, text@2.26cm
- 1.1 Bullet (H2下): bullet@2.54cm, text@3.17cm
"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml.ns import qn


# 标准黑色
BLACK = RGBColor(0, 0, 0)


def fix_bullet_indents(doc_path, debug=False):
    """
    修复文档中所有 bullet 的缩进和颜色
    
    Args:
        doc_path: 文档路径
        debug: 调试模式
        
    Returns:
        dict: 统计信息
    """
    doc = Document(doc_path)
    
    stats = {
        'L1_bullets': 0,
        'L2_nested': 0,
        'L2_under_H2': 0,
        'color_fixes': 0,
    }
    
    for idx, para in enumerate(doc.paragraphs):
        style_name = para.style.name if para.style else ""
        pf = para.paragraph_format
        
        if '1.0 Bullet' in style_name:
            # 检查是否有 numPr (嵌套的 Level 2)
            pPr = para._p.pPr
            numPr = pPr.numPr if pPr is not None else None
            
            is_nested_L2 = False
            if numPr is not None:
                ilvl_elem = numPr.find(qn('w:ilvl'))
                if ilvl_elem is not None:
                    ilvl = int(ilvl_elem.get(qn('w:val')))
                    if ilvl >= 1:
                        is_nested_L2 = True
            
            if is_nested_L2:
                # Level 2 嵌套 bullet
                pf.left_indent = Cm(2.26)
                pf.first_line_indent = Cm(-0.63)
                stats['L2_nested'] += 1
                if debug:
                    text = para.text.strip()[:35]
                    print(f"   #{idx} [L2嵌套] left=2.26cm | {text}")
            else:
                # Level 1 bullet
                pf.left_indent = Cm(1.63)
                pf.first_line_indent = Cm(-0.63)
                stats['L1_bullets'] += 1
                if debug:
                    text = para.text.strip()[:35]
                    print(f"   #{idx} [L1]    left=1.63cm | {text}")
            
            # 确保字体颜色是黑色
            for run in para.runs:
                if run.font.color.rgb != BLACK:
                    run.font.color.rgb = BLACK
                    stats['color_fixes'] += 1
        
        elif '1.1 Bullet' in style_name:
            # Level 2 under H2 (Subheading)
            pf.left_indent = Cm(3.17)
            pf.first_line_indent = Cm(-0.63)
            stats['L2_under_H2'] += 1
            
            # 确保字体颜色是黑色
            for run in para.runs:
                if run.font.color.rgb != BLACK:
                    run.font.color.rgb = BLACK
                    stats['color_fixes'] += 1
            
            if debug:
                text = para.text.strip()[:35]
                print(f"   #{idx} [L2 H2] left=3.17cm | {text}")
    
    # 保存
    total = stats['L1_bullets'] + stats['L2_nested'] + stats['L2_under_H2']
    if total > 0:
        doc.save(doc_path)
    
    return stats


def analyze_bullets(doc_path):
    """
    分析文档中的 bullet 结构
    """
    doc = Document(doc_path)
    
    print(f"Bullet 分析: {doc_path}")
    print("="*80)
    
    for idx, para in enumerate(doc.paragraphs):
        style_name = para.style.name if para.style else ""
        
        if 'Bullet' not in style_name:
            continue
        
        text = para.text.strip()[:50]
        pf = para.paragraph_format
        
        left = pf.left_indent.cm if pf.left_indent else 0
        first = pf.first_line_indent.cm if pf.first_line_indent else 0
        hanging = -first if first < 0 else 0
        
        # 检查嵌套
        pPr = para._p.pPr
        numPr = pPr.numPr if pPr is not None else None
        nested = ""
        if numPr is not None:
            ilvl_elem = numPr.find(qn('w:ilvl'))
            if ilvl_elem is not None:
                ilvl = int(ilvl_elem.get(qn('w:val')))
                if ilvl >= 1:
                    nested = " [嵌套L2]"
        
        print(f"#{idx:3d} [{style_name:15s}]{nested} left={left:.2f}cm | {text}")
