"""
格式标准化工具
策略：保留原始文档样式（1.0 Heading, 1.1 Subheading, 1.1 Bullet等）
只修复明显的格式问题，不改变样式结构
"""
import re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def is_toc_paragraph(para):
    """判断是否是目录段落"""
    if para.style and para.style.name:
        style_name = para.style.name.lower()
        toc_keywords = ["toc", "contents", "table of contents"]
        if any(k in style_name for k in toc_keywords):
            return True
    
    pf = para.paragraph_format
    if pf.tab_stops and len(pf.tab_stops) > 0:
        text = para.text
        if '\t' in text and any(char.isdigit() for char in text):
            return True
    
    return False


def is_cover_page_paragraph(idx, cover_end):
    """判断是否是封面页段落"""
    return idx < cover_end


def detect_cover_page_end(doc):
    """检测封面页结束位置"""
    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip().lower()
        # 通常 Contents 或 Introduction 标志正文开始
        if 'contents' in text or 'introduction' in text:
            return idx
        
        if para.paragraph_format.page_break_before:
            return idx
        
        for run in para.runs:
            if '\f' in run.text or '\x0c' in run.text:
                return idx
    
    return min(30, len(doc.paragraphs) // 5)


def standardize_format(doc_path, standard_font="Arial", standard_line_spacing=1.15, debug=False):
    """
    标准化文档格式
    
    策略：
    1. 保留原始样式结构（1.0 Heading, 1.1 Bullet等）
    2. 统一字体为 Arial
    3. 修复异常的缩进和对齐（非封面页）
    4. 保留目录格式
    
    Args:
        doc_path: 文档路径
        standard_font: 标准字体
        standard_line_spacing: 标准行距
        debug: 调试模式
    
    Returns:
        dict: 统计信息
    """
    doc = Document(doc_path)
    
    stats = {
        'font_changes': 0,
        'color_fixes': 0,
        'spacing_changes': 0,
        'alignment_fixes': 0,
        'indent_fixes': 0,
        'style_preserved': 0
    }
    
    # 标准黑色
    BLACK = RGBColor(0, 0, 0)
    
    # 检测封面页结束位置
    cover_end = detect_cover_page_end(doc)
    
    if debug:
        print(f"   封面页段落: 0-{cover_end}")
    
    # 处理正文段落
    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        pf = para.paragraph_format
        style_name = para.style.name if para.style else "Normal"
        
        is_cover = is_cover_page_paragraph(idx, cover_end)
        is_toc = is_toc_paragraph(para)
        
        # 跳过封面页
        if is_cover:
            continue
        
        # 跳过目录（保留制表位）
        if is_toc:
            # 只更新字体
            for run in para.runs:
                if run.font.name != standard_font:
                    run.font.name = standard_font
                    stats['font_changes'] += 1
            continue
        
        # 1. 保留原始样式（关键！）
        # 不要把 "1.0 Heading" 改成 "Heading 1"
        if '1.0' in style_name or '1.1' in style_name or '1.2' in style_name:
            stats['style_preserved'] += 1
        
        # 2. 统一字体为 Arial，颜色为黑色（保留粗体等格式）
        for run in para.runs:
            if run.font.name != standard_font:
                run.font.name = standard_font
                stats['font_changes'] += 1
            
            # 修复字体颜色：非黑色改为黑色
            if run.font.color.rgb is not None and run.font.color.rgb != BLACK:
                run.font.color.rgb = BLACK
                stats['color_fixes'] += 1
        
        # 3. 修复异常的左缩进（>200pt 明显异常）
        if pf.left_indent and pf.left_indent > Pt(200):
            old_indent = pf.left_indent.pt
            # 根据样式决定目标缩进
            if 'heading' in style_name.lower() or 'Heading' in style_name:
                pf.left_indent = Pt(0)
            elif 'subheading' in style_name.lower() or 'Subheading' in style_name:
                pf.left_indent = Pt(0)
            elif 'bullet' in style_name.lower() or 'Bullet' in style_name:
                pf.left_indent = Pt(0)  # bullet通过样式控制
            else:
                pf.left_indent = Pt(0)
            
            stats['indent_fixes'] += 1
            if debug:
                print(f"      修复左缩进 #{idx}: {old_indent:.0f}pt -> 0pt")
        
        # 4. 修复异常的右对齐（标题和正文不应右对齐）
        if text and para.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
            if len(text) > 10:  # 排除短文本如页码
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                stats['alignment_fixes'] += 1
                if debug:
                    print(f"      修复右对齐 #{idx}: \"{text[:40]}\"")
    
    # 处理表格中的段落（改字体和颜色）
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        if run.font.name != standard_font:
                            run.font.name = standard_font
                            stats['font_changes'] += 1
                        if run.font.color.rgb is not None and run.font.color.rgb != BLACK:
                            run.font.color.rgb = BLACK
                            stats['color_fixes'] += 1
    
    # 处理页眉页脚（改字体和颜色）
    for section in doc.sections:
        for header in [section.header, section.first_page_header]:
            if header:
                for para in header.paragraphs:
                    for run in para.runs:
                        if run.font.name != standard_font:
                            run.font.name = standard_font
                            stats['font_changes'] += 1
                        if run.font.color.rgb is not None and run.font.color.rgb != BLACK:
                            run.font.color.rgb = BLACK
                            stats['color_fixes'] += 1
        
        for footer in [section.footer, section.first_page_footer]:
            if footer:
                for para in footer.paragraphs:
                    for run in para.runs:
                        if run.font.name != standard_font:
                            run.font.name = standard_font
                            stats['font_changes'] += 1
                        if run.font.color.rgb is not None and run.font.color.rgb != BLACK:
                            run.font.color.rgb = BLACK
                            stats['color_fixes'] += 1
    
    # 保存
    if sum(stats.values()) > 0:
        doc.save(doc_path)
    
    if debug:
        print(f"   ✅ 字体:{stats['font_changes']} | 颜色:{stats['color_fixes']} | "
              f"缩进:{stats['indent_fixes']} | 对齐:{stats['alignment_fixes']} | "
              f"样式保留:{stats['style_preserved']}")
    
    return stats
