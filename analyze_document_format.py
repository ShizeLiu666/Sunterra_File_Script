#!/usr/bin/env python3
"""
Word文档格式详细分析工具
用于分析和展示文档的详细格式信息，特别关注目录、制表位、字体、行距等
"""

import os
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt, Inches

# 使用本地路径
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(CURRENT_DIR)
sys.path.insert(0, CURRENT_DIR)

import config


def format_alignment(alignment):
    """格式化对齐方式"""
    alignment_map = {
        None: 'Inherit/Left',
        WD_ALIGN_PARAGRAPH.LEFT: 'Left',
        WD_ALIGN_PARAGRAPH.CENTER: 'Center',
        WD_ALIGN_PARAGRAPH.RIGHT: 'Right',
        WD_ALIGN_PARAGRAPH.JUSTIFY: 'Justify',
        WD_ALIGN_PARAGRAPH.DISTRIBUTE: 'Distribute',
    }
    return alignment_map.get(alignment, str(alignment))


def format_line_spacing(spacing, rule):
    """格式化行距"""
    if spacing is None:
        return "Default"
    
    rule_map = {
        None: "Default",
        WD_LINE_SPACING.SINGLE: "Single",
        WD_LINE_SPACING.ONE_POINT_FIVE: "1.5 lines",
        WD_LINE_SPACING.DOUBLE: "Double",
        WD_LINE_SPACING.AT_LEAST: "At least",
        WD_LINE_SPACING.EXACTLY: "Exactly",
        WD_LINE_SPACING.MULTIPLE: "Multiple",
    }
    
    rule_str = rule_map.get(rule, str(rule))
    
    if rule == WD_LINE_SPACING.MULTIPLE:
        return f"{spacing:.2f}x (Multiple)"
    elif isinstance(spacing, (int, float)):
        return f"{spacing} ({rule_str})"
    else:
        return f"{rule_str}"


def format_tab_alignment(alignment):
    """格式化制表位对齐方式"""
    alignment_map = {
        WD_TAB_ALIGNMENT.LEFT: 'Left',
        WD_TAB_ALIGNMENT.CENTER: 'Center',
        WD_TAB_ALIGNMENT.RIGHT: 'Right',
        WD_TAB_ALIGNMENT.DECIMAL: 'Decimal',
        WD_TAB_ALIGNMENT.BAR: 'Bar',
        WD_TAB_ALIGNMENT.LIST: 'List',
        WD_TAB_ALIGNMENT.CLEAR: 'Clear',
        WD_TAB_ALIGNMENT.END: 'End',
        WD_TAB_ALIGNMENT.NUM: 'Num',
        WD_TAB_ALIGNMENT.START: 'Start',
    }
    return alignment_map.get(alignment, str(alignment))


def format_tab_leader(leader):
    """格式化制表位引导符"""
    leader_map = {
        WD_TAB_LEADER.SPACES: 'Spaces',
        WD_TAB_LEADER.DOTS: 'Dots (...)',
        WD_TAB_LEADER.DASHES: 'Dashes (---)',
        WD_TAB_LEADER.LINES: 'Lines (___)',
        WD_TAB_LEADER.HEAVY: 'Heavy',
        WD_TAB_LEADER.MIDDLE_DOT: 'Middle Dot',
    }
    return leader_map.get(leader, str(leader))


def analyze_paragraph_format(para, para_idx, show_text=True):
    """
    详细分析单个段落的格式
    
    Args:
        para: 段落对象
        para_idx: 段落索引
        show_text: 是否显示段落文本预览
    
    Returns:
        dict: 段落格式信息
    """
    pf = para.paragraph_format
    text = para.text.strip()
    
    info = {
        'index': para_idx,
        'text_preview': text[:80] + '...' if len(text) > 80 else text,
        'text_length': len(text),
        'has_tab': '\t' in para.text,
        'style': para.style.name if para.style else 'No Style',
        'alignment': format_alignment(para.alignment),
        'line_spacing': format_line_spacing(pf.line_spacing, pf.line_spacing_rule),
        'left_indent': f"{pf.left_indent.pt:.1f}pt" if pf.left_indent else "0pt",
        'right_indent': f"{pf.right_indent.pt:.1f}pt" if pf.right_indent else "0pt",
        'first_line_indent': f"{pf.first_line_indent.pt:.1f}pt" if pf.first_line_indent else "0pt",
        'space_before': f"{pf.space_before.pt:.1f}pt" if pf.space_before else "0pt",
        'space_after': f"{pf.space_after.pt:.1f}pt" if pf.space_after else "0pt",
        'keep_together': pf.keep_together,
        'keep_with_next': pf.keep_with_next,
        'page_break_before': pf.page_break_before,
        'tab_stops': [],
        'runs': []
    }
    
    # 分析制表位
    if pf.tab_stops:
        for tab_stop in pf.tab_stops:
            tab_info = {
                'position': f"{tab_stop.position.inches:.2f}\"" if tab_stop.position else "N/A",
                'alignment': format_tab_alignment(tab_stop.alignment),
                'leader': format_tab_leader(tab_stop.leader),
            }
            info['tab_stops'].append(tab_info)
    
    # 分析 runs（字体格式）
    for run_idx, run in enumerate(para.runs):
        if run.text.strip():  # 只分析有文本的 run
            run_info = {
                'text': run.text[:30] + '...' if len(run.text) > 30 else run.text,
                'font_name': run.font.name or 'Default',
                'font_size': f"{run.font.size.pt}pt" if run.font.size else 'Default',
                'bold': run.font.bold,
                'italic': run.font.italic,
                'underline': run.font.underline,
                'color': run.font.color.rgb if run.font.color and run.font.color.rgb else 'Default',
            }
            info['runs'].append(run_info)
    
    return info


def print_paragraph_info(info):
    """美化打印段落信息"""
    print(f"\n{'='*100}")
    print(f"📄 Paragraph #{info['index']}")
    print(f"{'='*100}")
    
    print(f"\n📝 Text: \"{info['text_preview']}\"")
    print(f"   Length: {info['text_length']} characters | Has Tab: {info['has_tab']}")
    
    print(f"\n🎨 Style & Formatting:")
    print(f"   Style: {info['style']}")
    print(f"   Alignment: {info['alignment']}")
    print(f"   Line Spacing: {info['line_spacing']}")
    
    print(f"\n📏 Indentation:")
    print(f"   Left: {info['left_indent']} | Right: {info['right_indent']} | First Line: {info['first_line_indent']}")
    
    print(f"\n📐 Spacing:")
    print(f"   Before: {info['space_before']} | After: {info['space_after']}")
    
    print(f"\n🔗 Keep Options:")
    print(f"   Keep Together: {info['keep_together']} | Keep With Next: {info['keep_with_next']} | Page Break Before: {info['page_break_before']}")
    
    # 制表位信息（重要！）
    if info['tab_stops']:
        print(f"\n⭐ Tab Stops: {len(info['tab_stops'])} configured")
        for i, tab in enumerate(info['tab_stops'], 1):
            print(f"   #{i}: Position={tab['position']}, Alignment={tab['alignment']}, Leader={tab['leader']}")
    else:
        print(f"\n⭐ Tab Stops: None")
    
    # 字体信息
    if info['runs']:
        print(f"\n🔤 Runs: {len(info['runs'])} text runs")
        for i, run in enumerate(info['runs'][:3], 1):  # 只显示前3个
            bold_mark = "B" if run['bold'] else ""
            italic_mark = "I" if run['italic'] else ""
            style_marks = f"[{bold_mark}{italic_mark}]" if (bold_mark or italic_mark) else ""
            print(f"   #{i}: \"{run['text']}\" | {run['font_name']} {run['font_size']} {style_marks}")
        if len(info['runs']) > 3:
            print(f"   ... and {len(info['runs'] - 3)} more runs")


def analyze_document_detailed(doc_path, max_paragraphs=None):
    """
    详细分析整个文档，重点显示格式问题
    
    Args:
        doc_path: 文档路径
        max_paragraphs: 最多分析多少个段落（None=全部）
    """
    doc = Document(doc_path)
    filename = os.path.basename(doc_path)
    
    print(f"\n{'='*100}")
    print(f"📊 WORD 文档格式问题分析")
    print(f"{'='*100}")
    print(f"📁 文件: {filename}")
    print(f"📄 总段落: {len(doc.paragraphs)}")
    
    # 检测封面页结束位置
    cover_page_end = 0
    for idx, para in enumerate(doc.paragraphs):
        if para.paragraph_format.page_break_before:
            cover_page_end = idx
            break
        for run in para.runs:
            if '\f' in run.text or '\x0c' in run.text:
                cover_page_end = idx
                break
        if cover_page_end > 0:
            break
    
    if cover_page_end == 0:
        cover_page_end = min(20, len(doc.paragraphs) // 5)
    
    print(f"📋 封面页段落: 0-{cover_page_end}")
    
    # 收集格式问题
    right_aligned_issues = []
    right_indent_issues = []
    left_indent_issues = []
    toc_paragraphs = []
    
    paragraphs_to_analyze = doc.paragraphs[:max_paragraphs] if max_paragraphs else doc.paragraphs
    
    for idx, para in enumerate(paragraphs_to_analyze):
        text = para.text.strip()
        if not text:
            continue
        
        pf = para.paragraph_format
        is_cover = idx < cover_page_end
        
        # 检测目录段落
        is_toc = False
        if para.style and para.style.name:
            style_lower = para.style.name.lower()
            if any(k in style_lower for k in ['toc', 'contents', 'table of contents']):
                is_toc = True
                toc_paragraphs.append({
                    'idx': idx,
                    'text': text[:60],
                    'style': para.style.name,
                    'tab_stops': len(pf.tab_stops) if pf.tab_stops else 0
                })
        
        # 检测右对齐问题（非封面页）
        if not is_cover and para.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
            # 判断是否是标题或普通文本
            is_heading = 'heading' in (para.style.name.lower() if para.style else '')
            has_numbers = any(char.isdigit() for char in text[:10])
            is_short_uppercase = len(text) < 100 and text.isupper()
            
            if is_heading or has_numbers or is_short_uppercase or len(text) > 10:
                right_aligned_issues.append({
                    'idx': idx,
                    'text': text[:60],
                    'style': para.style.name if para.style else 'No Style',
                    'location': '封面内' if is_cover else '正文'
                })
        
        # 检测左缩进问题（非封面页）- 标题不应该有大的左缩进
        if not is_cover and pf.left_indent and pf.left_indent > Pt(100):
            is_title = any(char.isalpha() for char in text[:20]) and (
                len(text) < 100 and sum(1 for c in text if c.isupper()) > len(text) * 0.5
            )
            if is_title or len(text) < 50:
                left_indent_issues.append({
                    'idx': idx,
                    'text': text[:60],
                    'indent': f"{pf.left_indent.pt:.1f}pt",
                    'style': para.style.name if para.style else 'No Style'
                })
        
        # 检测右缩进问题（非封面页）
        if not is_cover and pf.right_indent and pf.right_indent > Pt(50):
            right_indent_issues.append({
                'idx': idx,
                'text': text[:60],
                'indent': f"{pf.right_indent.pt:.1f}pt",
                'style': para.style.name if para.style else 'No Style'
            })
    
    # 显示格式问题
    print(f"\n{'='*100}")
    print(f"⚠️  格式问题汇总")
    print(f"{'='*100}")
    
    if right_aligned_issues:
        print(f"\n🔴 异常右对齐段落: {len(right_aligned_issues)} 个")
        for issue in right_aligned_issues[:10]:
            print(f"   #{issue['idx']:3d} [{issue['location']}] {issue['style']:20s} | \"{issue['text']}\"")
        if len(right_aligned_issues) > 10:
            print(f"   ... 还有 {len(right_aligned_issues) - 10} 个")
    else:
        print(f"\n✅ 无异常右对齐问题")
    
    if left_indent_issues:
        print(f"\n🔴 异常左缩进段落（标题靠右）: {len(left_indent_issues)} 个")
        for issue in left_indent_issues[:10]:
            print(f"   #{issue['idx']:3d} 左缩进={issue['indent']:8s} | \"{issue['text']}\"")
        if len(left_indent_issues) > 10:
            print(f"   ... 还有 {len(left_indent_issues) - 10} 个")
    else:
        print(f"\n✅ 无异常左缩进问题")
    
    if right_indent_issues:
        print(f"\n🔴 异常右缩进段落: {len(right_indent_issues)} 个")
        for issue in right_indent_issues[:10]:
            print(f"   #{issue['idx']:3d} 右缩进={issue['indent']:8s} | \"{issue['text']}\"")
        if len(right_indent_issues) > 10:
            print(f"   ... 还有 {len(right_indent_issues) - 10} 个")
    else:
        print(f"\n✅ 无异常右缩进问题")
    
    if toc_paragraphs:
        print(f"\n📋 目录段落: {len(toc_paragraphs)} 个")
        for toc in toc_paragraphs[:5]:
            tab_info = f"制表位:{toc['tab_stops']}" if toc['tab_stops'] > 0 else "⚠️ 无制表位"
            print(f"   #{toc['idx']:3d} {toc['style']:15s} {tab_info:12s} | \"{toc['text']}\"")
        if len(toc_paragraphs) > 5:
            print(f"   ... 还有 {len(toc_paragraphs) - 5} 个")
    
    print(f"\n{'='*100}")
    print(f"💡 修复建议:")
    if right_aligned_issues or right_indent_issues or left_indent_issues:
        print(f"   运行: python3 reprocess_format.py single")
        print(f"   输入文件名即可自动修复")
    else:
        print(f"   ✅ 文档格式正常，无需修复")
    print(f"{'='*100}\n")


def interactive_analysis():
    """交互式文档分析"""
    print("="*100)
    print("📊 Word文档格式详细分析工具")
    print("="*100)
    
    output_folder = config.OUTPUT_FOLDER
    print(f"\n📁 输出文件夹: {output_folder}")
    
    # 列出可用文件
    if os.path.exists(output_folder):
        files = sorted([f for f in os.listdir(output_folder) 
                       if f.endswith('.docx') and not f.startswith('~$')])
        
        if files:
            print(f"\n📂 可用文件（共 {len(files)} 个）:")
            for i, f in enumerate(files[:10], 1):
                print(f"   {i:2d}. {f}")
            if len(files) > 10:
                print(f"   ... 还有 {len(files) - 10} 个文件")
    
    # 获取用户输入
    print(f"\n请输入要分析的文件名（不需要加.docx）:")
    print("（或按 Enter 使用默认文件）")
    
    choice = input("\n➤ ").strip()
    
    if not choice:
        filename = "SUNTERRA-HS-PC-005 HSE Issue Resolution.docx"
        print(f"使用默认文件: {filename}")
    else:
        filename = choice
        # 自动添加.docx后缀
        if not filename.endswith('.docx'):
            filename = filename + '.docx'
    
    # 构建完整路径
    doc_path = os.path.join(output_folder, filename)
    
    if not os.path.exists(doc_path):
        print(f"\n❌ 文件不存在: {filename}")
        return
    
    # 默认完整分析
    max_paragraphs = None
    
    # 执行分析
    print(f"\n🔄 正在分析...")
    analyze_document_detailed(doc_path, max_paragraphs)
    
    print(f"\n✅ 分析完成！")


def main():
    try:
        interactive_analysis()
    except KeyboardInterrupt:
        print("\n\n⚠️ 用户中断")
    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()
