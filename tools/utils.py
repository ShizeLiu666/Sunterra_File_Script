"""
工具模块 - 辅助功能
包含备份恢复、文件诊断、文件代码检查等工具函数
"""

import os
import shutil
import re
from docx import Document
from docx.oxml.ns import qn


# ==================== 备份与恢复工具 ====================

def restore_file_from_backup(filename, backup_folder, output_folder):
    """从备份文件夹恢复单个文件到output"""
    src_path = os.path.join(backup_folder, filename)
    dst_path = os.path.join(output_folder, filename)

    if not os.path.exists(src_path):
        print(f"❌ 备份文件不存在: {src_path}")
        return False

    shutil.copy2(src_path, dst_path)
    print(f"✅ 已从备份恢复: {filename}")
    return True


def reset_single_file(filename, src_folder, dst_folder):
    """从源文件夹复制单个文件到目标文件夹（环境重置）"""
    src_path = os.path.join(src_folder, filename)
    dst_path = os.path.join(dst_folder, filename)
    if os.path.exists(src_path):
        shutil.copy2(src_path, dst_path)
        print(f"🔄 环境重置: {filename} 已恢复原始版本")
    else:
        print(f"❌ 找不到源文件: {filename}")


def create_backup(source_folder, backup_name, base_path=None):
    """
    创建备份文件夹
    
    Args:
        source_folder: 要备份的源文件夹路径
        backup_name: 备份文件夹名称（如 "Backup_V1_LogoReplaced"）
        base_path: 备份存储的基础路径，如果为 None 则使用 source_folder 的父目录
    
    Returns:
        str: 创建的备份文件夹路径
    """
    import datetime
    
    if base_path is None:
        base_path = os.path.dirname(source_folder)
    
    timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    backup_folder = os.path.join(base_path, f'{backup_name}_{timestamp}')
    
    print(f"\n📦 正在创建备份...")
    
    # 使用文件级别复制，更稳定
    os.makedirs(backup_folder, exist_ok=True)
    
    all_files = []
    for root, dirs, files in os.walk(source_folder):
        for file in files:
            if not file.startswith('~$'):  # 跳过临时文件
                src_file = os.path.join(root, file)
                rel_path = os.path.relpath(src_file, source_folder)
                dst_file = os.path.join(backup_folder, rel_path)
                
                # 确保目标目录存在
                os.makedirs(os.path.dirname(dst_file), exist_ok=True)
                
                # 复制文件
                shutil.copy2(src_file, dst_file)
                all_files.append(rel_path)
    
    print(f"✅ 备份已创建! 共复制 {len(all_files)} 个文件")
    print(f"📦 备份文件夹: {backup_folder}")
    
    return backup_folder


# ==================== 文件诊断工具 ====================

def diagnose_file_structure(filename, folder):
    """诊断文件的表格结构和颜色"""
    file_path = os.path.join(folder, filename)
    doc = Document(file_path)

    print(f"\n{'='*60}")
    print(f"文件结构诊断: {filename}")
    print(f"{'='*60}\n")

    # 1. 基本信息
    print(f"📄 段落数: {len(doc.paragraphs)}")
    print(f"📊 表格数: {len(doc.tables)}")

    # 2. 收集所有颜色
    colors_found = {}

    # 扫描表格
    for table_idx, table in enumerate(doc.tables):
        print(f"\n📊 表格 {table_idx}: {len(table.rows)} 行 x {len(table.columns)} 列")

        # 检查前几行
        for row_idx, row in enumerate(table.rows[:3]):  # 只看前3行
            print(f"   第 {row_idx} 行:")
            for cell_idx, cell in enumerate(row.cells):
                cell_text = cell.text[:20].replace('\n', ' ') if cell.text else "(空)"

                # 检查背景色
                tc = cell._tc
                tcPr = tc.find(qn('w:tcPr'))
                bg_color = None
                if tcPr is not None:
                    shd = tcPr.find(qn('w:shd'))
                    if shd is not None:
                        bg_color = shd.get(qn('w:fill')) or shd.get('fill')

                if bg_color and bg_color.lower() != 'auto':
                    print(f'      单元格 {cell_idx}: "{cell_text}" | 背景: #{bg_color}')
                    colors_found[bg_color.upper()] = colors_found.get(bg_color.upper(), 0) + 1
                else:
                    print(f'      单元格 {cell_idx}: "{cell_text}"')

    # 3. 颜色汇总
    if colors_found:
        print(f"\n🎨 发现的背景颜色:")
        for color, count in sorted(colors_found.items(), key=lambda x: -x[1]):
            # 标记我们关心的颜色
            if color.lower() == '1f497d':
                print(f"   ⭐ #{color}: {count} 处 (目标颜色)")
            elif color.lower() == '164f90':
                print(f"   ⭐ #{color}: {count} 处 (之前处理过)")
            else:
                print(f"   #{color}: {count} 处")

    print(f"\n{'='*60}")


# ==================== 文件代码提取工具 ====================

def extract_file_codes_from_doc(doc_path, pattern=r'SUNTERRA-[A-Z]{2}-[A-Z]{2,3}-\d{2,3}'):
    """
    从文档中提取所有匹配的文件代码
    
    Args:
        doc_path: 文档路径
        pattern: 正则表达式模式，默认为 SUNTERRA 格式
    
    Returns:
        set: 提取到的文件代码集合（大写）
    """
    doc = Document(doc_path)
    codes = set()

    # 扫描段落
    for para in doc.paragraphs:
        matches = re.findall(pattern, para.text, re.IGNORECASE)
        codes.update([m.upper() for m in matches])

    # 扫描表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                matches = re.findall(pattern, cell.text, re.IGNORECASE)
                codes.update([m.upper() for m in matches])

    # 扫描页眉页脚
    for section in doc.sections:
        if section.header:
            for para in section.header.paragraphs:
                matches = re.findall(pattern, para.text, re.IGNORECASE)
                codes.update([m.upper() for m in matches])
            for table in section.header.tables:
                for row in table.rows:
                    for cell in row.cells:
                        matches = re.findall(pattern, cell.text, re.IGNORECASE)
                        codes.update([m.upper() for m in matches])

        if section.footer:
            for para in section.footer.paragraphs:
                matches = re.findall(pattern, para.text, re.IGNORECASE)
                codes.update([m.upper() for m in matches])
            for table in section.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        matches = re.findall(pattern, cell.text, re.IGNORECASE)
                        codes.update([m.upper() for m in matches])

    return codes


def get_file_code_from_filename(filename, pattern=r'SUNTERRA-[A-Z]{2}-[A-Z]{2,3}-\d{2,3}'):
    """从文件名中提取文件代码"""
    match = re.search(pattern, filename, re.IGNORECASE)
    if match:
        return match.group().upper()
    return None


def scan_folder_for_missing_codes(folder_path, pattern=r'SUNTERRA-[A-Z]{2}-[A-Z]{2,3}-\d{2,3}', verbose=True):
    """
    扫描文件夹，检查文档中引用的文件代码是否存在对应的文件
    
    Args:
        folder_path: 要扫描的文件夹路径
        pattern: 文件代码的正则表达式模式
        verbose: 是否打印详细信息
    
    Returns:
        dict: 包含统计信息的字典
            - existing_codes: 存在的文件代码字典 {code: filename}
            - all_referenced_codes: 所有文档中引用的代码集合
            - missing_codes: 缺失的文件代码集合
            - files_scanned: 扫描的文件数量
    """
    all_files = [f for f in os.listdir(folder_path) if f.endswith('.docx') and not f.startswith('~$')]
    all_files.sort()

    # 1. 获取所有存在的文件代码
    existing_codes = {}
    for filename in all_files:
        code = get_file_code_from_filename(filename, pattern)
        if code:
            existing_codes[code] = filename

    if verbose:
        print(f"Scanning {len(all_files)} files...")
        print(f"Pattern: {pattern}")
        print()

    # 2. 扫描每个文档，提取引用的文件代码
    all_referenced_codes = set()
    for i, filename in enumerate(all_files, 1):
        if verbose:
            print(f"[{i}/{len(all_files)}] {filename}")
        
        doc_path = os.path.join(folder_path, filename)
        try:
            codes = extract_file_codes_from_doc(doc_path, pattern)
            all_referenced_codes.update(codes)
        except Exception as e:
            if verbose:
                print(f"   ⚠️ 读取失败: {e}")

    # 3. 找出缺失的文件代码
    missing_codes = all_referenced_codes - set(existing_codes.keys())

    if verbose:
        print(f"\n{'='*60}")
        print(f"扫描完成!")
        print(f"{'='*60}")
        print(f"存在的文件: {len(existing_codes)} 个")
        print(f"引用的代码: {len(all_referenced_codes)} 个")
        print(f"缺失的代码: {len(missing_codes)} 个")
        
        if missing_codes:
            print(f"\n❌ 缺失的文件代码:")
            for code in sorted(missing_codes):
                print(f"   - {code}")

    return {
        'existing_codes': existing_codes,
        'all_referenced_codes': all_referenced_codes,
        'missing_codes': missing_codes,
        'files_scanned': len(all_files)
    }


# ==================== 文档格式详细分析工具 ====================

def analyze_document_format(doc_path, verbose=True):
    """
    详细分析文档格式，检查是否整洁规范
    
    Args:
        doc_path: 文档路径
        verbose: 是否打印详细信息
    
    Returns:
        dict: 包含格式分析结果的字典
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.shared import Pt
    
    doc = Document(doc_path)
    filename = os.path.basename(doc_path)
    
    # 初始化统计数据
    stats = {
        'filename': filename,
        'total_paragraphs': len(doc.paragraphs),
        'total_tables': len(doc.tables),
        'alignment_issues': [],
        'indent_issues': [],
        'font_inconsistencies': [],
        'spacing_issues': [],
        'style_usage': {},
    }
    
    # 对齐方式映射
    alignment_map = {
        None: 'Inherit',
        WD_ALIGN_PARAGRAPH.LEFT: 'Left',
        WD_ALIGN_PARAGRAPH.CENTER: 'Center',
        WD_ALIGN_PARAGRAPH.RIGHT: 'Right',
        WD_ALIGN_PARAGRAPH.JUSTIFY: 'Justify',
        WD_ALIGN_PARAGRAPH.DISTRIBUTE: 'Distribute',
    }
    
    if verbose:
        print(f"\n{'='*80}")
        print(f"📄 Document Format Analysis: {filename}")
        print(f"{'='*80}\n")
        print(f"Total Paragraphs: {stats['total_paragraphs']}")
        print(f"Total Tables: {stats['total_tables']}\n")
    
    # 分析段落格式
    font_usage = {}
    alignment_usage = {}
    
    # 检测第一页（封面页）的结束位置
    # 通常第一页之后会有分页符
    first_page_end = 0
    for idx, para in enumerate(doc.paragraphs):
        # 检查是否有分页符
        if para.paragraph_format.page_break_before:
            first_page_end = idx
            break
        # 或者检查段落的 XML 中是否有分页符
        for run in para.runs:
            if '\f' in run.text or '\x0c' in run.text:  # 分页符字符
                first_page_end = idx
                break
        if first_page_end > 0:
            break
    
    # 如果没有找到分页符，假设前15个段落是封面
    if first_page_end == 0:
        first_page_end = min(15, len(doc.paragraphs) // 4)
    
    if verbose:
        print(f"ℹ️  跳过前 {first_page_end} 个段落（封面页）\n")
    
    for idx, para in enumerate(doc.paragraphs):
        # 跳过空段落
        if not para.text.strip():
            continue
        
        # 获取段落信息
        alignment = para.alignment
        alignment_name = alignment_map.get(alignment, str(alignment))
        
        # 统计对齐方式
        alignment_usage[alignment_name] = alignment_usage.get(alignment_name, 0) + 1
        
        # 检查缩进
        left_indent = para.paragraph_format.left_indent
        right_indent = para.paragraph_format.right_indent
        first_line_indent = para.paragraph_format.first_line_indent
        
        # 检查行间距
        line_spacing = para.paragraph_format.line_spacing
        line_spacing_rule = para.paragraph_format.line_spacing_rule
        
        # 检查字体
        for run in para.runs:
            if run.text.strip():
                font_name = run.font.name or 'Default'
                font_size = run.font.size
                font_size_pt = f"{font_size.pt}pt" if font_size else 'Default'
                
                font_key = f"{font_name} {font_size_pt}"
                font_usage[font_key] = font_usage.get(font_key, 0) + 1
        
        # 检测可能的格式问题（跳过封面页）
        if idx >= first_page_end:
            # 1. 检查是否有异常的右对齐（特别是标题）
            text_preview = para.text.strip()[:50]
            if alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                # 如果是全大写或包含数字（可能是标题），右对齐就很可疑
                if text_preview.isupper() or any(char.isdigit() for char in text_preview[:10]):
                    stats['alignment_issues'].append({
                        'paragraph_index': idx,
                        'text': text_preview,
                        'alignment': 'RIGHT',
                        'issue': 'Suspicious RIGHT alignment for heading-like text'
                    })
            
            # 2. 检查异常缩进
            if right_indent and right_indent > Pt(100):
                stats['indent_issues'].append({
                    'paragraph_index': idx,
                    'text': text_preview,
                    'right_indent': f"{right_indent.pt}pt",
                    'issue': 'Excessive right indent'
                })
        
        # 3. 统计样式使用
        style_name = para.style.name if para.style else 'No Style'
        stats['style_usage'][style_name] = stats['style_usage'].get(style_name, 0) + 1
    
    # 打印详细报告
    if verbose:
        print(f"{'='*80}")
        print("📊 ALIGNMENT DISTRIBUTION")
        print(f"{'='*80}")
        for align, count in sorted(alignment_usage.items(), key=lambda x: -x[1]):
            percentage = (count / stats['total_paragraphs']) * 100
            print(f"  {align:15s}: {count:4d} paragraphs ({percentage:.1f}%)")
        
        print(f"\n{'='*80}")
        print("🔤 FONT USAGE")
        print(f"{'='*80}")
        for font, count in sorted(font_usage.items(), key=lambda x: -x[1])[:10]:
            print(f"  {font:30s}: {count:4d} runs")
        
        print(f"\n{'='*80}")
        print("🎨 STYLE USAGE")
        print(f"{'='*80}")
        for style, count in sorted(stats['style_usage'].items(), key=lambda x: -x[1])[:10]:
            print(f"  {style:30s}: {count:4d} paragraphs")
        
        # 报告问题
        if stats['alignment_issues']:
            print(f"\n{'='*80}")
            print("⚠️  ALIGNMENT ISSUES DETECTED")
            print(f"{'='*80}")
            for issue in stats['alignment_issues'][:10]:  # 只显示前10个
                print(f"\n  Paragraph {issue['paragraph_index']}:")
                print(f"    Text: \"{issue['text']}\"")
                print(f"    Alignment: {issue['alignment']}")
                print(f"    Issue: {issue['issue']}")
        
        if stats['indent_issues']:
            print(f"\n{'='*80}")
            print("⚠️  INDENT ISSUES DETECTED")
            print(f"{'='*80}")
            for issue in stats['indent_issues'][:10]:
                print(f"\n  Paragraph {issue['paragraph_index']}:")
                print(f"    Text: \"{issue['text']}\"")
                print(f"    Right Indent: {issue['right_indent']}")
                print(f"    Issue: {issue['issue']}")
        
        # 总结
        print(f"\n{'='*80}")
        print("✅ ANALYSIS SUMMARY")
        print(f"{'='*80}")
        print(f"  Total Issues Found: {len(stats['alignment_issues']) + len(stats['indent_issues'])}")
        print(f"    - Alignment Issues: {len(stats['alignment_issues'])}")
        print(f"    - Indent Issues: {len(stats['indent_issues'])}")
        
        if not stats['alignment_issues'] and not stats['indent_issues']:
            print("\n  ✨ Document format looks clean!")
        else:
            print("\n  ⚠️  Document has some formatting inconsistencies that may need attention.")
        
        print(f"{'='*80}\n")
    
    return stats


def fix_alignment_issues(doc_path, output_path=None):
    """
    修复文档中的对齐问题
    特别是修复不应该右对齐的标题
    
    Args:
        doc_path: 输入文档路径
        output_path: 输出文档路径（如果为 None，则覆盖原文件）
    
    Returns:
        int: 修复的问题数量
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    
    doc = Document(doc_path)
    fixed_count = 0
    
    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue
        
        # 检测右对齐的标题性文本
        is_heading_like = (
            text.isupper() or  # 全大写
            para.style.name.startswith('Heading') or  # 标题样式
            (len(text) < 100 and any(char.isdigit() for char in text[:20]))  # 短文本且开头有数字
        )
        
        # 如果是标题性文本但右对齐，改为左对齐
        if is_heading_like and para.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            fixed_count += 1
            print(f"  Fixed paragraph {idx}: \"{text[:50]}\"")
        
        # 修复异常的右缩进
        if para.paragraph_format.right_indent:
            from docx.shared import Pt
            if para.paragraph_format.right_indent > Pt(50):
                para.paragraph_format.right_indent = Pt(0)
                fixed_count += 1
                print(f"  Fixed right indent for paragraph {idx}: \"{text[:50]}\"")
    
    # 保存文档
    if output_path is None:
        output_path = doc_path
    
    doc.save(output_path)
    print(f"\n✅ Fixed {fixed_count} formatting issues")
    print(f"📁 Saved to: {output_path}")
    
    return fixed_count
