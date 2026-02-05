#!/usr/bin/env python3
"""
完整重置并重新处理文档

功能：
1. 从 original 文件夹复制文件到 NEW 文件夹
2. 保留原始样式（1.0 Heading, 1.1 Bullet 等）
3. 执行完整的处理流程：
   - 文字替换 (SIMPEC -> SUNTERRA)
   - Logo 替换
   - 邮箱替换
   - 颜色调整
   - 表格背景色替换
   - 签名处理
   - 格式标准化（字体、颜色）
   - 空白页删除
"""

import os
import sys
import shutil
from docx import Document
import config


def apply_text_replacement(doc_path, debug=False):
    """应用文字替换（SIMPEC -> SUNTERRA）"""
    from tools.text_replacer import replace_text_in_document
    
    old_text = config.OLD_TEXT
    new_text = config.NEW_TEXT
    count = replace_text_in_document(doc_path, old_text, new_text, debug=debug)
    return count


def apply_logo_replacement(doc_path, debug=False):
    """应用 Logo 替换"""
    from tools.logo_replacer import replace_logos_in_document, load_reference_images
    
    # 加载参考 Logo
    ref_folder = config.REF_LOGOS_FOLDER
    new_logo = config.NEW_LOGO_PATH
    
    if not os.path.exists(ref_folder):
        if debug:
            print(f"   ⚠️ 参考 Logo 文件夹不存在: {ref_folder}")
        return 0
    
    if not os.path.exists(new_logo):
        if debug:
            print(f"   ⚠️ 新 Logo 文件不存在: {new_logo}")
        return 0
    
    try:
        reference_images = load_reference_images(ref_folder)
        if not reference_images:
            if debug:
                print(f"   ⚠️ 未找到参考 Logo 图片")
            return 0
        
        count = replace_logos_in_document(
            doc_path, 
            reference_images, 
            new_logo,
            threshold=config.LOGO_SIMILARITY_THRESHOLD,
            debug=debug
        )
        return count
    except Exception as e:
        if debug:
            print(f"   ⚠️ Logo 替换出错: {e}")
        return 0


def apply_email_replacement(doc_path, debug=False):
    """应用邮箱替换"""
    from tools.email_replacer import replace_emails_in_document
    
    replacements = config.EMAIL_REPLACEMENTS
    
    try:
        # 函数接受整个替换列表
        total, email_counts = replace_emails_in_document(doc_path, replacements, debug=debug)
        return total
    except Exception as e:
        if debug:
            print(f"   ⚠️ 邮箱替换出错: {e}")
        return 0


def apply_color_adjustment(doc_path, debug=False):
    """应用颜色调整（深蓝色 -> 黑色）"""
    from tools.color_adjuster import replace_color_in_document
    
    old_color = config.OLD_COLOR_HEX
    new_color = config.NEW_COLOR_HEX
    
    try:
        count = replace_color_in_document(doc_path, old_color, new_color, debug=debug)
        return count
    except Exception as e:
        if debug:
            print(f"   ⚠️ 颜色调整出错: {e}")
        return 0


def apply_table_bg_replacement(doc_path, debug=False):
    """应用表格背景色替换"""
    from tools.table_bg_replacer import replace_table_cell_style
    
    old_bg_list = config.OLD_BG_HEX_LIST
    new_bg = config.NEW_BG_HEX
    old_font = config.OLD_FONT_HEX
    new_font = config.NEW_FONT_HEX
    
    try:
        count = replace_table_cell_style(
            doc_path, 
            old_bg_list, 
            new_bg, 
            old_font, 
            new_font,
            debug=debug
        )
        return count
    except Exception as e:
        if debug:
            print(f"   ⚠️ 表格背景色替换出错: {e}")
        return 0


def apply_signature_processing(doc_path, debug=False):
    """应用签名处理（更新版本历史和审批状态表）"""
    from tools.signature_processor import process_document_signatures
    
    version_info = config.VERSION_INFO
    
    try:
        stats = process_document_signatures(doc_path, version_info, debug=debug)
        # 返回处理的表格数
        return stats.get('revision_history_updated', 0) + stats.get('approval_status_updated', 0)
    except Exception as e:
        if debug:
            print(f"   ⚠️ 签名处理出错: {e}")
        return 0


def apply_format_standardization(doc_path, debug=False):
    """应用格式标准化（字体、颜色）"""
    from tools.format_standardizer import standardize_format
    
    stats = standardize_format(doc_path, debug=debug)
    return stats


def apply_blank_page_removal(doc_path, debug=False):
    """应用空白页删除"""
    from tools.blank_page_remover import remove_blank_pages
    
    try:
        count = remove_blank_pages(doc_path, debug=debug)
        return count
    except Exception as e:
        if debug:
            print(f"   ⚠️ 空白页删除出错: {e}")
        return 0


def apply_header_spacing(doc_path, debug=False):
    """应用页眉间距调整"""
    from tools.header_spacing import adjust_header_spacing, adjust_header_content_spacing
    
    try:
        # 调整页面上边距（增加页眉下方空间）
        stats1 = adjust_header_spacing(doc_path, top_margin_cm=3.2, header_distance_cm=1.25, debug=False)
        
        # 调整页眉内容下间距
        stats2 = adjust_header_content_spacing(doc_path, space_after_pt=12, debug=False)
        
        if debug:
            print(f"   上边距: 3.2cm, 页眉下间距: 12pt")
        
        return stats1['sections_updated'] + stats2['headers_updated']
    except Exception as e:
        if debug:
            print(f"   ⚠️ 页眉间距调整出错: {e}")
        return 0


def apply_bullet_fix(doc_path, debug=False):
    """应用 bullet 缩进和颜色修复"""
    from tools.bullet_fixer import fix_bullet_indents
    
    try:
        stats = fix_bullet_indents(doc_path, debug=debug)
        total = stats['L1_bullets'] + stats['L2_nested'] + stats['L2_under_H2']
        return total
    except Exception as e:
        if debug:
            print(f"   ⚠️ Bullet 修复出错: {e}")
        return 0


def apply_numbering_color_fix(doc_path, debug=False):
    """修复 bullet 符号颜色（在 numbering.xml 中）"""
    from tools.numbering_color_fixer import fix_numbering_colors
    
    try:
        count = fix_numbering_colors(doc_path, debug=debug)
        return count
    except Exception as e:
        if debug:
            print(f"   ⚠️ Bullet 符号颜色修复出错: {e}")
        return 0


def process_document(doc_path, debug=False):
    """
    对单个文档执行完整处理流程
    
    Args:
        doc_path: 文档路径
        debug: 调试模式
        
    Returns:
        dict: 处理统计
    """
    stats = {
        'text_replaced': 0,
        'logos_replaced': 0,
        'emails_replaced': 0,
        'colors_adjusted': 0,
        'table_bg_replaced': 0,
        'signatures_processed': 0,
        'font_changes': 0,
        'color_fixes': 0,
        'header_spacing_adjusted': 0,
        'bullets_fixed': 0,
        'numbering_colors_fixed': 0,
    }
    
    # 1. 文字替换 (SIMPEC -> SUNTERRA)
    if debug:
        print("   [1/10] 文字替换...")
    stats['text_replaced'] = apply_text_replacement(doc_path, debug=debug)
    
    # 2. Logo 替换
    if debug:
        print("   [2/10] Logo 替换...")
    stats['logos_replaced'] = apply_logo_replacement(doc_path, debug=debug)
    
    # 3. 邮箱替换
    if debug:
        print("   [3/10] 邮箱替换...")
    stats['emails_replaced'] = apply_email_replacement(doc_path, debug=debug)
    
    # 4. 颜色调整
    if debug:
        print("   [4/10] 颜色调整...")
    stats['colors_adjusted'] = apply_color_adjustment(doc_path, debug=debug)
    
    # 5. 表格背景色替换
    if debug:
        print("   [5/10] 表格背景色替换...")
    stats['table_bg_replaced'] = apply_table_bg_replacement(doc_path, debug=debug)
    
    # 6. 签名处理
    if debug:
        print("   [6/10] 签名处理...")
    stats['signatures_processed'] = apply_signature_processing(doc_path, debug=debug)
    
    # 7. 格式标准化（字体、颜色）
    if debug:
        print("   [7/10] 格式标准化...")
    format_stats = apply_format_standardization(doc_path, debug=debug)
    stats['font_changes'] = format_stats.get('font_changes', 0)
    stats['color_fixes'] = format_stats.get('color_fixes', 0)
    
    # 8. 页眉间距调整
    if debug:
        print("   [8/10] 页眉间距调整...")
    stats['header_spacing_adjusted'] = apply_header_spacing(doc_path, debug=debug)
    
    # 9. Bullet 缩进和文字颜色修复
    if debug:
        print("   [9/10] Bullet 缩进修复...")
    stats['bullets_fixed'] = apply_bullet_fix(doc_path, debug=debug)
    
    # 10. Bullet 符号颜色修复（numbering.xml）
    if debug:
        print("   [10/10] Bullet 符号颜色...")
    stats['numbering_colors_fixed'] = apply_numbering_color_fix(doc_path, debug=debug)
    
    return stats


def process_single_file():
    """处理单个文件"""
    print("="*80)
    print("🔄 重置并重新处理单个文档（完整流程）")
    print("="*80)
    
    print(f"\n📁 原始文件夹: {config.INPUT_FOLDER}")
    print(f"📁 输出文件夹: {config.OUTPUT_FOLDER}")
    
    # 列出可用文件
    if os.path.exists(config.INPUT_FOLDER):
        files = sorted([f for f in os.listdir(config.INPUT_FOLDER) 
                       if f.endswith('.docx') and not f.startswith('~$')])
        
        if files:
            print(f"\n📂 可用文件（共 {len(files)} 个）:")
            for i, f in enumerate(files[:10], 1):
                print(f"   {i:2d}. {f}")
            if len(files) > 10:
                print(f"   ... 还有 {len(files) - 10} 个文件")
    
    print(f"\n请输入要重置的文件名（不需要加.docx）:")
    filename = input("\n➤ ").strip()
    
    if not filename:
        print("\n❌ 文件名不能为空")
        return
    
    # 自动添加.docx后缀
    if not filename.endswith('.docx'):
        filename = filename + '.docx'
    
    original_path = os.path.join(config.INPUT_FOLDER, filename)
    new_path = os.path.join(config.OUTPUT_FOLDER, filename)
    
    if not os.path.exists(original_path):
        print(f"\n❌ 原始文件不存在: {filename}")
        return
    
    print(f"\n⚠️  这将用原始文件覆盖 NEW 文件夹中的文件，并执行完整处理")
    print(f"处理步骤：")
    print(f"  1. 文字替换 (SIMPEC -> SUNTERRA)")
    print(f"  2. Logo 替换")
    print(f"  3. 邮箱替换")
    print(f"  4. 颜色调整")
    print(f"  5. 表格背景色替换")
    print(f"  6. 签名处理")
    print(f"  7. 格式标准化（字体、颜色）")
    print(f"  8. 空白页删除")
    print(f"  9. 页眉间距调整")
    print(f"\n确认继续？(y/n): ", end="")
    
    choice = input().strip().lower()
    if choice not in ['y', 'yes', '是']:
        print("\n❌ 已取消")
        return
    
    print(f"\n{'='*80}")
    print("🔄 开始处理...")
    print(f"{'='*80}\n")
    
    try:
        # 步骤 0: 复制文件
        print("步骤 0: 从原始文件夹复制...")
        shutil.copy2(original_path, new_path)
        print(f"   ✅ 已复制\n")
        
        # 执行完整处理
        stats = process_document(new_path, debug=True)
        
        print(f"\n{'='*80}")
        print(f"✅ 处理完成: {filename}")
        print(f"{'='*80}")
        print(f"\n📊 处理统计:")
        print(f"   文字替换: {stats['text_replaced']}")
        print(f"   Logo 替换: {stats['logos_replaced']}")
        print(f"   邮箱替换: {stats['emails_replaced']}")
        print(f"   颜色调整: {stats['colors_adjusted']}")
        print(f"   表格背景: {stats['table_bg_replaced']}")
        print(f"   签名处理: {stats['signatures_processed']}")
        print(f"   字体修改: {stats['font_changes']}")
        print(f"   颜色修复: {stats['color_fixes']}")
        print(f"   页眉间距: {stats['header_spacing_adjusted']}")
        print(f"   Bullet修复: {stats['bullets_fixed']}")
        print(f"{'='*80}\n")
        
    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()


def process_all_files():
    """批量处理所有文件"""
    print("="*80)
    print("🔄 批量重置并重新处理所有文档（完整流程）")
    print("="*80)
    
    print(f"\n📁 原始文件夹: {config.INPUT_FOLDER}")
    print(f"📁 输出文件夹: {config.OUTPUT_FOLDER}")
    
    if not os.path.exists(config.INPUT_FOLDER):
        print(f"\n❌ 原始文件夹不存在: {config.INPUT_FOLDER}")
        return
    
    # 获取所有文件
    files = sorted([f for f in os.listdir(config.INPUT_FOLDER) 
                   if f.endswith('.docx') and not f.startswith('~$')])
    
    if not files:
        print(f"\n⚠️ 未找到任何 .docx 文件")
        return
    
    print(f"\n📊 找到 {len(files)} 个文件")
    
    # 确认处理
    print(f"\n⚠️  这将用原始文件覆盖 NEW 文件夹中的所有文件，并执行完整处理")
    print(f"处理步骤：文字替换 → Logo → 邮箱 → 颜色 → 表格 → 签名 → 格式 → 空白页 → 页眉间距")
    print(f"\n确认继续？(y/n): ", end="")
    
    choice = input().strip().lower()
    if choice not in ['y', 'yes', '是']:
        print("\n❌ 已取消")
        return
    
    print(f"\n{'='*80}")
    print("🔄 开始批量处理...")
    print(f"{'='*80}\n")
    
    success_count = 0
    error_count = 0
    
    # 总计统计
    totals = {
        'text_replaced': 0,
        'logos_replaced': 0,
        'emails_replaced': 0,
        'colors_adjusted': 0,
        'table_bg_replaced': 0,
        'signatures_processed': 0,
        'font_changes': 0,
        'color_fixes': 0,
        'header_spacing_adjusted': 0,
        'bullets_fixed': 0,
    }
    
    for i, filename in enumerate(files, 1):
        original_path = os.path.join(config.INPUT_FOLDER, filename)
        new_path = os.path.join(config.OUTPUT_FOLDER, filename)
        
        print(f"[{i}/{len(files)}] {filename}")
        
        try:
            # 复制
            shutil.copy2(original_path, new_path)
            
            # 完整处理
            stats = process_document(new_path, debug=False)
            
            # 累加统计
            for key in totals:
                totals[key] += stats.get(key, 0)
            
            # 简要输出
            print(f"   ✅ 文字:{stats['text_replaced']} | Logo:{stats['logos_replaced']} | "
                  f"邮箱:{stats['emails_replaced']} | 字体:{stats['font_changes']}")
            success_count += 1
            
        except Exception as e:
            print(f"   ❌ 错误: {e}")
            error_count += 1
    
    print(f"\n{'='*80}")
    print(f"✅ 批量处理完成!")
    print(f"{'='*80}")
    print(f"成功: {success_count} 个文件")
    print(f"失败: {error_count} 个文件")
    print(f"\n📊 总计统计:")
    print(f"   文字替换: {totals['text_replaced']}")
    print(f"   Logo 替换: {totals['logos_replaced']}")
    print(f"   邮箱替换: {totals['emails_replaced']}")
    print(f"   颜色调整: {totals['colors_adjusted']}")
    print(f"   表格背景: {totals['table_bg_replaced']}")
    print(f"   签名处理: {totals['signatures_processed']}")
    print(f"   字体修改: {totals['font_changes']}")
    print(f"   颜色修复: {totals['color_fixes']}")
    print(f"   页眉间距: {totals['header_spacing_adjusted']}")
    print(f"   Bullet修复: {totals['bullets_fixed']}")
    print(f"{'='*80}\n")


def main():
    """主函数"""
    if len(sys.argv) > 1:
        mode = sys.argv[1].lower()
        if mode in ['all', 'batch', '批量']:
            process_all_files()
        elif mode in ['single', 'one', '单个']:
            process_single_file()
        else:
            print(f"❌ 未知模式: {mode}")
            print("\n用法:")
            print("  python3 reset_and_reprocess.py all     # 批量处理")
            print("  python3 reset_and_reprocess.py single  # 单个处理")
    else:
        # 交互式选择
        print("="*80)
        print("🔄 完整重置并重新处理工具")
        print("="*80)
        print("\n这个工具会:")
        print("  1. 从 original 文件夹复制文件（保留原始样式）")
        print("  2. 执行完整处理流程：")
        print("     - 文字替换 (SIMPEC -> SUNTERRA)")
        print("     - Logo 替换")
        print("     - 邮箱替换")
        print("     - 颜色调整（深蓝 -> 黑）")
        print("     - 表格背景色替换")
        print("     - 签名处理")
        print("     - 格式标准化（字体 Arial、颜色黑色）")
        print("     - 空白页删除")
        print("     - 页眉间距调整")
        print("\n不会改变的内容:")
        print("  - 原始样式结构（1.0 Heading, 1.1 Bullet 等）")
        print("  - 编号格式")
        print("  - 缩进结构")
        
        print("\n请选择:")
        print("  1. 批量处理所有文件")
        print("  2. 处理单个文件")
        
        choice = input("\n选择 (1/2): ").strip()
        
        if choice == "1":
            process_all_files()
        elif choice == "2":
            process_single_file()
        else:
            print("\n❌ 无效选择")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n⚠️ 用户中断")
    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()
