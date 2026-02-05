#!/usr/bin/env python3
"""
恢复原始样式工具

问题：之前的处理把自定义样式改成了 Word 内置样式
  - 1.0 Heading -> Heading 1 (丢失了编号)
  - 1.1 Subheading -> Heading 2 (丢失了编号)

这个脚本把样式改回来
"""

import os
import sys
from docx import Document
import config


def restore_styles(doc_path, debug=False):
    """
    恢复原始样式
    
    Args:
        doc_path: 文档路径
        debug: 调试模式
        
    Returns:
        dict: 统计信息
    """
    doc = Document(doc_path)
    
    stats = {
        'heading1_restored': 0,
        'heading2_restored': 0,
        'total_paragraphs': len(doc.paragraphs)
    }
    
    # 样式映射：错误样式 -> 正确样式
    style_mapping = {
        'Heading 1': '1.0 Heading',
        'Heading 2': '1.1 Subheading',
    }
    
    # 检查文档是否有正确的样式定义
    available_styles = [s.name for s in doc.styles]
    
    if debug:
        print(f"   文档可用样式: {len(available_styles)} 个")
    
    # 检查目标样式是否存在
    for wrong_style, correct_style in style_mapping.items():
        if correct_style not in available_styles:
            if debug:
                print(f"   ⚠️ 样式 '{correct_style}' 不存在于文档中，跳过恢复")
            # 尝试从 original 文件复制样式
            continue
    
    # 恢复样式
    for para in doc.paragraphs:
        if not para.style:
            continue
            
        style_name = para.style.name
        
        if style_name in style_mapping:
            correct_style = style_mapping[style_name]
            
            # 检查正确样式是否存在
            if correct_style in available_styles:
                para.style = doc.styles[correct_style]
                
                if style_name == 'Heading 1':
                    stats['heading1_restored'] += 1
                elif style_name == 'Heading 2':
                    stats['heading2_restored'] += 1
                    
                if debug:
                    text = para.text.strip()[:40]
                    print(f"   ✅ {style_name} -> {correct_style}: \"{text}\"")
    
    # 保存
    if stats['heading1_restored'] > 0 or stats['heading2_restored'] > 0:
        doc.save(doc_path)
    
    return stats


def restore_styles_from_original(doc_path, original_path, debug=False):
    """
    从原始文档复制样式定义，然后恢复样式
    
    Args:
        doc_path: 目标文档路径
        original_path: 原始文档路径
        debug: 调试模式
        
    Returns:
        dict: 统计信息
    """
    # 读取原始文档的样式
    original_doc = Document(original_path)
    target_doc = Document(doc_path)
    
    stats = {
        'heading1_restored': 0,
        'heading2_restored': 0,
        'total_paragraphs': len(target_doc.paragraphs)
    }
    
    # 样式映射
    style_mapping = {
        'Heading 1': '1.0 Heading',
        'Heading 2': '1.1 Subheading',
    }
    
    # 获取原始文档的样式名
    original_styles = {s.name: s for s in original_doc.styles}
    target_styles = {s.name: s for s in target_doc.styles}
    
    if debug:
        print(f"   原始文档样式: {len(original_styles)} 个")
        print(f"   目标文档样式: {len(target_styles)} 个")
    
    # 恢复样式
    for para in target_doc.paragraphs:
        if not para.style:
            continue
            
        style_name = para.style.name
        
        if style_name in style_mapping:
            correct_style = style_mapping[style_name]
            
            # 检查正确样式是否在目标文档中存在
            if correct_style in target_styles:
                para.style = target_doc.styles[correct_style]
                
                if style_name == 'Heading 1':
                    stats['heading1_restored'] += 1
                elif style_name == 'Heading 2':
                    stats['heading2_restored'] += 1
                    
                if debug:
                    text = para.text.strip()[:40]
                    print(f"   ✅ {style_name} -> {correct_style}: \"{text}\"")
            elif debug:
                print(f"   ⚠️ 样式 '{correct_style}' 不存在于目标文档")
    
    # 保存
    if stats['heading1_restored'] > 0 or stats['heading2_restored'] > 0:
        target_doc.save(doc_path)
    
    return stats


def restore_single_file():
    """恢复单个文件的样式"""
    print("="*80)
    print("🔄 恢复文档样式")
    print("="*80)
    
    output_folder = config.OUTPUT_FOLDER
    original_folder = config.INPUT_FOLDER
    
    print(f"\n📁 输出文件夹: {output_folder}")
    print(f"📁 原始文件夹: {original_folder}")
    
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
    
    print(f"\n请输入要恢复的文件名（不需要加.docx）:")
    filename = input("\n➤ ").strip()
    
    if not filename:
        print("\n❌ 文件名不能为空")
        return
    
    # 自动添加.docx后缀
    if not filename.endswith('.docx'):
        filename = filename + '.docx'
    
    doc_path = os.path.join(output_folder, filename)
    original_path = os.path.join(original_folder, filename)
    
    if not os.path.exists(doc_path):
        print(f"\n❌ 文件不存在: {filename}")
        return
    
    print(f"\n🔄 正在恢复样式...")
    
    try:
        if os.path.exists(original_path):
            stats = restore_styles_from_original(doc_path, original_path, debug=True)
        else:
            print(f"⚠️ 原始文件不存在，使用文档内样式")
            stats = restore_styles(doc_path, debug=True)
            
        print(f"\n✅ 恢复完成!")
        print(f"\n📊 统计信息:")
        print(f"   Heading 1 -> 1.0 Heading: {stats['heading1_restored']} 个")
        print(f"   Heading 2 -> 1.1 Subheading: {stats['heading2_restored']} 个")
    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()


def restore_all_files():
    """批量恢复所有文件的样式"""
    print("="*80)
    print("🔄 批量恢复文档样式")
    print("="*80)
    
    output_folder = config.OUTPUT_FOLDER
    original_folder = config.INPUT_FOLDER
    
    print(f"\n📁 输出文件夹: {output_folder}")
    print(f"📁 原始文件夹: {original_folder}")
    
    if not os.path.exists(output_folder):
        print(f"\n❌ 文件夹不存在: {output_folder}")
        return
    
    # 获取所有文件
    files = sorted([f for f in os.listdir(output_folder) 
                   if f.endswith('.docx') and not f.startswith('~$')])
    
    if not files:
        print(f"\n⚠️ 未找到任何 .docx 文件")
        return
    
    print(f"\n📊 找到 {len(files)} 个文件")
    
    # 确认处理
    print(f"\n⚠️  这将恢复所有文件的样式")
    print(f"   Heading 1 -> 1.0 Heading")
    print(f"   Heading 2 -> 1.1 Subheading")
    print(f"\n确认继续？(y/n): ", end="")
    
    choice = input().strip().lower()
    if choice not in ['y', 'yes', '是']:
        print("\n❌ 已取消")
        return
    
    print(f"\n{'='*80}")
    print("🔄 开始恢复...")
    print(f"{'='*80}\n")
    
    total_h1 = 0
    total_h2 = 0
    success_count = 0
    error_count = 0
    
    for i, filename in enumerate(files, 1):
        doc_path = os.path.join(output_folder, filename)
        original_path = os.path.join(original_folder, filename)
        
        print(f"[{i}/{len(files)}] {filename}")
        
        try:
            if os.path.exists(original_path):
                stats = restore_styles_from_original(doc_path, original_path, debug=False)
            else:
                stats = restore_styles(doc_path, debug=False)
                
            total_h1 += stats['heading1_restored']
            total_h2 += stats['heading2_restored']
            
            if stats['heading1_restored'] > 0 or stats['heading2_restored'] > 0:
                print(f"   ✅ 恢复了 H1:{stats['heading1_restored']} | H2:{stats['heading2_restored']}")
            else:
                print(f"   ⏭️ 无需恢复")
            success_count += 1
        except Exception as e:
            print(f"   ❌ 错误: {e}")
            error_count += 1
    
    print(f"\n{'='*80}")
    print(f"✅ 批量恢复完成!")
    print(f"{'='*80}")
    print(f"成功: {success_count} 个文件")
    print(f"失败: {error_count} 个文件")
    print(f"总共恢复: H1={total_h1} | H2={total_h2}")
    print(f"{'='*80}\n")


def main():
    """主函数"""
    if len(sys.argv) > 1:
        mode = sys.argv[1].lower()
        if mode in ['all', 'batch', '批量']:
            restore_all_files()
        elif mode in ['single', 'one', '单个']:
            restore_single_file()
        else:
            print(f"❌ 未知模式: {mode}")
            print("\n用法:")
            print("  python3 restore_styles.py all     # 批量恢复")
            print("  python3 restore_styles.py single  # 单个恢复")
    else:
        # 交互式选择
        print("="*80)
        print("🔄 样式恢复工具")
        print("="*80)
        print("\n问题：之前的处理把自定义样式改成了 Word 内置样式")
        print("   - 1.0 Heading (带编号) -> Heading 1 (无编号)")
        print("   - 1.1 Subheading (带编号) -> Heading 2 (无编号)")
        print("\n这个工具可以恢复正确的样式")
        
        print("\n请选择:")
        print("  1. 批量恢复所有文件")
        print("  2. 恢复单个文件")
        
        choice = input("\n选择 (1/2): ").strip()
        
        if choice == "1":
            restore_all_files()
        elif choice == "2":
            restore_single_file()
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
