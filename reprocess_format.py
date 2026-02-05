#!/usr/bin/env python3
"""
批量重新处理文档格式（修复版）
修复目录引导符（点点点）问题
"""

import os
import sys
from tools.format_standardizer import standardize_format
import config

def reprocess_all_documents():
    """批量重新处理所有文档"""
    print("="*80)
    print("🔄 批量重新处理文档格式（修复目录引导符）")
    print("="*80)
    
    output_folder = config.OUTPUT_FOLDER
    print(f"\n📁 输出文件夹: {output_folder}")
    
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
    print(f"\n⚠️  这将重新处理所有文件，保留目录格式")
    print(f"确认继续？(y/n): ", end="")
    
    choice = input().strip().lower()
    if choice not in ['y', 'yes', '是']:
        print("\n❌ 已取消")
        return
    
    print(f"\n{'='*80}")
    print("🔄 开始处理...")
    print(f"{'='*80}\n")
    
    success_count = 0
    error_count = 0
    
    for i, filename in enumerate(files, 1):
        doc_path = os.path.join(output_folder, filename)
        print(f"[{i}/{len(files)}] {filename}")
        
        try:
            stats = standardize_format(doc_path, debug=False)
            print(f"   ✅ 完成 - 字体:{stats['font_changes']} | "
                  f"颜色:{stats.get('color_fixes', 0)} | "
                  f"缩进:{stats.get('indent_fixes', 0)}")
            success_count += 1
        except Exception as e:
            print(f"   ❌ 错误: {e}")
            error_count += 1
    
    print(f"\n{'='*80}")
    print(f"✅ 批量处理完成!")
    print(f"{'='*80}")
    print(f"成功: {success_count} 个文件")
    print(f"失败: {error_count} 个文件")
    print(f"{'='*80}\n")


def reprocess_single_file():
    """处理单个文件"""
    print("="*80)
    print("🔄 重新处理单个文档格式")
    print("="*80)
    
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
    
    print(f"\n请输入要处理的文件名（不需要加.docx）:")
    filename = input("\n➤ ").strip()
    
    if not filename:
        print("\n❌ 文件名不能为空")
        return
    
    # 自动添加.docx后缀
    if not filename.endswith('.docx'):
        filename = filename + '.docx'
    
    doc_path = os.path.join(output_folder, filename)
    
    if not os.path.exists(doc_path):
        print(f"\n❌ 文件不存在: {filename}")
        return
    
    print(f"\n🔄 正在处理...")
    
    try:
        stats = standardize_format(doc_path, debug=True)
        print(f"\n✅ 处理完成!")
        print(f"\n📊 统计信息:")
        print(f"   字体修改: {stats['font_changes']}")
        print(f"   颜色修复: {stats.get('color_fixes', 0)}")
        print(f"   缩进修复: {stats.get('indent_fixes', 0)}")
        print(f"   对齐修复: {stats.get('alignment_fixes', 0)}")
        print(f"   样式保留: {stats.get('style_preserved', 0)}")
    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()


def main():
    """主函数"""
    if len(sys.argv) > 1:
        mode = sys.argv[1].lower()
        if mode in ['all', 'batch', '批量']:
            reprocess_all_documents()
        elif mode in ['single', 'one', '单个']:
            reprocess_single_file()
        else:
            print(f"❌ 未知模式: {mode}")
            print("\n用法:")
            print("  python3 reprocess_format.py all     # 批量处理")
            print("  python3 reprocess_format.py single  # 单个处理")
    else:
        # 交互式选择
        print("="*80)
        print("🔄 重新处理文档格式工具")
        print("="*80)
        print("\n请选择:")
        print("  1. 批量处理所有文件")
        print("  2. 处理单个文件")
        
        choice = input("\n选择 (1/2): ").strip()
        
        if choice == "1":
            reprocess_all_documents()
        elif choice == "2":
            reprocess_single_file()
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
