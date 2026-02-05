#!/usr/bin/env python3
"""
标题系统设置助手
帮助配置多级标题编号系统
"""

import os
import sys

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(CURRENT_DIR)
sys.path.insert(0, CURRENT_DIR)

from tools.multilevel_list_config import print_multilevel_list_instructions


def main():
    print("="*80)
    print("多级标题编号系统配置助手")
    print("="*80)
    
    print("\n当前状态：")
    print("✅ format_standardizer.py 已支持：")
    print("   - 自动识别手打编号（1, 1.1, 1.1.1 格式）")
    print("   - 自动转换为 Heading 1/2/3 样式")
    print("   - 设置标准缩进（H1=0cm, H2=0.5cm, H3=1.0cm）")
    
    print("\n⚠️  仍需在 Word 中手动配置：")
    print("   - 多级列表自动编号")
    print("   - 编号格式和重启规则")
    print("   - 制表位和悬挂缩进")
    
    print("\n" + "="*80)
    print("选项：")
    print("  1. 查看详细配置说明")
    print("  2. 测试文档标题转换（推荐先做这个）")
    print("  3. 退出")
    
    choice = input("\n请选择 (1/2/3): ").strip()
    
    if choice == "1":
        print_multilevel_list_instructions()
    
    elif choice == "2":
        print("\n" + "="*80)
        print("测试标题转换")
        print("="*80)
        
        import config
        from tools.format_standardizer import standardize_format
        
        output_folder = config.OUTPUT_FOLDER
        
        # 列出文件
        files = sorted([f for f in os.listdir(output_folder) 
                       if f.endswith('.docx') and not f.startswith('~$')])
        
        if files:
            print(f"\n可用文件（前10个）:")
            for i, f in enumerate(files[:10], 1):
                print(f"   {i}. {f}")
        
        print(f"\n请输入要测试的文件名（不需要.docx）:")
        filename = input("➤ ").strip()
        
        if not filename:
            print("已取消")
            return
        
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
            print(f"\n📊 转换统计:")
            print(f"   转换为 Heading 样式: {stats['heading_style_fixes']} 个段落")
            print(f"   字体修改: {stats['font_changes']}")
            print(f"   缩进修复: {stats['indent_fixes']}")
            print(f"   对齐修复: {stats['alignment_fixes']}")
            
            if stats['heading_style_fixes'] > 0:
                print(f"\n✅ 已将手打编号转换为 Heading 样式")
                print(f"📝 下一步：在 Word 中打开文档，配置多级列表编号")
                print(f"   （选项1可查看详细配置说明）")
            else:
                print(f"\n⚠️  未发现需要转换的手打编号")
                print(f"   文档可能已使用 Heading 样式")
            
        except Exception as e:
            print(f"\n❌ 错误: {e}")
            import traceback
            traceback.print_exc()
    
    elif choice == "3":
        print("\n已退出")
    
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
