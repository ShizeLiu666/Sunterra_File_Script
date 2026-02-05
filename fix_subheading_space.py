#!/usr/bin/env python3
"""
修复 subheading 编号和文字之间缺少空格的问题
检查使用了 subheading 样式的段落，确保文本开头有空格
"""
import os
import sys
from docx import Document

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import config


def fix_subheading_spaces(doc_path, debug=False):
    """
    修复 subheading 样式段落中编号和文字之间缺少空格的问题
    
    检查样式名包含 "Subheading" 或 "Heading" 的段落，
    如果文本不以空格或 Tab 开头，则在开头添加空格
    """
    doc = Document(doc_path)
    fixed_count = 0
    
    for para in doc.paragraphs:
        # 检查是否是 subheading 样式（样式名包含 Subheading 或 Heading）
        style_name = para.style.name if para.style else ""
        
        # 匹配 "1.1 Subheading", "Heading 2" 等样式
        is_subheading = ('Subheading' in style_name or 
                         ('Heading' in style_name and style_name != 'Heading 1'))
        
        if not is_subheading:
            continue
        
        text = para.text
        if not text:
            continue
        
        # 如果文本不以空格或 Tab 开头，在第一个 run 前添加空格
        if not text.startswith(' ') and not text.startswith('\t'):
            if para.runs:
                old_text = para.runs[0].text
                para.runs[0].text = ' ' + old_text
                fixed_count += 1
                if debug:
                    print(f"  修复: \"{text[:40]}...\"")
    
    doc.save(doc_path)
    return fixed_count


def main():
    filename = input("输入文件名: ").strip()
    if not filename.endswith('.docx'):
        filename += '.docx'
    
    doc_path = os.path.join(config.OUTPUT_FOLDER, filename)
    
    if not os.path.exists(doc_path):
        print(f"❌ 文件不存在: {doc_path}")
        return
    
    print(f"\n处理: {filename}")
    fixed = fix_subheading_spaces(doc_path, debug=True)
    print(f"\n✅ 完成，修复了 {fixed} 处")


if __name__ == "__main__":
    main()
