"""
修复 numbering.xml 中 bullet 符号的颜色
将 SIMPEC 蓝色改为黑色
"""
import zipfile
import os
import shutil
import re


# SIMPEC 蓝色
OLD_COLORS = ['164F90', '44546A']
# 黑色
NEW_COLOR = '000000'


def fix_numbering_colors(doc_path, debug=False):
    """
    修复文档 numbering.xml 中的 bullet 符号颜色
    
    Args:
        doc_path: 文档路径
        debug: 调试模式
        
    Returns:
        int: 修复的颜色数量
    """
    # 创建临时文件
    temp_path = doc_path + '.tmp'
    
    fixed_count = 0
    
    try:
        with zipfile.ZipFile(doc_path, 'r') as zip_read:
            with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as zip_write:
                for item in zip_read.namelist():
                    data = zip_read.read(item)
                    
                    # 修改 numbering.xml
                    if item == 'word/numbering.xml':
                        content = data.decode('utf-8')
                        
                        for old_color in OLD_COLORS:
                            # 替换颜色值（不区分大小写）
                            pattern = re.compile(
                                r'(<w:color[^>]*w:val=")' + old_color + r'(")',
                                re.IGNORECASE
                            )
                            new_content, count = pattern.subn(r'\g<1>' + NEW_COLOR + r'\2', content)
                            if count > 0:
                                fixed_count += count
                                if debug:
                                    print(f"   numbering.xml: {old_color} -> {NEW_COLOR} ({count}处)")
                                content = new_content
                        
                        data = content.encode('utf-8')
                    
                    # 修改 styles.xml
                    elif item == 'word/styles.xml':
                        content = data.decode('utf-8')
                        
                        for old_color in OLD_COLORS:
                            pattern = re.compile(
                                r'(<w:color[^>]*w:val=")' + old_color + r'(")',
                                re.IGNORECASE
                            )
                            new_content, count = pattern.subn(r'\g<1>' + NEW_COLOR + r'\2', content)
                            if count > 0:
                                fixed_count += count
                                if debug:
                                    print(f"   styles.xml: {old_color} -> {NEW_COLOR} ({count}处)")
                                content = new_content
                        
                        data = content.encode('utf-8')
                    
                    zip_write.writestr(item, data)
        
        # 替换原文件
        if fixed_count > 0:
            os.replace(temp_path, doc_path)
        else:
            os.remove(temp_path)
            
    except Exception as e:
        if os.path.exists(temp_path):
            os.remove(temp_path)
        raise e
    
    return fixed_count
