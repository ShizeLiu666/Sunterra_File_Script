"""
Excel 文件处理工具 - SIMPEC → SUNTERRA
策略: 使用 openpyxl 读取和处理 Excel，保留原有格式
"""
from openpyxl import load_workbook


def replace_text_in_excel(excel_path, old_text="SIMPEC", new_text="SUNTERRA", debug=False):
    """
    在 Excel 文件中替换文本
    
    处理所有 sheets 中的所有单元格，替换包含指定文本的内容
    支持大小写变体匹配
    
    Args:
        excel_path: Excel 文件路径
        old_text: 旧文本（默认 "SIMPEC"）
        new_text: 新文本（默认 "SUNTERRA"）
        debug: 是否打印调试信息
    
    Returns:
        replace_count: 替换的单元格数量
    """
    wb = load_workbook(excel_path)
    replace_count = 0
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        sheet_count = 0
        
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    # 检查是否包含目标文本（大小写不敏感）
                    if old_text.upper() in cell.value.upper():
                        # 替换所有大小写变体
                        new_val = cell.value
                        
                        # 替换常见的大小写形式
                        new_val = new_val.replace(old_text.upper(), new_text.upper())  # SIMPEC → SUNTERRA
                        new_val = new_val.replace(old_text.capitalize(), new_text.capitalize())  # Simpec → Sunterra
                        new_val = new_val.replace(old_text.lower(), new_text.lower())  # simpec → sunterra
                        
                        if new_val != cell.value:
                            cell.value = new_val
                            replace_count += 1
                            sheet_count += 1
        
        if debug and sheet_count > 0:
            print(f"   📊 Sheet '{sheet_name}': {sheet_count} 处")
    
    # 保存
    wb.save(excel_path)
    
    return replace_count


def process_excel_file(excel_path, old_text="SIMPEC", new_text="SUNTERRA", debug=False):
    """
    处理单个 Excel 文件
    
    这是一个便捷函数，与 replace_text_in_excel 功能相同
    
    Args:
        excel_path: Excel 文件路径
        old_text: 旧文本（默认 "SIMPEC"）
        new_text: 新文本（默认 "SUNTERRA"）
        debug: 是否打印调试信息
    
    Returns:
        replace_count: 替换的单元格数量
    """
    return replace_text_in_excel(excel_path, old_text, new_text, debug)
