"""
证书文件专用处理器
用于处理 Excavation and Penetration Certificate 等特殊文件

功能：
1. 替换所有旧 logo 为公司 logo（POWERCHINA+SEPD、SIMPEC）
2. 表格填充色改为白色
3. Logo 尺寸: 2.69 x 1.62 cm
"""
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm
import zipfile
import os
import io
import shutil
from PIL import Image
import math


def calculate_similarity(img1, img2):
    """计算两个图片的相似度 (RMS差异)，值越小越相似"""
    try:
        size = (100, 100)
        i1 = img1.convert('RGB').resize(size, Image.LANCZOS)
        i2 = img2.convert('RGB').resize(size, Image.LANCZOS)
        
        pixels1 = list(i1.getdata())
        pixels2 = list(i2.getdata())
        
        diff_sum = 0
        for p1, p2 in zip(pixels1, pixels2):
            diff_sum += sum((a - b) ** 2 for a, b in zip(p1, p2))
        
        return math.sqrt(diff_sum / (len(pixels1) * 3))
    except:
        return 999


def has_powerchina_colors(img):
    """检查是否包含 POWERCHINA 的特征颜色（红色+深蓝色）"""
    try:
        img = img.convert('RGB')
        pixels = list(img.getdata())
        
        red_count = 0
        dark_blue_count = 0
        
        for r, g, b in pixels:
            if r > 180 and g < 80 and b < 80:
                red_count += 1
            if r < 80 and g < 80 and b > 100:
                dark_blue_count += 1
        
        total = len(pixels)
        return (red_count / total > 0.005) and (dark_blue_count / total > 0.005)
    except:
        return False


def has_simpec_colors(img):
    """检查是否包含 SIMPEC 的特征颜色"""
    try:
        img = img.convert('RGB')
        pixels = list(img.getdata())
        
        blue_count = 0
        
        for r, g, b in pixels:
            if 10 < r < 50 and 60 < g < 100 and 120 < b < 180:
                blue_count += 1
        
        total = len(pixels)
        return blue_count / total > 0.01
    except:
        return False


def is_company_logo(img, new_logo):
    """检查是否已经是公司 logo"""
    sim = calculate_similarity(img, new_logo)
    return sim < 50


def replace_logos_in_docx(doc_path, new_logo_path, target_width_cm=2.69, target_height_cm=1.62, debug=False):
    """
    通过替换 docx 内部图片文件来替换 logo，同时修改 XML 中的显示尺寸
    
    Args:
        doc_path: 文档路径
        new_logo_path: 新 logo 路径
        target_width_cm: 目标宽度（厘米）
        target_height_cm: 目标高度（厘米）
        debug: 调试模式
    
    Returns:
        int: 替换的 logo 数量
    """
    import re
    
    new_logo = Image.open(new_logo_path)
    temp_path = doc_path + '.tmp'
    replaced_count = 0
    replaced_images = []  # 记录被替换的图片名
    
    # 计算目标像素尺寸（假设 96 DPI）
    dpi = 96
    target_width_px = int(target_width_cm / 2.54 * dpi)
    target_height_px = int(target_height_cm / 2.54 * dpi)
    
    # 计算目标 EMU 尺寸 (914400 EMU = 1 inch = 2.54 cm)
    target_width_emu = int(target_width_cm / 2.54 * 914400)
    target_height_emu = int(target_height_cm / 2.54 * 914400)
    
    with zipfile.ZipFile(doc_path, 'r') as zip_read:
        with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as zip_write:
            for item in zip_read.namelist():
                data = zip_read.read(item)
                
                if item.startswith('word/media/'):
                    try:
                        img = Image.open(io.BytesIO(data))
                        img_name = os.path.basename(item)
                        
                        # 跳过已经是公司 logo 的图片
                        if is_company_logo(img, new_logo):
                            if debug:
                                print(f"   ✅ 保留公司 logo: {item}")
                            
                            # 调整已有公司 logo 的尺寸
                            ext = os.path.splitext(item)[1].lower()
                            img_format = 'PNG' if ext == '.png' else 'JPEG'
                            
                            resized = new_logo.copy().resize((target_width_px, target_height_px), Image.LANCZOS)
                            
                            img_buffer = io.BytesIO()
                            if img_format == 'JPEG':
                                resized = resized.convert('RGB')
                            resized.save(img_buffer, format=img_format, quality=95)
                            data = img_buffer.getvalue()
                            
                            replaced_images.append(img_name)
                            zip_write.writestr(item, data)
                            continue
                        
                        # 检查是否是要替换的 logo
                        is_powerchina = has_powerchina_colors(img)
                        is_simpec = has_simpec_colors(img)
                        
                        if is_powerchina or is_simpec:
                            logo_type = "POWERCHINA+SEPD" if is_powerchina else "SIMPEC"
                            if debug:
                                print(f"   🔄 替换 {item} ({logo_type}) -> {target_width_cm}x{target_height_cm}cm")
                            
                            ext = os.path.splitext(item)[1].lower()
                            img_format = 'PNG' if ext == '.png' else 'JPEG'
                            
                            # 使用目标尺寸
                            new_img = new_logo.copy().resize((target_width_px, target_height_px), Image.LANCZOS)
                            
                            img_buffer = io.BytesIO()
                            if img_format == 'JPEG':
                                new_img = new_img.convert('RGB')
                            new_img.save(img_buffer, format=img_format, quality=95)
                            data = img_buffer.getvalue()
                            
                            replaced_count += 1
                            replaced_images.append(img_name)
                        else:
                            if debug:
                                print(f"   ⏭️ 跳过: {item} ({img.size})")
                    except Exception as e:
                        if debug:
                            print(f"   ⚠️ 无法处理 {item}: {e}")
                
                zip_write.writestr(item, data)
    
    os.replace(temp_path, doc_path)
    
    # 第二步：修改 document.xml 中对应图片的显示尺寸
    if replaced_images:
        _update_image_extents(doc_path, replaced_images, target_width_emu, target_height_emu, debug)
    
    return replaced_count


def _update_image_extents(doc_path, image_names, width_emu, height_emu, debug=False):
    """更新 document.xml 中图片的显示尺寸"""
    import re
    
    temp_path = doc_path + '.tmp'
    
    with zipfile.ZipFile(doc_path, 'r') as zip_read:
        with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as zip_write:
            for item in zip_read.namelist():
                data = zip_read.read(item)
                
                if item == 'word/document.xml':
                    content = data.decode('utf-8')
                    
                    # 对于每个被替换的图片，找到并更新其 extent
                    for img_name in image_names:
                        # 构建匹配模式：找到包含这个图片引用的 drawing 元素
                        # 图片在 XML 中以 r:embed="rIdX" 形式引用
                        # 我们需要找到对应的 wp:extent 并更新
                        
                        # 简化处理：直接搜索图片名并更新附近的 extent
                        pattern = re.compile(
                            r'(<a:blip[^>]*r:embed="[^"]*"[^>]*/>[^<]*</a:blip>.*?<wp:extent\s+cx=")(\d+)("\s+cy=")(\d+)(")',
                            re.DOTALL
                        )
                        
                    # 更通用的方法：更新所有图片（非checkbox的）的尺寸到目标值
                    # 只更新大于 1cm 的图片（排除小复选框）
                    def replace_extent(match):
                        cx = int(match.group(2))
                        cy = int(match.group(4))
                        # 只修改大图片（原尺寸 > 1cm）
                        if cx > 360000 and cy > 360000:  # ~1cm
                            return f'{match.group(1)}{width_emu}{match.group(3)}{height_emu}{match.group(5)}'
                        return match.group(0)
                    
                    pattern = re.compile(r'(<wp:extent\s+cx=")(\d+)("\s+cy=")(\d+)(")')
                    content = pattern.sub(replace_extent, content)
                    
                    data = content.encode('utf-8')
                
                zip_write.writestr(item, data)
    
    os.replace(temp_path, doc_path)
    
    if debug:
        print(f"   📐 已更新图片显示尺寸为 {width_emu/914400*2.54:.2f}x{height_emu/914400*2.54:.2f}cm")


def set_table_fill_white(doc):
    """将表格所有单元格填充色改为白色"""
    count = 0
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                tc = cell._tc
                tcPr = tc.get_or_add_tcPr()
                
                existing_shd = tcPr.find(qn('w:shd'))
                if existing_shd is not None:
                    tcPr.remove(existing_shd)
                
                shd = OxmlElement('w:shd')
                shd.set(qn('w:val'), 'clear')
                shd.set(qn('w:color'), 'auto')
                shd.set(qn('w:fill'), 'FFFFFF')
                tcPr.append(shd)
                count += 1
    
    return count


def process_certificate(doc_path, from_original=True, debug=False):
    """
    处理证书文件
    
    Args:
        doc_path: 文档路径
        from_original: 是否先从原始文件复制
        debug: 调试模式
    
    Returns:
        dict: 处理统计
    """
    import config
    
    stats = {
        'logos_replaced': 0,
        'cells_whitened': 0,
    }
    
    # 从原始文件复制
    if from_original:
        filename = os.path.basename(doc_path)
        orig_path = os.path.join(config.INPUT_FOLDER, filename)
        if os.path.exists(orig_path):
            shutil.copy2(orig_path, doc_path)
            if debug:
                print(f"   从原始文件复制")
    
    # 1. 替换 logo（尺寸 2.69 x 1.62 cm）
    if debug:
        print("   [1/2] 替换 logo...")
    stats['logos_replaced'] = replace_logos_in_docx(
        doc_path, 
        config.NEW_LOGO_PATH,
        target_width_cm=2.69,
        target_height_cm=1.62,
        debug=debug
    )
    
    # 2. 表格填充色改为白色
    if debug:
        print("   [2/2] 表格填充色改白...")
    doc = Document(doc_path)
    stats['cells_whitened'] = set_table_fill_white(doc)
    doc.save(doc_path)
    
    if debug:
        print(f"\n   📊 统计:")
        print(f"      Logo 替换: {stats['logos_replaced']}")
        print(f"      单元格改白: {stats['cells_whitened']}")
    
    return stats


if __name__ == "__main__":
    import sys
    import config
    
    filename = "Excavation and Penetration Certificate.docx"
    
    if len(sys.argv) > 1:
        filename = sys.argv[1]
        if not filename.endswith('.docx'):
            filename += '.docx'
    
    doc_path = f"{config.OUTPUT_FOLDER}/{filename}"
    
    print(f"处理: {filename}")
    print("="*60)
    
    stats = process_certificate(doc_path, debug=True)
