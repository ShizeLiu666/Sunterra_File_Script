"""
签名图片收集工具 V4
扫描所有文档，从签名表格中提取签名图片，保存到 Reference_Signatures 文件夹

V4 更新: 
- 支持两种图片存储格式：标准 a:blip 格式和 VML v:imagedata 格式
- 自动过滤太小的图片（小于 50x20 像素）
"""
import os
import hashlib
import io
from docx import Document
from PIL import Image as PILImage


# 最小尺寸过滤（避免收集字母碎片）
MIN_WIDTH = 50
MIN_HEIGHT = 20


def find_signature_rows_in_table(table):
    """
    在表格中找到 "Signature" 行
    
    Returns:
        [(row_index, row), ...]: 包含 Signature 的行
    """
    signature_rows = []
    
    for i, row in enumerate(table.rows):
        if row.cells:
            first_cell_text = row.cells[0].text.strip().lower()
            if 'signature' in first_cell_text:
                signature_rows.append((i, row))
    
    return signature_rows


def has_signature_content(table):
    """检查表格是否包含签名相关内容"""
    for row in table.rows:
        for cell in row.cells:
            if 'signature' in cell.text.strip().lower():
                return True
    return False


def extract_images_from_cell(cell, doc):
    """
    从单元格中提取所有图片（支持 blip 和 VML 两种格式）
    
    Args:
        cell: 单元格对象
        doc: Document 对象
    
    Returns:
        [(image_bytes, image_ext, width, height), ...]: 图片列表
    """
    images = []
    found_rIds = set()  # 避免重复
    
    # 遍历单元格的所有 XML 元素
    for elem in cell._tc.iter():
        tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        
        rId = None
        
        # 方式1: 标准 blip 格式 (a:blip)
        if tag_name == 'blip':
            for attr_name, attr_value in elem.attrib.items():
                if 'embed' in attr_name:
                    rId = attr_value
                    break
        
        # 方式2: VML 格式 (v:imagedata)
        elif tag_name == 'imagedata':
            for attr_name, attr_value in elem.attrib.items():
                if attr_name.endswith('}id') or 'id' in attr_name.lower():
                    rId = attr_value
                    break
        
        # 如果找到了图片引用
        if rId and rId not in found_rIds:
            found_rIds.add(rId)
            try:
                if rId in doc.part.rels:
                    rel = doc.part.rels[rId]
                    if hasattr(rel, 'target_part') and rel.target_part and not rel.is_external:
                        image_bytes = rel.target_part.blob
                        
                        # 获取图片尺寸
                        try:
                            img = PILImage.open(io.BytesIO(image_bytes))
                            width, height = img.size
                        except:
                            width, height = 0, 0
                        
                        # 确定图片格式
                        content_type = rel.target_part.content_type
                        if 'png' in content_type:
                            ext = 'png'
                        elif 'jpeg' in content_type or 'jpg' in content_type:
                            ext = 'jpg'
                        elif 'gif' in content_type:
                            ext = 'gif'
                        else:
                            ext = 'png'
                        images.append((image_bytes, ext, width, height))
            except:
                pass
    
    return images


def extract_signatures_from_document(doc_path, doc, min_width=MIN_WIDTH, min_height=MIN_HEIGHT):
    """
    从文档中提取签名图片
    
    Args:
        doc_path: 文档路径
        doc: Document 对象
        min_width: 最小宽度（像素）
        min_height: 最小高度（像素）
    
    Returns:
        [(image_bytes, ext, source_info, width, height), ...]: 签名图片列表
    """
    signatures = []
    filename = os.path.basename(doc_path)
    
    for table_idx, table in enumerate(doc.tables):
        # 找到所有包含 Signature 的行
        sig_rows = find_signature_rows_in_table(table)
        
        for row_idx, sig_row in sig_rows:
            # 遍历该行的所有单元格（跳过第一个，通常是 "Signature" 标签）
            for cell_idx, cell in enumerate(sig_row.cells):
                # 跳过第一列（Signature 标签）
                if cell_idx == 0:
                    continue
                
                images = extract_images_from_cell(cell, doc)
                for img_bytes, ext, width, height in images:
                    # 过滤太小的图片
                    if width >= min_width and height >= min_height:
                        source_info = f"{filename}_table{table_idx+1}_row{row_idx+1}_cell{cell_idx+1}"
                        signatures.append((img_bytes, ext, source_info, width, height))
    
    return signatures


def compute_image_hash(image_bytes):
    """计算图片的 MD5 哈希，用于去重"""
    return hashlib.md5(image_bytes).hexdigest()[:12]


def collect_signatures_from_folder(input_folder, output_folder, min_width=MIN_WIDTH, min_height=MIN_HEIGHT, debug=False):
    """
    从文件夹中收集所有签名图片
    
    Args:
        input_folder: 输入文件夹路径
        output_folder: 输出文件夹路径
        min_width: 最小宽度（像素）
        min_height: 最小高度（像素）
        debug: 是否打印调试信息
    
    Returns:
        dict: 统计信息
    """
    # 确保输出文件夹存在
    os.makedirs(output_folder, exist_ok=True)
    
    # 获取所有文件
    all_files = [f for f in os.listdir(input_folder) if f.endswith('.docx') and not f.startswith('~$')]
    all_files.sort()
    
    # 收集所有签名
    all_signatures = []  # [(image_bytes, ext, source_info, hash), ...]
    files_with_signatures = []
    files_with_sig_table_no_img = []
    seen_hashes = set()  # 用于去重
    
    for i, filename in enumerate(all_files, 1):
        file_path = os.path.join(input_folder, filename)
        
        try:
            doc = Document(file_path)
            
            # 检查是否有包含 Signature 的表格
            has_sig_content = any(has_signature_content(t) for t in doc.tables)
            
            if has_sig_content:
                signatures = extract_signatures_from_document(file_path, doc, min_width, min_height)
                
                if signatures:
                    files_with_signatures.append((filename, len(signatures)))
                    if debug:
                        print(f"[{i}/{len(all_files)}] ✅ {filename}")
                        print(f"   └─ 发现 {len(signatures)} 个签名图片")
                    
                    for sig_bytes, ext, source, width, height in signatures:
                        img_hash = compute_image_hash(sig_bytes)
                        if img_hash not in seen_hashes:
                            seen_hashes.add(img_hash)
                            all_signatures.append((sig_bytes, ext, source, img_hash))
                            if debug:
                                print(f"      📏 {width}x{height} px - {source}")
                                print(f"         ✅ 已收集")
                else:
                    files_with_sig_table_no_img.append(filename)
                    if debug:
                        print(f"[{i}/{len(all_files)}] ⚠️ {filename}")
                        print(f"   └─ 有 Signature 表格但无图片")
            else:
                if debug:
                    print(f"[{i}/{len(all_files)}] ⏭️ {filename} (无 Signature 表格)")
                    
        except Exception as e:
            if debug:
                print(f"[{i}/{len(all_files)}] ❌ {filename}: {e}")
    
    # 保存所有唯一签名
    if all_signatures:
        for idx, (sig_bytes, ext, source, img_hash) in enumerate(all_signatures, 1):
            sig_filename = f"signature_{idx:03d}_{img_hash}.{ext}"
            sig_path = os.path.join(output_folder, sig_filename)
            
            with open(sig_path, 'wb') as f:
                f.write(sig_bytes)
    
    return {
        'total_files': len(all_files),
        'files_with_signatures': len(files_with_signatures),
        'files_with_sig_table_no_img': len(files_with_sig_table_no_img),
        'unique_signatures': len(all_signatures),
        'signature_files': [(f[0], f[1]) for f in files_with_signatures]
    }
