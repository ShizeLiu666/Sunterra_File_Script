"""
Logo 替换工具
策略: 直接替换图片 blob 数据，完全保留原有布局
"""
import os
import io
import math
from docx import Document
from PIL import Image as PILImage, ImageChops


def load_reference_images(folder_path):
    """加载参考 Logo 图片"""
    refs = []
    if not os.path.exists(folder_path):
        print(f"⚠️ 参考文件夹不存在: {folder_path}")
        return refs
    
    for fname in os.listdir(folder_path):
        try:
            img_path = os.path.join(folder_path, fname)
            img = PILImage.open(img_path).convert('RGB').resize((64, 64))
            refs.append(img)
        except Exception as e:
            print(f"⚠️ 加载参考图片失败 {fname}: {e}")
    
    return refs


def check_similarity(blob_data, ref_images, threshold=45):
    """检查图片是否与参考图片相似（RMS 算法）"""
    try:
        img_doc = PILImage.open(io.BytesIO(blob_data)).convert('RGB').resize((64, 64))
        for ref_img in ref_images:
            diff = ImageChops.difference(img_doc, ref_img)
            h = diff.histogram()
            sq = (value * ((idx % 256) ** 2) for idx, value in enumerate(h))
            rms = math.sqrt(sum(sq) / float(img_doc.size[0] * img_doc.size[1]))
            if rms < threshold:
                return True
    except:
        pass
    return False


def get_extent_element(run_element):
    """找到 wp:extent 元素"""
    for elem in run_element.iter():
        tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        if tag_name == 'extent':
            return elem
    return None


def resize_new_logo_to_height(new_logo_path, target_height_emu):
    """
    将新 Logo 调整到指定高度，返回调整后的图片字节和新尺寸
    
    Args:
        new_logo_path: 新 Logo 路径
        target_height_emu: 目标高度 (EMU 单位)
    
    Returns:
        (image_bytes, new_width_emu, new_height_emu)
    """
    with PILImage.open(new_logo_path) as img:
        orig_w, orig_h = img.size
        
        # EMU to pixels (96 DPI: 1 inch = 914400 EMU = 96 pixels)
        target_height_px = int(target_height_emu * 96 / 914400)
        
        # 按比例计算新宽度
        aspect_ratio = orig_w / orig_h
        new_width_px = int(target_height_px * aspect_ratio)
        new_height_px = target_height_px
        
        # 确保最小尺寸
        if new_width_px < 1:
            new_width_px = 1
        if new_height_px < 1:
            new_height_px = 1
        
        # 调整图片尺寸
        resized_img = img.resize((new_width_px, new_height_px), PILImage.LANCZOS)
        
        # 转为 PNG 字节
        buffer = io.BytesIO()
        resized_img.save(buffer, format='PNG')
        image_bytes = buffer.getvalue()
        
        # 计算新的 EMU 尺寸
        new_width_emu = int(new_width_px * 914400 / 96)
        new_height_emu = target_height_emu
        
        return image_bytes, new_width_emu, new_height_emu


def update_extent_dimensions(run_element, new_cx, new_cy):
    """更新 XML 中所有尺寸相关的元素"""
    for elem in run_element.iter():
        tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        
        # wp:extent - 图片显示尺寸
        if tag_name == 'extent':
            elem.set('cx', str(new_cx))
            elem.set('cy', str(new_cy))
        
        # a:ext - 图形变换尺寸 (在 xfrm 下)
        if tag_name == 'ext':
            parent = elem.getparent()
            if parent is not None:
                parent_tag = parent.tag.split('}')[-1] if '}' in parent.tag else parent.tag
                if parent_tag == 'xfrm':
                    elem.set('cx', str(new_cx))
                    elem.set('cy', str(new_cy))


def replace_logos_in_document(doc_path, ref_images, new_logo_path, threshold=45, debug=False):
    """
    替换文档中的所有匹配 Logo
    
    Args:
        doc_path: 文档路径
        ref_images: 参考图片列表（PIL Image 对象）
        new_logo_path: 新 Logo 路径
        threshold: 相似度阈值（默认 45）
        debug: 是否打印调试信息
    
    Returns:
        replaced_count: 替换的 Logo 数量
    """
    doc = Document(doc_path)
    replaced_count = 0
    replaced_rIds = set()
    
    # 加载新 Logo
    with open(new_logo_path, 'rb') as f:
        new_logo_bytes = f.read()
    
    def scan_container(container, location_label=""):
        nonlocal replaced_count
        count = 0
        
        for p in container.paragraphs:
            if 'w:drawing' not in p._p.xml:
                continue
            
            for run in p.runs:
                if 'w:drawing' not in run._element.xml:
                    continue
                
                # 找到所有 blip 元素
                for elem in run._element.iter():
                    tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
                    if tag_name == 'blip':
                        # 获取 r:embed 属性
                        rId = None
                        for attr_name, attr_value in elem.attrib.items():
                            if attr_name.endswith('}embed'):
                                rId = attr_value
                                break
                        
                        if not rId or rId in replaced_rIds:
                            continue
                        
                        try:
                            if rId not in container.part.rels:
                                continue
                            rel = container.part.rels[rId]
                            if rel.is_external:
                                continue
                            
                            # 检查是否为目标 Logo
                            if not check_similarity(rel.target_part.blob, ref_images, threshold):
                                continue
                            
                            # 获取原始尺寸
                            extent_elem = get_extent_element(run._element)
                            if extent_elem is not None:
                                orig_cx = int(extent_elem.get('cx', 0))
                                orig_cy = int(extent_elem.get('cy', 0))
                            else:
                                orig_cx, orig_cy = 0, 0
                            
                            # 直接替换 blob
                            if orig_cy > 0:
                                resized_bytes, new_cx, new_cy = resize_new_logo_to_height(
                                    new_logo_path, orig_cy
                                )
                                rel.target_part._blob = resized_bytes
                                update_extent_dimensions(run._element, new_cx, new_cy)
                                
                                if debug:
                                    print(f"   ✅ [{location_label}] Logo 替换成功")
                            else:
                                rel.target_part._blob = new_logo_bytes
                                if debug:
                                    print(f"   ⚠️ [{location_label}] 无尺寸信息，直接替换")
                            
                            replaced_rIds.add(rId)
                            count += 1
                        
                        except Exception as e:
                            if debug:
                                print(f"   ❌ [{location_label}] 处理失败: {e}")
        
        return count
    
    # 扫描文档各部分
    replaced_count += scan_container(doc, "Body")
    
    for table_idx, table in enumerate(doc.tables):
        for row in table.rows:
            for cell in row.cells:
                replaced_count += scan_container(cell, f"Table{table_idx}")
    
    for section_idx, section in enumerate(doc.sections):
        if section.header:
            replaced_count += scan_container(section.header, f"Header-S{section_idx}")
        if section.footer:
            replaced_count += scan_container(section.footer, f"Footer-S{section_idx}")
        
        try:
            if section.different_first_page_header_footer:
                if section.first_page_header:
                    replaced_count += scan_container(section.first_page_header, f"FirstHeader-S{section_idx}")
                if section.first_page_footer:
                    replaced_count += scan_container(section.first_page_footer, f"FirstFooter-S{section_idx}")
        except:
            pass
        
        try:
            if doc.settings.odd_and_even_pages_header_footer:
                if section.even_page_header:
                    replaced_count += scan_container(section.even_page_header, f"EvenHeader-S{section_idx}")
                if section.even_page_footer:
                    replaced_count += scan_container(section.even_page_footer, f"EvenFooter-S{section_idx}")
        except:
            pass
    
    if replaced_count > 0:
        doc.save(doc_path)
    
    return replaced_count
