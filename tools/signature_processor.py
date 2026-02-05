"""
签名表格处理 & 版本信息更新工具
任务:
  1. 更新 Revision History 表格（版本历史）
  2. 更新 Approval Status 表格（删除 Signature 行，更新人员信息）
"""
import os
import io
import math
from docx import Document
from docx.oxml.ns import qn
from PIL import Image as PILImage, ImageChops


# ================= 参考签名加载 =================

def load_reference_signatures(folder_path):
    """加载参考签名图片"""
    refs = []
    if not os.path.exists(folder_path):
        print(f"⚠️ 签名参考文件夹不存在: {folder_path}")
        return refs
    
    for fname in os.listdir(folder_path):
        if fname.lower().endswith(('.png', '.jpg', '.jpeg', '.gif')):
            try:
                img_path = os.path.join(folder_path, fname)
                img = PILImage.open(img_path).convert('RGB').resize((64, 64))
                refs.append((img, fname))
            except Exception as e:
                print(f"   ⚠️ 无法加载: {fname} - {e}")
    
    return refs


def check_signature_similarity(blob_data, ref_signatures, threshold=50):
    """检查图片是否与参考签名相似"""
    try:
        img_doc = PILImage.open(io.BytesIO(blob_data)).convert('RGB').resize((64, 64))
        for ref_img, ref_name in ref_signatures:
            diff = ImageChops.difference(img_doc, ref_img)
            h = diff.histogram()
            sq = (value * ((idx % 256) ** 2) for idx, value in enumerate(h))
            rms = math.sqrt(sum(sq) / float(img_doc.size[0] * img_doc.size[1]))
            if rms < threshold:
                return True, ref_name
    except:
        pass
    return False, None


# ================= 表格识别函数 =================

def is_approval_status_table(table):
    """
    判断是否为 Approval Status 表格（需要更新的表格，删除 Signature 行）
    
    V2 更宽松的检测：只要表格包含 "Signature" 行，且有 Name/Date 等结构
    """
    if len(table.rows) < 2:
        return False
    
    # 收集第一列的文字（全部转小写）
    first_col_text = []
    for row in table.rows:
        if row.cells:
            text = row.cells[0].text.strip().lower()
            first_col_text.append(text)
    
    text_joined = ' '.join(first_col_text)
    
    # 必须有 Signature 行
    has_signature = 'signature' in text_joined
    
    # 至少还要有 name 或 date（表示这是一个签名审批表格，不是其他内容）
    has_name_or_date = 'name' in text_joined or 'date' in text_joined
    
    return has_signature and has_name_or_date


def is_version_history_table(table):
    """
    判断是否为 Revision History 表格（版本历史表）
    特征: 第一行包含 Rev, Date, Description, Author, Reviewed, Approved
    """
    if len(table.rows) < 2:
        return False
    if len(table.columns) < 5:
        return False
    
    # 检查第一行的标题（全部转小写）
    header_row = table.rows[0]
    header_text = ' '.join([cell.text.strip().lower() for cell in header_row.cells])
    
    has_rev = 'rev' in header_text
    has_date = 'date' in header_text
    has_author = 'author' in header_text
    has_approved = 'approv' in header_text
    
    # 不应该包含 "Signature" 或 "Prepared By"（那是 Approval Status 表格）
    has_signature = 'signature' in header_text
    has_prepared = 'prepared' in header_text
    
    return has_rev and has_date and has_author and has_approved and not has_signature and not has_prepared


# ================= 表格操作函数 =================

def delete_row(table, row_index):
    """删除表格的某一行"""
    if row_index < len(table.rows):
        tr = table.rows[row_index]._tr
        table._tbl.remove(tr)
        return True
    return False


def set_cell_text(cell, text):
    """设置单元格文本，保持原始格式"""
    if not cell.paragraphs:
        return
    
    # 获取第一个段落
    first_para = cell.paragraphs[0]
    
    # 删除多余的段落（只保留第一个）
    while len(cell.paragraphs) > 1:
        p = cell.paragraphs[-1]._p
        p.getparent().remove(p)
    
    # 清除第一个段落中所有 runs 的文本
    for run in first_para.runs:
        run.text = ''
    
    # 设置新文本到第一个 run
    if first_para.runs:
        first_para.runs[0].text = text
        # 删除多余的 runs
        while len(first_para.runs) > 1:
            r = first_para.runs[-1]._r
            r.getparent().remove(r)
    else:
        first_para.add_run(text)


def clear_cell_images(cell):
    """清除单元格中的所有图片元素"""
    tc = cell._tc
    
    # 删除 w:drawing 元素
    for elem in list(tc.iter()):
        tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        if tag_name == 'drawing':
            parent = elem.getparent()
            if parent is not None:
                parent.remove(elem)
        elif tag_name == 'pict':
            parent = elem.getparent()
            if parent is not None:
                parent.remove(elem)


def clear_floating_images_near_table(doc, table_element):
    """清除表格附近的浮动图片"""
    # 找到表格元素在文档中的位置
    body = doc._element.body
    table_idx = -1
    
    for i, elem in enumerate(body):
        if elem == table_element:
            table_idx = i
            break
    
    if table_idx == -1:
        return
    
    # 检查表格后面的 5 个段落，删除只包含图片的段落
    for i in range(table_idx + 1, min(table_idx + 6, len(body))):
        elem = body[i]
        tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        
        if tag_name == 'p':
            # 检查段落是否只包含图片
            text_content = ''.join([t for t in elem.itertext()])
            has_text = text_content.strip() != ''
            has_drawing = False
            
            for child in elem.iter():
                child_tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
                if child_tag in ['drawing', 'pict']:
                    has_drawing = True
                    break
            
            # 如果段落只包含图片，没有文本，则删除
            if has_drawing and not has_text:
                body.remove(elem)


def set_cell_no_wrap(cell):
    """设置单元格不换行"""
    tc = cell._tc
    tcPr = tc.find(qn('w:tcPr'))
    if tcPr is None:
        tcPr = tc.makeelement(qn('w:tcPr'))
        tc.insert(0, tcPr)
    
    # 添加 w:noWrap 属性
    noWrap = tcPr.find(qn('w:noWrap'))
    if noWrap is None:
        noWrap = tc.makeelement(qn('w:noWrap'))
        tcPr.append(noWrap)


def ensure_header_single_line(cell):
    """确保表头单元格内容在一行显示"""
    set_cell_no_wrap(cell)
    
    # 确保文本不会被多个段落分割
    if len(cell.paragraphs) > 1:
        # 合并所有段落的文本
        full_text = ' '.join([p.text.strip() for p in cell.paragraphs if p.text.strip()])
        
        # 删除多余的段落
        while len(cell.paragraphs) > 1:
            p = cell.paragraphs[-1]._p
            p.getparent().remove(p)
        
        # 设置合并后的文本
        if cell.paragraphs:
            cell.paragraphs[0].text = full_text


# ================= 主处理函数 =================

def update_revision_history_table(table, version_info):
    """
    更新 Revision History 表格
    - 清除所有旧版本记录
    - 只保留一行新的初版记录
    """
    # 识别表头列的顺序（全部转小写比较）
    header_row = table.rows[0]
    header_mapping = {}  # column_index -> field_name
    
    for i, cell in enumerate(header_row.cells):
        text = cell.text.strip().lower()
        if 'review' in text:
            header_mapping[i] = 'reviewed'
        elif 'rev' in text:
            header_mapping[i] = 'rev'
        elif 'date' in text:
            header_mapping[i] = 'date'
        elif 'description' in text or 'desc' in text:
            header_mapping[i] = 'description'
        elif 'author' in text:
            header_mapping[i] = 'author'
        elif 'approv' in text:
            header_mapping[i] = 'approved'
    
    # 删除多余的数据行，只保留表头 + 1 行
    while len(table.rows) > 2:
        tr = table.rows[-1]._tr
        table._tbl.remove(tr)
    
    if len(table.rows) < 2:
        print("   ⚠️ Revision History 表格行数不足")
        return False
    
    # 更新第二行（数据行）
    data_row = table.rows[1]
    
    for col_idx, field_name in header_mapping.items():
        if col_idx < len(data_row.cells):
            cell = data_row.cells[col_idx]
            # Revision History 的 Date 列用短日期格式
            if field_name == 'date':
                set_cell_text(cell, version_info['date_short'])
            elif field_name in version_info:
                set_cell_text(cell, version_info[field_name])
    
    return True


def update_approval_status_table(table, version_info):
    """
    更新 Approval Status 表格
    - 更新 Revision 行（第一行第一个单元格）
    - 更新 Name 行的人员名称
    - 更新 Date 行的日期
    - 删除 Signature 行
    """
    # 找到各行的索引（全部转小写比较）
    row_indices = {
        'revision': -1,
        'name': -1,
        'date': -1,
        'signature': -1
    }
    
    for i, row in enumerate(table.rows):
        if row.cells:
            first_cell_text = row.cells[0].text.strip().lower()
            if 'revision' in first_cell_text:
                row_indices['revision'] = i
            elif first_cell_text == 'name':
                row_indices['name'] = i
            elif first_cell_text == 'date':
                row_indices['date'] = i
            elif 'signature' in first_cell_text:
                row_indices['signature'] = i
    
    # 找到列的映射（从第一行/Revision 行）
    header_row_idx = row_indices['revision'] if row_indices['revision'] >= 0 else 0
    header_row = table.rows[header_row_idx]
    col_mapping = {}  # column_index -> role
    
    for i, cell in enumerate(header_row.cells):
        text = cell.text.strip().lower()
        if 'prepared' in text or (i == 1 and 'revision' in table.rows[0].cells[0].text.strip().lower()):
            col_mapping[i] = 'author'
        elif 'reviewed' in text or 'review' in text:
            col_mapping[i] = 'reviewed'
        elif 'approved' in text or 'approv' in text:
            col_mapping[i] = 'approved'
    
    # 如果没有找到列映射，尝试从位置推断（通常是 col1=Prepared, col2=Reviewed, col3=Approved）
    if not col_mapping and len(header_row.cells) >= 4:
        col_mapping = {1: 'author', 2: 'reviewed', 3: 'approved'}
    
    # 更新 Revision 行第一个单元格
    if row_indices['revision'] >= 0:
        rev_row = table.rows[row_indices['revision']]
        # 只更新第一个单元格，不动表头
        set_cell_text(rev_row.cells[0], f"Revision {version_info['rev']}")
        
        # 确保表头单元格不换行
        for col_idx in col_mapping.keys():
            if col_idx < len(rev_row.cells):
                ensure_header_single_line(rev_row.cells[col_idx])
    
    # 清除 Signature 行的图片（在删除行之前）
    if row_indices['signature'] >= 0:
        sig_row = table.rows[row_indices['signature']]
        for cell in sig_row.cells:
            clear_cell_images(cell)
    
    # 更新 Name 行
    if row_indices['name'] >= 0:
        name_row = table.rows[row_indices['name']]
        for col_idx, role in col_mapping.items():
            if col_idx < len(name_row.cells):
                set_cell_text(name_row.cells[col_idx], version_info.get(role, ''))
    
    # 更新 Date 行（Approval Status 用长日期格式）
    if row_indices['date'] >= 0:
        date_row = table.rows[row_indices['date']]
        for col_idx in col_mapping.keys():
            if col_idx < len(date_row.cells):
                set_cell_text(date_row.cells[col_idx], version_info['date_long'])
    
    # 删除 Signature 行
    sig_deleted = False
    if row_indices['signature'] >= 0:
        delete_row(table, row_indices['signature'])
        sig_deleted = True
        
        # 尝试清除表格附近的浮动图片
        try:
            clear_floating_images_near_table(Document(None), table._tbl)
        except:
            pass
    
    if sig_deleted:
        return True, "Signature 行已删除"
    return True, "已更新（无 Signature 行）"


def process_document_signatures(doc_path, version_info, debug=False):
    """
    处理单个文档的签名和版本信息
    
    Args:
        doc_path: 文档路径
        version_info: 版本信息字典
        debug: 是否打印调试信息
    
    Returns:
        dict: 处理结果统计
    """
    doc = Document(doc_path)
    
    stats = {
        'revision_history_updated': 0,
        'approval_status_updated': 0,
        'signature_rows_deleted': 0
    }
    
    for table in doc.tables:
        # 处理 Revision History 表格
        if is_version_history_table(table):
            if update_revision_history_table(table, version_info):
                stats['revision_history_updated'] += 1
                if debug:
                    print("   ✅ Revision History 已更新")
        
        # 处理 Approval Status 表格
        elif is_approval_status_table(table):
            success, message = update_approval_status_table(table, version_info)
            if success:
                stats['approval_status_updated'] += 1
                if "Signature 行已删除" in message:
                    stats['signature_rows_deleted'] += 1
                if debug:
                    print(f"   ✅ Approval Status: {message}")
    
    # 保存
    if sum(stats.values()) > 0:
        doc.save(doc_path)
    
    return stats
