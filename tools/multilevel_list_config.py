"""
多级列表配置工具
为 Heading 1/2/3 配置自动编号系统
"""
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm


def create_multilevel_list_xml(doc):
    """
    创建多级列表 XML 定义
    
    编号规则：
    - H1: 1, 2, 3...
    - H2: 1.1, 1.2, 1.3...
    - H3: 1.1.1, 1.1.2, 1.1.3...
    """
    # 注意：python-docx 不直接支持多级列表创建
    # 需要手动操作 numbering.xml
    # 这里提供配置参数供参考
    
    config = {
        'level_0': {  # Heading 1
            'num_fmt': 'decimal',  # 1, 2, 3
            'lvl_text': '%1',
            'start': 1,
            'left_indent': Cm(0),
            'hanging_indent': Cm(0),
            'tab_stop': Cm(0.75)
        },
        'level_1': {  # Heading 2
            'num_fmt': 'decimal',  # 1.1, 1.2
            'lvl_text': '%1.%2',
            'start': 1,
            'left_indent': Cm(0.5),
            'hanging_indent': Cm(0.5),
            'tab_stop': Cm(1.0)
        },
        'level_2': {  # Heading 3
            'num_fmt': 'decimal',  # 1.1.1, 1.1.2
            'lvl_text': '%1.%2.%3',
            'start': 1,
            'left_indent': Cm(1.0),
            'hanging_indent': Cm(1.0),
            'tab_stop': Cm(1.25)
        }
    }
    
    return config


def apply_heading_numbering(doc_path, output_path=None):
    """
    为文档中的 Heading 样式应用编号
    
    注意：由于 python-docx 限制，完整的多级列表需要在 Word 中手动配置
    此函数仅确保 Heading 样式的段落格式正确
    
    Args:
        doc_path: 输入文档路径
        output_path: 输出文档路径（None则覆盖原文件）
    """
    doc = Document(doc_path)
    
    # 标准缩进设置（基于用户需求）
    heading_formats = {
        'Heading 1': {
            'left_indent': Cm(0),
            'first_line_indent': Cm(0),
            'tab_stops': [Cm(0.75)]
        },
        'Heading 2': {
            'left_indent': Cm(0.5),
            'first_line_indent': Cm(-0.5),  # 悬挂缩进
            'tab_stops': [Cm(1.0)]
        },
        'Heading 3': {
            'left_indent': Cm(1.0),
            'first_line_indent': Cm(-1.0),  # 悬挂缩进
            'tab_stops': [Cm(1.25)]
        }
    }
    
    changes = 0
    
    for para in doc.paragraphs:
        style_name = para.style.name if para.style else None
        
        if style_name in heading_formats:
            fmt = heading_formats[style_name]
            pf = para.paragraph_format
            
            # 设置缩进
            if pf.left_indent != fmt['left_indent']:
                pf.left_indent = fmt['left_indent']
                changes += 1
            
            if pf.first_line_indent != fmt['first_line_indent']:
                pf.first_line_indent = fmt['first_line_indent']
                changes += 1
    
    if output_path is None:
        output_path = doc_path
    
    doc.save(output_path)
    
    return changes


def print_multilevel_list_instructions():
    """
    打印多级列表手动配置说明
    """
    print("""
╔══════════════════════════════════════════════════════════════════════════════╗
║                   多级列表配置说明（需在 Word 中手动完成）                    ║
╚══════════════════════════════════════════════════════════════════════════════╝

由于 python-docx 不支持完整的多级列表创建，需在 Word 中进行以下配置：

【步骤1：创建多级列表】
1. 打开文档
2. 选择任意 Heading 1 段落
3. 点击 "多级列表" → "定义新的多级列表"

【步骤2：配置 Level 1（Heading 1）】
- 链接到样式: Heading 1
- 编号格式: 1, 2, 3...
- 编号样式: 1, 2, 3
- 编号后: Tab 字符
- 制表位位置: 0.75 cm
- 缩进位置: 0 cm
- 悬挂缩进: 0 cm

【步骤3：配置 Level 2（Heading 2）】
- 链接到样式: Heading 2
- 编号格式: 1.1, 1.2, 1.3...
- 编号样式: 1, 2, 3（包含上一级编号）
- 编号后: Tab 字符
- 制表位位置: 1.0 cm
- 缩进位置: 0.5 cm
- 悬挂缩进: 0.5 cm
- 重新开始编号: 在上一级之后

【步骤4：配置 Level 3（Heading 3）】
- 链接到样式: Heading 3
- 编号格式: 1.1.1, 1.1.2, 1.1.3...
- 编号样式: 1, 2, 3（包含上两级编号）
- 编号后: Tab 字符
- 制表位位置: 1.25 cm
- 缩进位置: 1.0 cm
- 悬挂缩进: 1.0 cm
- 重新开始编号: 在上一级之后

【步骤5：保存为模板】
完成配置后，保存为 .dotx 模板文件，以后可直接使用。

【验证】
- Heading 1 应显示为: 1 标题内容
- Heading 2 应显示为: 1.1 标题内容
- Heading 3 应显示为: 1.1.1 标题内容
- 编号应自动重启（H2在新H1下从1开始）

════════════════════════════════════════════════════════════════════════════════

提示：format_standardizer.py 已自动：
  ✓ 识别手打编号（如 "1.2 Title"）
  ✓ 转换为正确的 Heading 样式
  ✓ 设置标准缩进（H1=0cm, H2=0.5cm, H3=1.0cm）
  
仍需手动：
  ⚠ 在 Word 中配置多级列表编号系统（一次性操作）
  ⚠ 应用到所有 Heading 段落

════════════════════════════════════════════════════════════════════════════════
""")


if __name__ == "__main__":
    print_multilevel_list_instructions()
