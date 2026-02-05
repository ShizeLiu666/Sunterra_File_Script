"""
配置文件 - 统一管理所有路径和参数
用于本地 Word 文档批量处理

使用说明：
- 脚本会自动使用当前文件所在目录作为工作目录
- INPUT_FOLDER: Sunterra Procedure (original) - 原始文件，永远不要修改
- OUTPUT_FOLDER: Sunterra Procedure (NEW) - 处理后的输出文件
"""
import os
import sys

# ================= 手动配置（可选）=================
# 如果需要使用其他路径，可以手动设置
# 例如: MANUAL_BASE_PATH = '/Users/jack/Desktop/29-01-2026 - Automatic Update Files'
MANUAL_BASE_PATH = None  # 设置为 None 使用自动检测（当前脚本所在目录）

# ================= 路径配置 =================

# 优先使用手动配置的路径
if MANUAL_BASE_PATH and os.path.exists(MANUAL_BASE_PATH):
    BASE_PATH = MANUAL_BASE_PATH
    print(f"💻 本地环境")
    print(f"📌 使用手动配置路径")
    print(f"📁 工作目录: {BASE_PATH}")
else:
    # 使用当前脚本所在目录
    CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_PATH = CURRENT_DIR
    print(f"💻 本地环境")
    print(f"📁 工作目录: {BASE_PATH}")

# 输入输出文件夹
INPUT_FOLDER = os.path.join(BASE_PATH, 'Sunterra Procedure (original)')
OUTPUT_FOLDER = os.path.join(BASE_PATH, 'Sunterra Procedure (NEW)')

# 资源文件夹
REF_LOGOS_FOLDER = os.path.join(BASE_PATH, 'Reference_Logos')
REFERENCE_LOGOS_FOLDER = REF_LOGOS_FOLDER  # 别名，保持兼容
NEW_LOGO_PATH = os.path.join(BASE_PATH, 'sunterra_logo.png')
SIGNATURES_FOLDER = os.path.join(BASE_PATH, 'Reference_Signatures')
REFERENCE_SIGNATURES_FOLDER = SIGNATURES_FOLDER  # 别名，保持兼容

# 备份文件夹（常用）
BACKUP_V7_FOLDER = os.path.join(BASE_PATH, 'Backup_V7_EmailReplaced_20260202_015217')
BACKUP_V8_FOLDER = os.path.join(BASE_PATH, 'Backup_V8_AllProcessed_20260202_065103')

# ================= 替换规则 =================
# 文本替换
OLD_TEXT = "SIMPEC"
NEW_TEXT = "SUNTERRA"

# 邮箱替换
EMAIL_REPLACEMENTS = [
    ("medicals@simpec.com.au", "medicals@sunterra.com.au"),
    ("hr@simpec.com.au", "hr@sunterra.com.au"),
]

# ================= Logo 替换参数 =================
LOGO_SIMILARITY_THRESHOLD = 45  # RMS 相似度阈值

# ================= 版本信息 =================
VERSION_INFO = {
    'rev': '0',
    'date_short': '12/25',        # 用于 Revision History
    'date_long': '12/2025',      # 用于 Approval Status
    'description': 'Issued for Use',
    'author': 'Jack Liu',
    'reviewed': 'Chris Chen',
    'approved': 'Lily Zhou'
}

# ================= 颜色调整参数 =================
OLD_COLOR_HEX = "164f90"  # 深蓝色
NEW_COLOR_HEX = "000000"  # 黑色

# ================= 表格背景色替换参数 =================
OLD_BG_HEX_LIST = ["164f90", "1f497d", '#2596be']  # 深蓝色系列
NEW_BG_HEX = "ffffff"  # 白色
OLD_FONT_HEX = "ffffff"  # 白色字体
NEW_FONT_HEX = "000000"  # 黑色字体

# ================= 格式标准化参数 =================
STANDARD_FONT = "Arial"
STANDARD_LINE_SPACING = 1.15

# ================= 签名图片收集参数 =================
MIN_SIGNATURE_WIDTH = 50
MIN_SIGNATURE_HEIGHT = 20
SIGNATURE_SIMILARITY_THRESHOLD = 50  # RMS 阈值
