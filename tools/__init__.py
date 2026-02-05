"""
Tools package - 文档处理工具集
"""

from .logo_replacer import replace_logos_in_document, load_reference_images
from .text_replacer import replace_text_in_document
from .color_adjuster import replace_color_in_document
from .table_bg_replacer import replace_table_cell_style
from .excel_processor import replace_text_in_excel, process_excel_file
from .email_replacer import replace_emails_in_document
from .signature_collector import collect_signatures_from_folder, extract_signatures_from_document
from .signature_processor import (
    process_document_signatures,
    load_reference_signatures,
    is_approval_status_table,
    is_version_history_table,
    update_revision_history_table,
    update_approval_status_table
)
from .blank_page_remover import remove_blank_pages, has_page_break_before
from .format_standardizer import standardize_format
from .utils import (
    restore_file_from_backup,
    reset_single_file,
    create_backup,
    diagnose_file_structure,
    extract_file_codes_from_doc,
    get_file_code_from_filename,
    scan_folder_for_missing_codes,
    analyze_document_format,
    fix_alignment_issues
)

__all__ = [
    'replace_logos_in_document',
    'load_reference_images',
    'replace_text_in_document',
    'replace_color_in_document',
    'replace_table_cell_style',
    'replace_text_in_excel',
    'process_excel_file',
    'replace_emails_in_document',
    'collect_signatures_from_folder',
    'extract_signatures_from_document',
    'process_document_signatures',
    'load_reference_signatures',
    'is_approval_status_table',
    'is_version_history_table',
    'update_revision_history_table',
    'update_approval_status_table',
    'remove_blank_pages',
    'has_page_break_before',
    'standardize_format',
    'restore_file_from_backup',
    'reset_single_file',
    'create_backup',
    'diagnose_file_structure',
    'extract_file_codes_from_doc',
    'get_file_code_from_filename',
    'scan_folder_for_missing_codes',
    'analyze_document_format',
    'fix_alignment_issues',
]
