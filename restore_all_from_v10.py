#!/usr/bin/env python3
"""
从 V10 备份批量恢复所有文件到 Sunterra Procedure (NEW)
自动执行版本（无需确认）
"""

import os
import sys
import shutil

# 使用本地路径
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(CURRENT_DIR)
sys.path.insert(0, CURRENT_DIR)

import config

def main():
    print("="*80)
    print("🔄 从 V10 备份批量恢复所有文件")
    print("="*80)
    
    # 备份和输出文件夹
    backup_folder = os.path.join(config.BASE_PATH, 'Backup_V10_FormatStandardized_20260204_034607')
    output_folder = config.OUTPUT_FOLDER
    
    print(f"\n📦 备份文件夹: {backup_folder}")
    print(f"📁 输出文件夹: {output_folder}")
    print(f"ℹ️  注意: 'Sunterra Procedure (original)' 是原始文件，永远不会被修改")
    
    if not os.path.exists(backup_folder):
        print(f"\n❌ 备份文件夹不存在: {backup_folder}")
        return
    
    if not os.path.exists(output_folder):
        print(f"\n❌ 输出文件夹不存在: {output_folder}")
        return
    
    # 获取备份文件夹中的所有文件
    backup_files = []
    for filename in os.listdir(backup_folder):
        if not filename.startswith('~$') and not filename.startswith('.'):
            backup_files.append(filename)
    
    backup_files.sort()
    
    print(f"\n📊 找到 {len(backup_files)} 个文件")
    print(f"\n🔄 开始恢复...")
    
    success_count = 0
    error_count = 0
    
    for i, filename in enumerate(backup_files, 1):
        src_path = os.path.join(backup_folder, filename)
        dst_path = os.path.join(output_folder, filename)
        
        try:
            shutil.copy2(src_path, dst_path)
            print(f"[{i}/{len(backup_files)}] ✅ {filename}")
            success_count += 1
        except Exception as e:
            print(f"[{i}/{len(backup_files)}] ❌ {filename} - 错误: {e}")
            error_count += 1
    
    print(f"\n{'='*80}")
    print(f"✅ 恢复完成!")
    print(f"{'='*80}")
    print(f"成功: {success_count} 个文件")
    print(f"失败: {error_count} 个文件")
    print(f"\n📁 输出位置: {output_folder}")
    print(f"{'='*80}\n")

if __name__ == "__main__":
    main()
