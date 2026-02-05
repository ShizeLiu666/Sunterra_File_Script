#!/usr/bin/env python3
"""
从备份恢复文件
用于本地 Word 文档处理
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
    print("🔄 从备份恢复文件")
    print("="*80)
    
    # 指定备份文件夹
    backup_folder = os.path.join(config.BASE_PATH, 'Backup_V10_FormatStandardized_20260204_034607')
    output_folder = config.OUTPUT_FOLDER
    
    print(f"\n📦 备份文件夹: {backup_folder}")
    print(f"📁 输出文件夹: {output_folder}")
    print(f"ℹ️  注意: 'Sunterra Procedure (original)' 是原始文件，永远不会被修改")
    
    if not os.path.exists(backup_folder):
        print(f"\n❌ 备份文件夹不存在: {backup_folder}")
        print("\n可用的备份文件夹:")
        backups = [d for d in os.listdir(config.BASE_PATH) if d.startswith('Backup_')]
        for backup in sorted(backups, reverse=True)[:10]:
            print(f"   - {backup}")
        return
    
    # 获取命令行参数
    if len(sys.argv) > 1:
        target_filename = sys.argv[1]
    else:
        # 交互式输入
        print("\n请输入要恢复的文件名（不需要加.docx）:")
        print("（或按 Enter 恢复 'SUNTERRA-HS-PC-005 HSE Issue Resolution'）")
        
        choice = input("\n➤ ").strip()
        
        if not choice:
            target_filename = "SUNTERRA-HS-PC-005 HSE Issue Resolution.docx"
            print(f"使用默认文件: {target_filename}")
        else:
            target_filename = choice
    
    # 自动添加.docx后缀
    if not target_filename.endswith('.docx'):
        target_filename = target_filename + '.docx'
    
    # 恢复文件
    src_path = os.path.join(backup_folder, target_filename)
    dst_path = os.path.join(output_folder, target_filename)
    
    if not os.path.exists(src_path):
        print(f"\n❌ 备份中没有此文件: {target_filename}")
        
        # 列出备份中的文件
        print(f"\n📂 备份中的可用文件（前20个）:")
        backup_files = sorted([f for f in os.listdir(backup_folder) if f.endswith('.docx')])
        for i, f in enumerate(backup_files[:20], 1):
            print(f"{i:2d}. {f}")
        
        if len(backup_files) > 20:
            print(f"... 还有 {len(backup_files) - 20} 个文件")
        
        return
    
    print(f"\n🔄 正在恢复...")
    print(f"   从: {src_path}")
    print(f"   到: {dst_path}")
    
    # 直接恢复文件（不创建临时备份）
    shutil.copy2(src_path, dst_path)
    
    print(f"\n✅ 文件已恢复!")
    print(f"📁 位置: {dst_path}")
    
    print("\n" + "="*80)

if __name__ == "__main__":
    main()
