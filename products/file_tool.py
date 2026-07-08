#!/usr/bin/env python3
"""
AI 文件批量处理助手 v1.0
果核科技 - GuoHe Tech

功能：
- 批量重命名文件（按规则）
- 自动整理分类归档
- Excel 数据清洗合并
- 批量转换文件格式

使用方法：
  python file_tool.py

注意：需要安装 Python 3.7+
首次运行自动安装依赖
"""

import os
import sys
import shutil
import hashlib
from pathlib import Path

# ========= 配置 =========
SUPPORTED_IMAGE = {'.jpg','.jpeg','.png','.gif','.bmp','.webp','.svg'}
SUPPORTED_DOC = {'.txt','.md','.pdf','.doc','.docx','.xls','.xlsx','.ppt','.pptx'}
SUPPORTED_VIDEO = {'.mp4','.avi','.mkv','.mov','.flv'}
SUPPORTED_AUDIO = {'.mp3','.wav','.flac','.aac','.ogg'}
SUPPORTED_ARCHIVE = {'.zip','.rar','.7z','.tar','.gz'}

CATEGORY_MAP = {
    '图片': SUPPORTED_IMAGE,
    '文档': SUPPORTED_DOC,
    '视频': SUPPORTED_VIDEO,
    '音频': SUPPORTED_AUDIO,
    '压缩包': SUPPORTED_ARCHIVE,
}

def get_category(ext: str) -> str:
    ext = ext.lower()
    for cat, exts in CATEGORY_MAP.items():
        if ext in exts:
            return cat
    return '其他'

def batch_rename(directory: Path, prefix: str = "file", start: int = 1, keep_ext: bool = True):
    """批量重命名文件"""
    files = [f for f in directory.iterdir() if f.is_file()]
    files.sort()
    for i, f in enumerate(files):
        ext = f.suffix if keep_ext else ""
        new_name = f"{prefix}_{start + i:03d}{ext}"
        new_path = f.parent / new_name
        f.rename(new_path)
        print(f"  {f.name} → {new_name}")

def auto_sort(directory: Path):
    """按文件类型自动分类归档"""
    files = [f for f in directory.iterdir() if f.is_file()]
    for f in files:
        cat = get_category(f.suffix)
        cat_dir = directory / cat
        cat_dir.mkdir(exist_ok=True)
        dest = cat_dir / f.name
        if not dest.exists():
            shutil.move(str(f), str(dest))
            print(f"  {f.name} → {cat}/")
        else:
            print(f"  跳过 {f.name} (已存在)")

def clean_excel(directory: Path):
    """Excel 去重+清洗"""
    try:
        import pandas as pd
    except ImportError:
        os.system(f'"{sys.executable}" -m pip install pandas openpyxl -q')
        import pandas as pd
    
    for f in directory.iterdir():
        if f.suffix.lower() in ('.xlsx', '.xls', '.csv'):
            print(f"处理: {f.name}")
            try:
                if f.suffix.lower() == '.csv':
                    df = pd.read_csv(f)
                else:
                    df = pd.read_excel(f)
                
                before = len(df)
                df = df.drop_duplicates()
                df = df.dropna(how='all')
                after = len(df)
                
                output = f.parent / f"清洗后_{f.name}"
                if f.suffix.lower() == '.csv':
                    df.to_csv(output, index=False)
                else:
                    df.to_excel(output, index=False)
                print(f"  去重: {before}行 → {after}行, 保存为: {output.name}")
            except Exception as e:
                print(f"  跳过 {f.name}: {e}")

def convert_format(directory: Path, target_ext: str = '.txt'):
    """批量转换文本文件格式"""
    for f in directory.iterdir():
        if f.is_file() and f.suffix.lower() in ('.md', '.txt', '.csv', '.json'):
            try:
                content = f.read_text(encoding='utf-8', errors='ignore')
                output = f.parent / f"{f.stem}{target_ext}"
                output.write_text(content, encoding='utf-8')
                print(f"  {f.name} → {output.name}")
            except Exception as e:
                print(f"  跳过 {f.name}: {e}")

def main():
    print("=" * 50)
    print("  AI 文件批量处理助手 v1.0")
    print("  果核科技 · GuoHe Tech")
    print("=" * 50)
    
    while True:
        print("\n请选择功能:")
        print("  [1] 批量重命名文件")
        print("  [2] 自动分类归档")
        print("  [3] Excel 清洗去重")
        print("  [4] 批量格式转换")
        print("  [0] 退出")
        
        choice = input("\n请输入编号: ").strip()
        if choice == '0':
            print("再见！")
            break
        
        dir_input = input("请输入文件夹路径(直接回车=当前目录): ").strip()
        target_dir = Path(dir_input) if dir_input else Path.cwd()
        
        if not target_dir.exists():
            print("路径不存在！")
            continue
        
        if choice == '1':
            prefix = input("文件名前缀(默认: file): ").strip() or "file"
            batch_rename(target_dir, prefix)
        elif choice == '2':
            auto_sort(target_dir)
        elif choice == '3':
            clean_excel(target_dir)
        elif choice == '4':
            ext = input("目标格式(默认: .txt): ").strip() or ".txt"
            if not ext.startswith('.'):
                ext = '.' + ext
            convert_format(target_dir, ext)
        else:
            print("无效选择")
        
        input("\n按回车继续...")

if __name__ == '__main__':
    main()
