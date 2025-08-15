#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
应用程序打包脚本
使用PyInstaller将格式转换工具打包成独立的可执行文件
"""

import os
import sys
import subprocess
import shutil
from pathlib import Path

def check_dependencies():
    """检查必要的依赖"""
    print("检查依赖...")
    
    required_packages = [
        'pyinstaller',
        'pillow',
        'pymupdf',
        'reportlab',
        'pandas',
        'openpyxl'
    ]
    
    missing_packages = []
    
    for package in required_packages:
        try:
            __import__(package.replace('-', '_'))
            print(f"✓ {package}")
        except ImportError:
            missing_packages.append(package)
            print(f"✗ {package} - 未安装")
    
    if missing_packages:
        print(f"\n需要安装以下包: {', '.join(missing_packages)}")
        print("运行: pip install " + " ".join(missing_packages))
        return False
    
    return True

def create_spec_file():
    """创建PyInstaller规格文件"""
    spec_content = '''# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['app_converter.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[
        'PIL._tkinter_finder',
        'reportlab.pdfbase.ttfonts',
        'reportlab.pdfbase.pdfmetrics',
        'reportlab.lib.styles',
        'reportlab.platypus',
        'pandas',
        'openpyxl',
        'fitz',
        'xml.etree.ElementTree',
        'json',
        'io',
        'base64',
        'threading',
        'pathlib'
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='格式转换工具',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)
'''
    
    with open('app_converter.spec', 'w', encoding='utf-8') as f:
        f.write(spec_content)
    
    print("✓ 创建了PyInstaller规格文件")

def build_app():
    """构建应用程序"""
    print("\n开始构建应用程序...")
    
    # 检查是否存在app_converter.py
    if not os.path.exists('app_converter.py'):
        print("错误: 找不到app_converter.py文件")
        return False
    
    # 创建spec文件
    create_spec_file()
    
    # 运行PyInstaller
    try:
        cmd = ['pyinstaller', '--clean', 'app_converter.spec']
        print(f"执行命令: {' '.join(cmd)}")
        
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        
        if result.returncode == 0:
            print("✓ 应用程序构建成功！")
            print(f"输出目录: {os.path.abspath('dist')}")
            return True
        else:
            print("✗ 构建失败")
            print("错误输出:")
            print(result.stderr)
            return False
            
    except Exception as e:
        print(f"✗ 构建过程中出现错误: {str(e)}")
        return False

def create_installer():
    """创建安装包"""
    print("\n创建安装包...")
    
    # 创建安装目录
    installer_dir = "格式转换工具_安装包"
    if os.path.exists(installer_dir):
        shutil.rmtree(installer_dir)
    
    os.makedirs(installer_dir)
    
    # 复制可执行文件
    exe_path = os.path.join("dist", "格式转换工具.exe")
    if os.path.exists(exe_path):
        shutil.copy2(exe_path, installer_dir)
        print("✓ 复制可执行文件")
    else:
        print("✗ 找不到可执行文件")
        return False
    
    # 复制README文件
    if os.path.exists("README.md"):
        shutil.copy2("README.md", installer_dir)
        print("✓ 复制说明文档")
    
    # 创建使用说明
    readme_content = """# 格式转换工具

## 使用说明

1. 双击"格式转换工具.exe"启动程序
2. 点击"选择文件"按钮选择要转换的文件
3. 点击"选择目录"按钮选择输出目录
4. 从下拉菜单中选择目标格式
5. 点击"开始转换"按钮开始转换

## 支持的格式

### 图片格式
- 输入: JPG, JPEG, PNG, BMP, TIFF, TIF, WebP, GIF
- 输出: JPG, PNG, BMP, TIFF, WebP, PDF

### 文档格式
- 输入: PDF, TXT, DOCX, DOC
- 输出: PDF, TXT, HTML

### 表格格式
- 输入: XLSX, XLS, CSV
- 输出: CSV, JSON, HTML

### 数据格式
- 输入: JSON, XML
- 输出: XML, TXT, CSV

## 注意事项

1. 转换DOC文件需要安装Microsoft Word
2. 某些转换可能需要较长时间，请耐心等待
3. 建议在转换大文件前先备份原文件

## 系统要求

- Windows 10/11
- 足够的磁盘空间
- 内存: 至少2GB
"""
    
    with open(os.path.join(installer_dir, "使用说明.txt"), 'w', encoding='utf-8') as f:
        f.write(readme_content)
    
    print("✓ 创建使用说明")
    print(f"✓ 安装包已创建: {installer_dir}")
    
    return True

def main():
    """主函数"""
    print("格式转换工具 - 应用程序打包器")
    print("=" * 50)
    
    # 检查依赖
    if not check_dependencies():
        print("\n请先安装必要的依赖包")
        return
    
    # 构建应用程序
    if build_app():
        # 创建安装包
        create_installer()
        
        print("\n" + "=" * 50)
        print("打包完成！")
        print("可执行文件位置: dist/格式转换工具.exe")
        print("安装包位置: 格式转换工具_安装包/")
        print("\n您可以将安装包分发给其他用户使用。")
    else:
        print("\n打包失败，请检查错误信息。")

if __name__ == "__main__":
    main() 