#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Convert Chinese messages to English in app_converter.py
"""

import re

def convert_messages():
    """Convert Chinese messages to English"""
    
    # Read the file
    with open('app_converter.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Define replacement patterns
    replacements = {
        # Success messages
        r'成功转换为 (\w+)': r'Successfully converted to \1',
        r'成功转换为PDF': 'Successfully converted to PDF',
        r'成功转换为文本': 'Successfully converted to text',
        r'成功转换为CSV': 'Successfully converted to CSV',
        r'成功转换为Excel': 'Successfully converted to Excel',
        r'成功转换为JSON': 'Successfully converted to JSON',
        r'成功转换为XML': 'Successfully converted to XML',
        r'成功转换为TXT': 'Successfully converted to TXT',
        r'成功转换为HTML': 'Successfully converted to HTML',
        r'成功转换为DOCX': 'Successfully converted to DOCX',
        r'成功转换 (\d+) 页': r'Successfully converted \1 pages',
        
        # Error messages
        r'图片转换失败': 'Image conversion failed',
        r'图片转PDF失败': 'Image to PDF conversion failed',
        r'PDF转图片失败': 'PDF to image conversion failed',
        r'PDF转文本失败': 'PDF to text conversion failed',
        r'Excel转CSV失败': 'Excel to CSV conversion failed',
        r'CSV转Excel失败': 'CSV to Excel conversion failed',
        r'Excel转JSON失败': 'Excel to JSON conversion failed',
        r'CSV转JSON失败': 'CSV to JSON conversion failed',
        r'JSON转CSV失败': 'JSON to CSV conversion failed',
        r'JSON转XML失败': 'JSON to XML conversion failed',
        r'XML转JSON失败': 'XML to JSON conversion failed',
        r'DOCX转PDF失败': 'DOCX to PDF conversion failed',
        r'DOCX转TXT失败': 'DOCX to TXT conversion failed',
        r'DOCX转HTML失败': 'DOCX to HTML conversion failed',
        r'DOC转DOCX失败': 'DOC to DOCX conversion failed',
        r'DOC转PDF失败': 'DOC to PDF conversion failed',
        r'DOC转TXT失败': 'DOC to TXT conversion failed',
        r'DOC转HTML失败': 'DOC to HTML conversion failed',
        r'Excel转HTML失败': 'Excel to HTML conversion failed',
        r'CSV转HTML失败': 'CSV to HTML conversion failed',
        r'JSON转文本失败': 'JSON to text conversion failed',
        r'XML转文本失败': 'XML to text conversion failed',
        
        # Other messages
        r'不支持的图片格式': 'Unsupported image format',
        r'不支持的源格式': 'Unsupported source format',
        r'不支持从 (\w+) 转换为 (\w+)': r'Conversion from \1 to \2 is not supported',
        r'暂不支持从 (\w+) 转换为 (\w+)': r'Conversion from \1 to \2 is not yet supported',
        r'python-docx库未安装': 'python-docx library not installed',
        r'pywin32库未安装或Microsoft Word不可用': 'pywin32 library not installed or Microsoft Word not available',
        
        # Comments and docstrings
        r'"""PDF转图片"""': '"""PDF to image conversion"""',
        r'"""PDF转文本"""': '"""PDF to text conversion"""',
        r'"""Excel转CSV"""': '"""Excel to CSV conversion"""',
        r'"""CSV转Excel"""': '"""CSV to Excel conversion"""',
        r'"""Excel转JSON"""': '"""Excel to JSON conversion"""',
        r'"""CSV转JSON"""': '"""CSV to JSON conversion"""',
        r'"""JSON转CSV"""': '"""JSON to CSV conversion"""',
        r'"""JSON转XML"""': '"""JSON to XML conversion"""',
        r'"""XML转JSON"""': '"""XML to JSON conversion"""',
        r'"""DOCX转PDF"""': '"""DOCX to PDF conversion"""',
        r'"""DOCX转TXT"""': '"""DOCX to TXT conversion"""',
        r'"""DOCX转HTML"""': '"""DOCX to HTML conversion"""',
        r'"""DOC转DOCX"""': '"""DOC to DOCX conversion"""',
        r'"""DOC转PDF"""': '"""DOC to PDF conversion"""',
        r'"""DOC转TXT"""': '"""DOC to TXT conversion"""',
        r'"""DOC转HTML"""': '"""DOC to HTML conversion"""',
    }
    
    # Apply replacements
    for pattern, replacement in replacements.items():
        content = re.sub(pattern, replacement, content)
    
    # Write back to file
    with open('app_converter.py', 'w', encoding='utf-8') as f:
        f.write(content)
    
    print("Successfully converted Chinese messages to English!")

if __name__ == "__main__":
    convert_messages() 