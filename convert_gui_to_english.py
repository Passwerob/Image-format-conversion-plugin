#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Convert GUI Chinese text to English in app_converter.py
"""

import re

def convert_gui_text():
    """Convert GUI Chinese text to English"""
    
    # Read the file
    with open('app_converter.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Define replacement patterns for GUI text
    replacements = {
        # Window title and main labels
        r'"格式转换工具"': '"Format Converter Tool"',
        r'"支持图片、文档、表格等多种格式转换"': '"Supports conversion between various formats including images, documents, tables, etc."',
        
        # Frame labels
        r'"文件选择"': '"File Selection"',
        r'"格式信息"': '"Format Information"',
        r'"转换设置"': '"Conversion Settings"',
        r'"转换进度"': '"Conversion Progress"',
        r'"转换日志"': '"Conversion Log"',
        
        # Labels
        r'"输入文件:"': '"Input File:"',
        r'"输出目录:"': '"Output Directory:"',
        r'"源格式:"': '"Source Format:"',
        r'"目标格式:"': '"Target Format:"',
        
        # Button text
        r'"选择文件"': '"Select File"',
        r'"选择目录"': '"Select Directory"',
        r'"开始转换"': '"Start Conversion"',
        r'"退出"': '"Exit"',
        
        # Status messages
        r'"未选择文件"': '"No file selected"',
        r'"请选择目标格式"': '"Please select target format"',
        r'"就绪"': '"Ready"',
        
        # File dialog titles
        r'"选择要转换的文件"': '"Select file to convert"',
        r'"选择输出目录"': '"Select output directory"',
        
        # File type descriptions
        r'"所有支持的文件"': '"All supported files"',
        r'"图片文件"': '"Image files"',
        r'"文档文件"': '"Document files"',
        r'"表格文件"': '"Spreadsheet files"',
        r'"数据文件"': '"Data files"',
        r'"所有文件"': '"All files"',
        
        # Error and success messages
        r'"错误"': '"Error"',
        r'"成功"': '"Success"',
        r'"警告"': '"Warning"',
        r'"请选择有效的输入文件"': '"Please select a valid input file"',
        r'"请选择输出目录"': '"Please select output directory"',
        r'"请选择目标格式"': '"Please select target format"',
        r'"文件转换成功！"': '"File conversion successful!"',
        r'"转换失败"': '"Conversion failed"',
        r'"转换过程中出现错误"': '"Error occurred during conversion"',
        r'"确定要退出程序吗？"': '"Are you sure you want to exit?"',
        r'"退出"': '"Exit"',
        
        # Progress messages
        r'"开始转换..."': '"Starting conversion..."',
        r'"正在转换..."': '"Converting..."',
        r'"转换完成"': '"Conversion completed"',
        r'"转换失败"': '"Conversion failed"',
        r'"转换出错"': '"Conversion error"',
        
        # Log messages
        r'"开始转换文件:"': '"Starting conversion of file:"',
        r'"转换成功:"': '"Conversion successful:"',
        r'"转换失败:"': '"Conversion failed:"',
        r'"转换出错:"': '"Conversion error:"',
        
        # File dialog patterns
        r'filetypes=\[\s*\(\s*"所有支持的文件"': 'filetypes=[\n            ("All supported files"',
        r'\(\s*"图片文件"': '("Image files"',
        r'\(\s*"文档文件"': '("Document files"',
        r'\(\s*"表格文件"': '("Spreadsheet files"',
        r'\(\s*"数据文件"': '("Data files"',
        r'\(\s*"所有文件"': '("All files"',
    }
    
    # Apply replacements
    for pattern, replacement in replacements.items():
        content = re.sub(pattern, replacement, content)
    
    # Write back to file
    with open('app_converter.py', 'w', encoding='utf-8') as f:
        f.write(content)
    
    print("Successfully converted GUI Chinese text to English!")

if __name__ == "__main__":
    convert_gui_text() 