#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试DOCX和DOC文件转换功能
"""

import os
import sys
from format_converter import FormatConverter

def test_docx_conversion():
    """测试DOCX文件转换功能"""
    print("=== 测试DOCX文件转换功能 ===")
    
    converter = FormatConverter()
    
    # 检查支持的格式
    print(f"支持的DOCX转换格式: {converter.get_convertible_formats('docx')}")
    
    # 测试文件路径（需要用户提供实际的docx文件）
    test_docx = "test.docx"  # 请替换为实际的docx文件路径
    
    if not os.path.exists(test_docx):
        print(f"测试文件不存在: {test_docx}")
        print("请创建一个测试用的docx文件")
        return
    
    # 测试转换为TXT
    output_txt = "output.txt"
    success, message = converter.convert_docx_to_txt(test_docx, output_txt)
    print(f"DOCX转TXT: {message}")
    
    # 测试转换为HTML
    output_html = "output.html"
    success, message = converter.convert_docx_to_html(test_docx, output_html)
    print(f"DOCX转HTML: {message}")
    
    # 测试转换为PDF
    output_pdf = "output.pdf"
    success, message = converter.convert_docx_to_pdf(test_docx, output_pdf)
    print(f"DOCX转PDF: {message}")

def test_doc_conversion():
    """测试DOC文件转换功能"""
    print("\n=== 测试DOC文件转换功能 ===")
    
    converter = FormatConverter()
    
    # 检查支持的格式
    print(f"支持的DOC转换格式: {converter.get_convertible_formats('doc')}")
    
    # 测试文件路径（需要用户提供实际的doc文件）
    test_doc = "test.doc"  # 请替换为实际的doc文件路径
    
    if not os.path.exists(test_doc):
        print(f"测试文件不存在: {test_doc}")
        print("请创建一个测试用的doc文件")
        return
    
    # 测试转换为DOCX
    output_docx = "output.docx"
    success, message = converter.convert_doc_to_docx(test_doc, output_docx)
    print(f"DOC转DOCX: {message}")
    
    # 测试转换为TXT
    output_txt = "output_from_doc.txt"
    success, message = converter.convert_doc_to_txt(test_doc, output_txt)
    print(f"DOC转TXT: {message}")
    
    # 测试转换为HTML
    output_html = "output_from_doc.html"
    success, message = converter.convert_doc_to_html(test_doc, output_html)
    print(f"DOC转HTML: {message}")
    
    # 测试转换为PDF
    output_pdf = "output_from_doc.pdf"
    success, message = converter.convert_doc_to_pdf(test_doc, output_pdf)
    print(f"DOC转PDF: {message}")

def main():
    """主函数"""
    print("DOCX和DOC文件转换功能测试")
    print("=" * 50)
    
    # 检查依赖
    try:
        from docx import Document
        print("✓ python-docx 已安装")
    except ImportError:
        print("✗ python-docx 未安装，请运行: pip install python-docx")
        return
    
    try:
        import win32com.client
        print("✓ pywin32 已安装")
    except ImportError:
        print("✗ pywin32 未安装，请运行: pip install pywin32")
        print("注意: DOC文件转换需要Microsoft Word")
    
    # 运行测试
    test_docx_conversion()
    test_doc_conversion()
    
    print("\n测试完成！")
    print("请检查生成的输出文件以验证转换结果。")

if __name__ == "__main__":
    main() 