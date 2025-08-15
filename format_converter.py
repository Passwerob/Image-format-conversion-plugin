#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通用格式转换工具
支持图片、PDF、文档等常见格式的相互转换
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import threading
from PIL import Image, ImageDraw, ImageFont
try:
    import fitz  # PyMuPDF
except ImportError:
    try:
        import PyMuPDF as fitz
    except ImportError:
        print("错误: 请安装 PyMuPDF: pip install PyMuPDF")
        sys.exit(1)
import argparse
import io
import base64
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.utils import ImageReader
import pandas as pd
import json
import xml.etree.ElementTree as ET
try:
    from docx import Document
except ImportError:
    print("警告: 请安装 python-docx: pip install python-docx")
try:
    import win32com.client
except ImportError:
    print("警告: 请安装 pywin32: pip install pywin32")


class FormatConverter:
    def __init__(self):
        # 支持的格式和转换规则
        self.supported_formats = {
            # 图片格式
            'jpg': ['png', 'bmp', 'tiff', 'webp', 'pdf'],
            'jpeg': ['png', 'bmp', 'tiff', 'webp', 'pdf'],
            'png': ['jpg', 'bmp', 'tiff', 'webp', 'pdf'],
            'bmp': ['jpg', 'png', 'tiff', 'webp', 'pdf'],
            'tiff': ['jpg', 'png', 'bmp', 'webp', 'pdf'],
            'tif': ['jpg', 'png', 'bmp', 'webp', 'pdf'],
            'webp': ['jpg', 'png', 'bmp', 'tiff', 'pdf'],
            'gif': ['jpg', 'png', 'bmp', 'tiff', 'webp', 'pdf'],
            
            # 文档格式
            'pdf': ['jpg', 'png', 'txt'],
            'txt': ['pdf'],
            'docx': ['pdf', 'txt', 'html'],
            'doc': ['pdf', 'txt', 'html', 'docx'],
            
            # 表格格式
            'xlsx': ['csv', 'json', 'html'],
            'xls': ['csv', 'json', 'html'],
            'csv': ['xlsx', 'json', 'html'],
            
            # 数据格式
            'json': ['xml', 'txt', 'csv'],
            'xml': ['json', 'txt', 'csv'],
        }
        
        # 格式描述
        self.format_descriptions = {
            'jpg': 'JPEG图片格式',
            'jpeg': 'JPEG图片格式',
            'png': 'PNG图片格式',
            'bmp': 'BMP位图格式',
            'tiff': 'TIFF图片格式',
            'tif': 'TIFF图片格式',
            'webp': 'WebP图片格式',
            'gif': 'GIF动画格式',
            'pdf': 'PDF文档格式',
            'txt': '纯文本格式',
            'xlsx': 'Excel表格格式',
            'xls': 'Excel表格格式',
            'csv': 'CSV表格格式',
            'json': 'JSON数据格式',
            'xml': 'XML数据格式',
            'html': 'HTML网页格式',
            'docx': 'Word文档格式(.docx)',
            'doc': 'Word文档格式(.doc)',
        }
        
    def get_file_extension(self, file_path):
        """获取文件扩展名"""
        return Path(file_path).suffix.lower().lstrip('.')
    
    def is_supported_format(self, format_name):
        """检查格式是否支持"""
        return format_name in self.supported_formats
    
    def get_convertible_formats(self, source_format):
        """获取可转换的目标格式"""
        return self.supported_formats.get(source_format, [])
    
    def convert_image_to_image(self, input_path, output_path, target_format, quality=95):
        """图片格式转换"""
        try:
            with Image.open(input_path) as img:
                # 处理RGBA模式转换为RGB
                if img.mode in ('RGBA', 'LA', 'P'):
                    if target_format.lower() in ['jpg', 'jpeg']:
                        # 创建白色背景
                        background = Image.new('RGB', img.size, (255, 255, 255))
                        if img.mode == 'P':
                            img = img.convert('RGBA')
                        background.paste(img, mask=img.split()[-1] if img.mode == 'RGBA' else None)
                        img = background
                    else:
                        img = img.convert('RGBA')
                
                # 保存图片
                if target_format.lower() in ['jpg', 'jpeg']:
                    img.save(output_path, 'JPEG', quality=quality, optimize=True)
                elif target_format.lower() == 'png':
                    img.save(output_path, 'PNG', optimize=True)
                elif target_format.lower() == 'bmp':
                    img.save(output_path, 'BMP')
                elif target_format.lower() == 'tiff':
                    img.save(output_path, 'TIFF', compression='tiff_lzw')
                elif target_format.lower() == 'webp':
                    img.save(output_path, 'WEBP', quality=quality)
                elif target_format.lower() == 'gif':
                    img.save(output_path, 'GIF')
                else:
                    raise ValueError(f"不支持的图片格式: {target_format}")
                
            return True, f"成功转换为 {target_format.upper()}"
        except Exception as e:
            return False, f"图片转换失败: {str(e)}"
    
    def convert_image_to_pdf(self, input_path, output_path):
        """图片转PDF"""
        try:
            with Image.open(input_path) as img:
                if img.mode in ('RGBA', 'LA', 'P'):
                    img = img.convert('RGB')
                
                # 创建PDF
                from reportlab.pdfgen import canvas
                from reportlab.lib.pagesizes import A4
                
                page_width, page_height = A4
                img_width, img_height = img.size
                scale = min(page_width / img_width, page_height / img_height) * 0.8
                
                new_width = int(img_width * scale)
                new_height = int(img_height * scale)
                
                # 保存临时图片
                temp_img_path = output_path + '.temp.jpg'
                img.save(temp_img_path, 'JPEG', quality=95)
                
                # 创建PDF
                c = canvas.Canvas(output_path, pagesize=(page_width, page_height))
                x = (page_width - new_width) / 2
                y = (page_height - new_height) / 2
                c.drawImage(temp_img_path, x, y, width=new_width, height=new_height)
                c.save()
                
                # 删除临时文件
                os.remove(temp_img_path)
                
            return True, "成功转换为PDF"
        except Exception as e:
            return False, f"图片转PDF失败: {str(e)}"
    
    def convert_pdf_to_images(self, input_path, output_dir, format='jpg', dpi=300):
        """PDF转图片"""
        try:
            pdf_document = fitz.open(input_path)
            os.makedirs(output_dir, exist_ok=True)
            pdf_name = Path(input_path).stem
            
            converted_count = 0
            for page_num in range(len(pdf_document)):
                page = pdf_document.load_page(page_num)
                mat = fitz.Matrix(dpi/72, dpi/72)
                pix = page.get_pixmap(matrix=mat)
                
                img_data = pix.tobytes("ppm")
                img = Image.open(io.BytesIO(img_data))
                
                output_filename = f"{pdf_name}_page_{page_num + 1:03d}.{format}"
                output_path = os.path.join(output_dir, output_filename)
                
                if format.lower() in ['jpg', 'jpeg']:
                    img.save(output_path, 'JPEG', quality=95)
                elif format.lower() == 'png':
                    img.save(output_path, 'PNG')
                elif format.lower() == 'bmp':
                    img.save(output_path, 'BMP')
                elif format.lower() == 'tiff':
                    img.save(output_path, 'TIFF')
                elif format.lower() == 'webp':
                    img.save(output_path, 'WEBP', quality=95)
                
                converted_count += 1
            
            pdf_document.close()
            return True, f"成功转换 {converted_count} 页"
        except Exception as e:
            return False, f"PDF转图片失败: {str(e)}"
    
    def convert_pdf_to_text(self, input_path, output_path):
        """PDF转文本"""
        try:
            pdf_document = fitz.open(input_path)
            text_content = []
            
            for page_num in range(len(pdf_document)):
                page = pdf_document.load_page(page_num)
                text_content.append(page.get_text())
            
            pdf_document.close()
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(text_content))
            
            return True, "成功转换为文本"
        except Exception as e:
            return False, f"PDF转文本失败: {str(e)}"
    
    def convert_excel_to_csv(self, input_path, output_path, sheet_name=None):
        """Excel转CSV"""
        try:
            # 读取Excel文件
            if sheet_name:
                df = pd.read_excel(input_path, sheet_name=sheet_name)
            else:
                df = pd.read_excel(input_path)
            
            # 保存为CSV
            df.to_csv(output_path, index=False, encoding='utf-8-sig')
            
            return True, "成功转换为CSV"
        except Exception as e:
            return False, f"Excel转CSV失败: {str(e)}"
    
    def convert_csv_to_excel(self, input_path, output_path):
        """CSV转Excel"""
        try:
            # 读取CSV文件
            df = pd.read_csv(input_path, encoding='utf-8')
            
            # 保存为Excel
            df.to_excel(output_path, index=False, engine='openpyxl')
            
            return True, "成功转换为Excel"
        except Exception as e:
            return False, f"CSV转Excel失败: {str(e)}"
    
    def convert_excel_to_json(self, input_path, output_path, sheet_name=None):
        """Excel转JSON"""
        try:
            # 读取Excel文件
            if sheet_name:
                df = pd.read_excel(input_path, sheet_name=sheet_name)
            else:
                df = pd.read_excel(input_path)
            
            # 转换为JSON
            data = df.to_dict('records')
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            
            return True, "成功转换为JSON"
        except Exception as e:
            return False, f"Excel转JSON失败: {str(e)}"
    
    def convert_csv_to_json(self, input_path, output_path):
        """CSV转JSON"""
        try:
            # 读取CSV文件
            df = pd.read_csv(input_path, encoding='utf-8')
            
            # 转换为JSON
            data = df.to_dict('records')
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            
            return True, "成功转换为JSON"
        except Exception as e:
            return False, f"CSV转JSON失败: {str(e)}"
    
    def convert_json_to_csv(self, input_path, output_path):
        """JSON转CSV"""
        try:
            # 读取JSON文件
            with open(input_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            # 转换为DataFrame
            df = pd.DataFrame(data)
            
            # 保存为CSV
            df.to_csv(output_path, index=False, encoding='utf-8-sig')
            
            return True, "成功转换为CSV"
        except Exception as e:
            return False, f"JSON转CSV失败: {str(e)}"
    
    def convert_json_to_xml(self, input_path, output_path):
        """JSON转XML"""
        try:
            with open(input_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            def dict_to_xml(data, root_name='root'):
                root = ET.Element(root_name)
                
                if isinstance(data, dict):
                    for key, value in data.items():
                        child = dict_to_xml(value, key)
                        root.append(child)
                elif isinstance(data, list):
                    for item in data:
                        child = dict_to_xml(item, 'item')
                        root.append(child)
                else:
                    root.text = str(data)
                
                return root
            
            root = dict_to_xml(data)
            tree = ET.ElementTree(root)
            tree.write(output_path, encoding='utf-8', xml_declaration=True)
            
            return True, "成功转换为XML"
        except Exception as e:
            return False, f"JSON转XML失败: {str(e)}"
    
    def convert_xml_to_json(self, input_path, output_path):
        """XML转JSON"""
        try:
            tree = ET.parse(input_path)
            root = tree.getroot()
            
            def xml_to_dict(element):
                result = {}
                
                for child in element:
                    if len(child) == 0:
                        result[child.tag] = child.text
                    else:
                        result[child.tag] = xml_to_dict(child)
                
                return result
            
            data = xml_to_dict(root)
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
            
            return True, "成功转换为JSON"
        except Exception as e:
            return False, f"XML转JSON失败: {str(e)}"
    
    def convert_docx_to_pdf(self, input_path, output_path):
        """DOCX转PDF"""
        try:
            # 使用python-docx读取文档
            doc = Document(input_path)
            
            # 提取文本内容
            text_content = []
            for paragraph in doc.paragraphs:
                text_content.append(paragraph.text)
            
            # 创建PDF
            from reportlab.pdfgen import canvas
            from reportlab.lib.pagesizes import A4
            from reportlab.pdfbase import pdfmetrics
            from reportlab.pdfbase.ttfonts import TTFont
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.platypus import SimpleDocTemplate, Paragraph
            
            # 注册中文字体（如果有的话）
            try:
                pdfmetrics.registerFont(TTFont('SimSun', 'simsun.ttc'))
                font_name = 'SimSun'
            except:
                font_name = 'Helvetica'
            
            doc_pdf = SimpleDocTemplate(output_path, pagesize=A4)
            styles = getSampleStyleSheet()
            story = []
            
            for text in text_content:
                if text.strip():
                    p = Paragraph(text, styles['Normal'])
                    story.append(p)
            
            doc_pdf.build(story)
            return True, "成功转换为PDF"
        except Exception as e:
            return False, f"DOCX转PDF失败: {str(e)}"
    
    def convert_docx_to_txt(self, input_path, output_path):
        """DOCX转TXT"""
        try:
            doc = Document(input_path)
            text_content = []
            
            for paragraph in doc.paragraphs:
                text_content.append(paragraph.text)
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(text_content))
            
            return True, "成功转换为TXT"
        except Exception as e:
            return False, f"DOCX转TXT失败: {str(e)}"
    
    def convert_docx_to_html(self, input_path, output_path):
        """DOCX转HTML"""
        try:
            doc = Document(input_path)
            html_content = ['<!DOCTYPE html>', '<html>', '<head>', 
                          '<meta charset="utf-8">', '<title>转换的文档</title>', 
                          '</head>', '<body>']
            
            for paragraph in doc.paragraphs:
                if paragraph.text.strip():
                    html_content.append(f'<p>{paragraph.text}</p>')
            
            html_content.extend(['</body>', '</html>'])
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(html_content))
            
            return True, "成功转换为HTML"
        except Exception as e:
            return False, f"DOCX转HTML失败: {str(e)}"
    
    def convert_doc_to_docx(self, input_path, output_path):
        """DOC转DOCX"""
        try:
            # 使用win32com.client转换
            import win32com.client
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            
            doc = word.Documents.Open(input_path)
            doc.SaveAs(output_path, FileFormat=16)  # 16 = docx格式
            doc.Close()
            word.Quit()
            
            return True, "成功转换为DOCX"
        except Exception as e:
            return False, f"DOC转DOCX失败: {str(e)}"
    
    def convert_doc_to_pdf(self, input_path, output_path):
        """DOC转PDF"""
        try:
            # 先转换为docx，再转换为pdf
            temp_docx = output_path.replace('.pdf', '_temp.docx')
            success, msg = self.convert_doc_to_docx(input_path, temp_docx)
            
            if success:
                success, msg = self.convert_docx_to_pdf(temp_docx, output_path)
                # 删除临时文件
                if os.path.exists(temp_docx):
                    os.remove(temp_docx)
                return success, msg
            else:
                return False, f"DOC转PDF失败: {msg}"
        except Exception as e:
            return False, f"DOC转PDF失败: {str(e)}"
    
    def convert_doc_to_txt(self, input_path, output_path):
        """DOC转TXT"""
        try:
            # 先转换为docx，再转换为txt
            temp_docx = output_path.replace('.txt', '_temp.docx')
            success, msg = self.convert_doc_to_docx(input_path, temp_docx)
            
            if success:
                success, msg = self.convert_docx_to_txt(temp_docx, output_path)
                # 删除临时文件
                if os.path.exists(temp_docx):
                    os.remove(temp_docx)
                return success, msg
            else:
                return False, f"DOC转TXT失败: {msg}"
        except Exception as e:
            return False, f"DOC转TXT失败: {str(e)}"
    
    def convert_doc_to_html(self, input_path, output_path):
        """DOC转HTML"""
        try:
            # 先转换为docx，再转换为html
            temp_docx = output_path.replace('.html', '_temp.docx')
            success, msg = self.convert_doc_to_docx(input_path, temp_docx)
            
            if success:
                success, msg = self.convert_docx_to_html(temp_docx, output_path)
                # 删除临时文件
                if os.path.exists(temp_docx):
                    os.remove(temp_docx)
                return success, msg
            else:
                return False, f"DOC转HTML失败: {msg}"
        except Exception as e:
            return False, f"DOC转HTML失败: {str(e)}"
    
    def convert_file(self, input_path, output_path, target_format, **kwargs):
        """通用转换函数"""
        source_format = self.get_file_extension(input_path)
        
        if not self.is_supported_format(source_format):
            return False, f"不支持的源格式: {source_format}"
        
        if target_format not in self.get_convertible_formats(source_format):
            return False, f"不支持从 {source_format} 转换为 {target_format}"
        
        # 根据源格式和目标格式选择转换方法
        if source_format in ['jpg', 'jpeg', 'png', 'bmp', 'tiff', 'tif', 'webp', 'gif']:
            if target_format in ['jpg', 'jpeg', 'png', 'bmp', 'tiff', 'tif', 'webp', 'gif']:
                return self.convert_image_to_image(input_path, output_path, target_format)
            elif target_format == 'pdf':
                return self.convert_image_to_pdf(input_path, output_path)
        
        elif source_format == 'pdf':
            if target_format in ['jpg', 'jpeg', 'png', 'bmp', 'tiff', 'tif', 'webp']:
                output_dir = os.path.dirname(output_path)
                return self.convert_pdf_to_images(input_path, output_dir, target_format)
            elif target_format == 'txt':
                return self.convert_pdf_to_text(input_path, output_path)
        
        elif source_format in ['xlsx', 'xls']:
            if target_format == 'csv':
                return self.convert_excel_to_csv(input_path, output_path)
            elif target_format == 'json':
                return self.convert_excel_to_json(input_path, output_path)
            elif target_format == 'html':
                try:
                    df = pd.read_excel(input_path)
                    df.to_html(output_path, index=False)
                    return True, "成功转换为HTML"
                except Exception as e:
                    return False, f"Excel转HTML失败: {str(e)}"
        
        elif source_format == 'csv':
            if target_format == 'xlsx':
                return self.convert_csv_to_excel(input_path, output_path)
            elif target_format == 'json':
                return self.convert_csv_to_json(input_path, output_path)
            elif target_format == 'html':
                try:
                    df = pd.read_csv(input_path, encoding='utf-8')
                    df.to_html(output_path, index=False)
                    return True, "成功转换为HTML"
                except Exception as e:
                    return False, f"CSV转HTML失败: {str(e)}"
        
        elif source_format == 'json':
            if target_format == 'xml':
                return self.convert_json_to_xml(input_path, output_path)
            elif target_format == 'csv':
                return self.convert_json_to_csv(input_path, output_path)
            elif target_format == 'txt':
                try:
                    with open(input_path, 'r', encoding='utf-8') as f:
                        data = json.load(f)
                    with open(output_path, 'w', encoding='utf-8') as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                    return True, "成功转换为文本"
                except Exception as e:
                    return False, f"JSON转文本失败: {str(e)}"
        
        elif source_format == 'xml':
            if target_format == 'json':
                return self.convert_xml_to_json(input_path, output_path)
            elif target_format == 'txt':
                try:
                    tree = ET.parse(input_path)
                    with open(output_path, 'w', encoding='utf-8') as f:
                        f.write(ET.tostring(tree.getroot(), encoding='unicode', pretty_print=True))
                    return True, "成功转换为文本"
                except Exception as e:
                    return False, f"XML转文本失败: {str(e)}"
        
        elif source_format == 'docx':
            if target_format == 'pdf':
                return self.convert_docx_to_pdf(input_path, output_path)
            elif target_format == 'txt':
                return self.convert_docx_to_txt(input_path, output_path)
            elif target_format == 'html':
                return self.convert_docx_to_html(input_path, output_path)
        
        elif source_format == 'doc':
            if target_format == 'docx':
                return self.convert_doc_to_docx(input_path, output_path)
            elif target_format == 'pdf':
                return self.convert_doc_to_pdf(input_path, output_path)
            elif target_format == 'txt':
                return self.convert_doc_to_txt(input_path, output_path)
            elif target_format == 'html':
                return self.convert_doc_to_html(input_path, output_path)
        
        return False, f"暂不支持从 {source_format} 转换为 {target_format}"


class FormatConverterGUI:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("通用格式转换工具")
        self.root.geometry("700x600")
        self.root.resizable(True, True)
        
        self.converter = FormatConverter()
        self.setup_ui()
        
    def setup_ui(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # 文件选择区域
        ttk.Label(main_frame, text="输入文件:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.file_var = tk.StringVar()
        ttk.Entry(main_frame, textvariable=self.file_var, width=60).grid(row=0, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="选择文件", command=self.select_file).grid(row=0, column=2, padx=5)
        
        # 输出目录
        ttk.Label(main_frame, text="输出目录:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.output_var = tk.StringVar()
        ttk.Entry(main_frame, textvariable=self.output_var, width=60).grid(row=1, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="选择目录", command=self.select_output_dir).grid(row=1, column=2, padx=5)
        
        # 格式信息显示
        info_frame = ttk.LabelFrame(main_frame, text="格式信息", padding="10")
        info_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        info_frame.columnconfigure(1, weight=1)
        
        self.source_format_var = tk.StringVar(value="未选择文件")
        self.target_format_var = tk.StringVar(value="请选择目标格式")
        
        ttk.Label(info_frame, text="源格式:").grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, textvariable=self.source_format_var).grid(row=0, column=1, sticky=tk.W, padx=5)
        
        ttk.Label(info_frame, text="目标格式:").grid(row=1, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, textvariable=self.target_format_var).grid(row=1, column=1, sticky=tk.W, padx=5)
        
        # 目标格式选择
        format_frame = ttk.LabelFrame(main_frame, text="转换设置", padding="10")
        format_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        format_frame.columnconfigure(1, weight=1)
        
        ttk.Label(format_frame, text="目标格式:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.target_format_combo = ttk.Combobox(format_frame, state="readonly", width=20)
        self.target_format_combo.grid(row=0, column=1, sticky=tk.W, padx=5)
        self.target_format_combo.bind('<<ComboboxSelected>>', self.on_format_selected)
        
        # 进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        # 状态标签
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(main_frame, textvariable=self.status_var).grid(row=5, column=0, columnspan=3, pady=5)
        
        # 转换按钮
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=6, column=0, columnspan=3, pady=10)
        
        self.convert_btn = ttk.Button(button_frame, text="开始转换", command=self.start_conversion)
        self.convert_btn.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(button_frame, text="退出", command=self.root.quit).pack(side=tk.LEFT, padx=5)
        
        # 日志区域
        log_frame = ttk.LabelFrame(main_frame, text="转换日志", padding="5")
        log_frame.grid(row=7, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        main_frame.rowconfigure(7, weight=1)
        
        self.log_text = tk.Text(log_frame, height=12, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
    def select_file(self):
        files = filedialog.askopenfilenames(
            title="选择文件",
            filetypes=[
                ("所有支持的文件", "*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif;*.webp;*.gif;*.pdf;*.docx;*.txt;*.html;*.xlsx;*.csv;*.json;*.xml"),
                ("图片文件", "*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif;*.webp;*.gif"),
                ("PDF文件", "*.pdf"),
                ("文档文件", "*.docx;*.txt;*.html"),
                ("表格文件", "*.xlsx;*.csv"),
                ("数据文件", "*.json;*.xml"),
                ("所有文件", "*.*")
            ]
        )
        if files:
            self.file_var.set(";".join(files))
            self.update_format_info()
    
    def select_output_dir(self):
        folder = filedialog.askdirectory(title="选择输出目录")
        if folder:
            self.output_var.set(folder)
    
    def update_format_info(self):
        files = self.file_var.get().strip()
        if files:
            first_file = files.split(";")[0]
            source_format = self.converter.get_file_extension(first_file)
            
            if self.converter.is_supported_format(source_format):
                self.source_format_var.set(f"{source_format.upper()} - {self.converter.format_descriptions.get(source_format, '')}")
                
                # 更新目标格式选项
                convertible_formats = self.converter.get_convertible_formats(source_format)
                self.target_format_combo['values'] = convertible_formats
                if convertible_formats:
                    self.target_format_combo.set(convertible_formats[0])
                    self.target_format_var.set(f"{convertible_formats[0].upper()} - {self.converter.format_descriptions.get(convertible_formats[0], '')}")
            else:
                self.source_format_var.set(f"{source_format.upper()} - 不支持的格式")
                self.target_format_combo['values'] = []
                self.target_format_var.set("不支持转换")
    
    def on_format_selected(self, event):
        selected_format = self.target_format_combo.get()
        if selected_format:
            self.target_format_var.set(f"{selected_format.upper()} - {self.converter.format_descriptions.get(selected_format, '')}")
    
    def log_message(self, message):
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def update_progress(self, progress, status):
        self.progress_var.set(progress)
        self.status_var.set(status)
        self.root.update_idletasks()
    
    def start_conversion(self):
        files = self.file_var.get().strip()
        output_dir = self.output_var.get().strip()
        target_format = self.target_format_combo.get()
        
        if not files:
            messagebox.showerror("错误", "请选择输入文件")
            return
        
        if not output_dir:
            messagebox.showerror("错误", "请选择输出目录")
            return
        
        if not target_format:
            messagebox.showerror("错误", "请选择目标格式")
            return
        
        # 禁用转换按钮
        self.convert_btn.config(state="disabled")
        
        # 在新线程中执行转换
        thread = threading.Thread(target=self.convert_files, args=(
            files.split(";"), output_dir, target_format
        ))
        thread.daemon = True
        thread.start()
    
    def convert_files(self, files, output_dir, target_format):
        try:
            self.log_message("开始转换...")
            os.makedirs(output_dir, exist_ok=True)
            
            success_count = 0
            total_files = len(files)
            
            for i, file_path in enumerate(files):
                self.update_progress((i / total_files) * 100, f"正在处理: {Path(file_path).name}")
                
                source_format = self.converter.get_file_extension(file_path)
                file_name = Path(file_path).stem
                
                # 生成输出文件名
                if target_format in ['jpg', 'jpeg', 'png', 'bmp', 'tiff', 'tif', 'webp', 'gif']:
                    output_filename = f"{file_name}.{target_format}"
                elif target_format == 'pdf':
                    output_filename = f"{file_name}.pdf"
                elif target_format == 'txt':
                    output_filename = f"{file_name}.txt"
                elif target_format == 'csv':
                    output_filename = f"{file_name}.csv"
                elif target_format == 'xlsx':
                    output_filename = f"{file_name}.xlsx"
                elif target_format == 'json':
                    output_filename = f"{file_name}.json"
                elif target_format == 'xml':
                    output_filename = f"{file_name}.xml"
                else:
                    output_filename = f"{file_name}.{target_format}"
                
                output_path = os.path.join(output_dir, output_filename)
                
                # 执行转换
                success, message = self.converter.convert_file(file_path, output_path, target_format)
                
                if success:
                    success_count += 1
                    self.log_message(f"✅ {Path(file_path).name}: {message}")
                else:
                    self.log_message(f"❌ {Path(file_path).name}: {message}")
            
            self.update_progress(100, "转换完成")
            self.log_message(f"转换完成: {success_count}/{total_files} 个文件成功")
            
            if success_count == total_files:
                messagebox.showinfo("完成", "所有文件转换完成！")
            else:
                messagebox.showwarning("完成", f"转换完成，但有 {total_files - success_count} 个文件失败")
        
        except Exception as e:
            self.log_message(f"转换过程中发生错误: {str(e)}")
            messagebox.showerror("错误", f"转换失败: {str(e)}")
        finally:
            self.convert_btn.config(state="normal")
            self.update_progress(0, "就绪")
    
    def run(self):
        self.root.mainloop()


def main():
    parser = argparse.ArgumentParser(description="通用格式转换工具")
    parser.add_argument("input", nargs='?', help="输入文件或包含文件的目录")
    parser.add_argument("-o", "--output", help="输出目录", default="./output")
    parser.add_argument("-f", "--format", help="目标格式")
    parser.add_argument("--gui", action="store_true", help="启动图形界面")
    
    args = parser.parse_args()
    
    # 如果没有提供参数或指定了--gui，启动GUI
    if not args.input or args.gui:
        # 启动GUI
        app = FormatConverterGUI()
        app.run()
        return
    
    # 命令行模式
    converter = FormatConverter()
    
    if not args.format:
        print("错误: 请指定目标格式 (-f/--format)")
        return
    
    if os.path.isfile(args.input):
        # 单文件转换
        file_name = Path(args.input).stem
        output_path = os.path.join(args.output, f"{file_name}.{args.format}")
        os.makedirs(args.output, exist_ok=True)
        
        success, message = converter.convert_file(args.input, output_path, args.format)
        print(message)
    elif os.path.isdir(args.input):
        # 批量转换
        converter = FormatConverter()
        supported_files = []
        
        for file in os.listdir(args.input):
            file_path = os.path.join(args.input, file)
            if os.path.isfile(file_path):
                source_format = converter.get_file_extension(file_path)
                if converter.is_supported_format(source_format):
                    supported_files.append(file_path)
        
        if supported_files:
            os.makedirs(args.output, exist_ok=True)
            
            for file_path in supported_files:
                file_name = Path(file_path).stem
                output_path = os.path.join(args.output, f"{file_name}.{args.format}")
                
                success, message = converter.convert_file(file_path, output_path, args.format)
                print(f"{Path(file_path).name}: {message}")
        else:
            print("指定目录中没有找到支持的文件")
    else:
        print(f"错误: 输入路径 '{args.input}' 不存在")


if __name__ == "__main__":
    main() 