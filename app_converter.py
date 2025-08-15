#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Format Converter Tool - Desktop Application
Supports conversion between various formats including images, documents, tables, etc.
Note: PDF generation only supports English documents
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import threading
from PIL import Image, ImageDraw, ImageFont
import fitz  # PyMuPDF
import pandas as pd
import json
import xml.etree.ElementTree as ET
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
import io
import base64

# 尝试导入Word文档处理库
try:
    from docx import Document
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("Warning: python-docx not installed, DOCX functionality unavailable")

try:
    import win32com.client
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False
    print("Warning: pywin32 not installed, DOC functionality unavailable")

class ModernFormatConverter:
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
        }
        
        # 如果支持Word文档，添加相关格式
        if DOCX_AVAILABLE:
            self.supported_formats['docx'] = ['pdf', 'txt', 'html']
        
        if WIN32_AVAILABLE:
            self.supported_formats['doc'] = ['pdf', 'txt', 'html', 'docx']
        
        # 表格格式
        self.supported_formats.update({
            'xlsx': ['csv', 'json', 'html'],
            'xls': ['csv', 'json', 'html'],
            'csv': ['xlsx', 'json', 'html'],
        })
        
        # 数据格式
        self.supported_formats.update({
            'json': ['xml', 'txt', 'csv'],
            'xml': ['json', 'txt', 'csv'],
        })
        
        # 格式描述
        self.format_descriptions = {
            'jpg': 'JPEG Image Format',
            'jpeg': 'JPEG Image Format',
            'png': 'PNG Image Format',
            'bmp': 'BMP Bitmap Format',
            'tiff': 'TIFF Image Format',
            'tif': 'TIFF Image Format',
            'webp': 'WebP Image Format',
            'gif': 'GIF Animation Format',
            'pdf': 'PDF Document Format (English only)',
            'txt': 'Plain Text Format',
            'xlsx': 'Excel Spreadsheet Format',
            'xls': 'Excel Spreadsheet Format',
            'csv': 'CSV Table Format',
            'json': 'JSON Data Format',
            'xml': 'XML Data Format',
            'html': 'HTML Web Format',
        }
        
        if DOCX_AVAILABLE:
            self.format_descriptions['docx'] = 'Word Document Format (.docx)'
        
        if WIN32_AVAILABLE:
            self.format_descriptions['doc'] = 'Word Document Format (.doc)'
    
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
                    raise ValueError(f"Unsupported image format: {target_format}")
                
            return True, f"Successfully converted to {target_format.upper()}"
        except Exception as e:
            return False, f"Image conversion failed: {str(e)}"
    
    def convert_image_to_pdf(self, input_path, output_path):
        """图片转PDF"""
        try:
            with Image.open(input_path) as img:
                if img.mode in ('RGBA', 'LA', 'P'):
                    img = img.convert('RGB')
                
                page_width, page_height = A4
                img_width, img_height = img.size
                scale = min(page_width / img_width, page_height / img_height) * 0.8
                
                new_width = int(img_width * scale)
                new_height = int(img_height * scale)
                
                temp_img_path = output_path + '.temp.jpg'
                img.save(temp_img_path, 'JPEG', quality=95)
                
                c = canvas.Canvas(output_path, pagesize=(page_width, page_height))
                x = (page_width - new_width) / 2
                y = (page_height - new_height) / 2
                c.drawImage(temp_img_path, x, y, width=new_width, height=new_height)
                c.save()
                
                if os.path.exists(temp_img_path):
                    os.remove(temp_img_path)
                
            return True, "Successfully converted to PDF"
        except Exception as e:
            return False, f"Image to PDF conversion failed: {str(e)}"
    
    def convert_pdf_to_images(self, input_path, output_dir, format='jpg', dpi=300):
        """PDF to image conversion"""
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
            return False, f"PDF to image conversion failed: {str(e)}"
    
    def convert_pdf_to_text(self, input_path, output_path):
        """PDF to text conversion"""
        try:
            pdf_document = fitz.open(input_path)
            text_content = []
            
            for page_num in range(len(pdf_document)):
                page = pdf_document.load_page(page_num)
                text_content.append(page.get_text())
            
            pdf_document.close()
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(text_content))
            
            return True, "Successfully converted to text"
        except Exception as e:
            return False, f"PDF to text conversion failed: {str(e)}"
    
    def convert_excel_to_csv(self, input_path, output_path, sheet_name=None):
        """Excel to CSV conversion"""
        try:
            if sheet_name:
                df = pd.read_excel(input_path, sheet_name=sheet_name)
            else:
                df = pd.read_excel(input_path)
            
            df.to_csv(output_path, index=False, encoding='utf-8-sig')
            
            return True, "Successfully converted to CSV"
        except Exception as e:
            return False, f"Excel to CSV conversion failed: {str(e)}"
    
    def convert_csv_to_excel(self, input_path, output_path):
        """CSV to Excel conversion"""
        try:
            df = pd.read_csv(input_path, encoding='utf-8')
            df.to_excel(output_path, index=False, engine='openpyxl')
            
            return True, "Successfully converted to Excel"
        except Exception as e:
            return False, f"CSV to Excel conversion failed: {str(e)}"
    
    def convert_excel_to_json(self, input_path, output_path, sheet_name=None):
        """Excel to JSON conversion"""
        try:
            if sheet_name:
                df = pd.read_excel(input_path, sheet_name=sheet_name)
            else:
                df = pd.read_excel(input_path)
            
            data = df.to_dict('records')
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            
            return True, "Successfully converted to JSON"
        except Exception as e:
            return False, f"Excel to JSON conversion failed: {str(e)}"
    
    def convert_csv_to_json(self, input_path, output_path):
        """CSV to JSON conversion"""
        try:
            df = pd.read_csv(input_path, encoding='utf-8')
            data = df.to_dict('records')
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            
            return True, "Successfully converted to JSON"
        except Exception as e:
            return False, f"CSV to JSON conversion failed: {str(e)}"
    
    def convert_json_to_csv(self, input_path, output_path):
        """JSON to CSV conversion"""
        try:
            with open(input_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            df = pd.DataFrame(data)
            df.to_csv(output_path, index=False, encoding='utf-8-sig')
            
            return True, "Successfully converted to CSV"
        except Exception as e:
            return False, f"JSON to CSV conversion failed: {str(e)}"
    
    def convert_json_to_xml(self, input_path, output_path):
        """JSON to XML conversion"""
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
            
            return True, "Successfully converted to XML"
        except Exception as e:
            return False, f"JSON to XML conversion failed: {str(e)}"
    
    def convert_xml_to_json(self, input_path, output_path):
        """XML to JSON conversion"""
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
            
            return True, "Successfully converted to JSON"
        except Exception as e:
            return False, f"XML to JSON conversion failed: {str(e)}"
    
    # Word文档转换方法
    def convert_docx_to_pdf(self, input_path, output_path):
        """DOCX to PDF conversion"""
        if not DOCX_AVAILABLE:
            return False, "python-docx library not installed"
        
        try:
            doc = Document(input_path)
            text_content = []
            
            for paragraph in doc.paragraphs:
                text_content.append(paragraph.text)
            
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.platypus import SimpleDocTemplate, Paragraph
            
            doc_pdf = SimpleDocTemplate(output_path, pagesize=A4)
            styles = getSampleStyleSheet()
            story = []
            
            for text in text_content:
                if text.strip():
                    p = Paragraph(text, styles['Normal'])
                    story.append(p)
            
            doc_pdf.build(story)
            return True, "Successfully converted to PDF"
        except Exception as e:
            return False, f"DOCX to PDF conversion failed: {str(e)}"
    
    def convert_docx_to_txt(self, input_path, output_path):
        """DOCX to TXT conversion"""
        if not DOCX_AVAILABLE:
            return False, "python-docx library not installed"
        
        try:
            doc = Document(input_path)
            text_content = []
            
            for paragraph in doc.paragraphs:
                text_content.append(paragraph.text)
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(text_content))
            
            return True, "Successfully converted to TXT"
        except Exception as e:
            return False, f"DOCX to TXT conversion failed: {str(e)}"
    
    def convert_docx_to_html(self, input_path, output_path):
        """DOCX to HTML conversion"""
        if not DOCX_AVAILABLE:
            return False, "python-docx library not installed"
        
        try:
            doc = Document(input_path)
            html_content = ['<!DOCTYPE html>', '<html>', '<head>', 
                          '<meta charset="utf-8">', '<title>Converted Document</title>', 
                          '</head>', '<body>']
            
            for paragraph in doc.paragraphs:
                if paragraph.text.strip():
                    html_content.append(f'<p>{paragraph.text}</p>')
            
            html_content.extend(['</body>', '</html>'])
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(html_content))
            
            return True, "Successfully converted to HTML"
        except Exception as e:
            return False, f"DOCX to HTML conversion failed: {str(e)}"
    
    def convert_doc_to_docx(self, input_path, output_path):
        """DOC to DOCX conversion"""
        if not WIN32_AVAILABLE:
            return False, "pywin32 library not installed or Microsoft Word not available"
        
        try:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            
            doc = word.Documents.Open(input_path)
            doc.SaveAs(output_path, FileFormat=16)
            doc.Close()
            word.Quit()
            
            return True, "Successfully converted to DOCX"
        except Exception as e:
            return False, f"DOC to DOCX conversion failed: {str(e)}"
    
    def convert_doc_to_pdf(self, input_path, output_path):
        """DOC to PDF conversion"""
        try:
            temp_docx = output_path.replace('.pdf', '_temp.docx')
            success, msg = self.convert_doc_to_docx(input_path, temp_docx)
            
            if success:
                success, msg = self.convert_docx_to_pdf(temp_docx, output_path)
                if os.path.exists(temp_docx):
                    os.remove(temp_docx)
                return success, msg
            else:
                return False, f"DOC to PDF conversion failed: {msg}"
        except Exception as e:
            return False, f"DOC to PDF conversion failed: {str(e)}"
    
    def convert_doc_to_txt(self, input_path, output_path):
        """DOC to TXT conversion"""
        try:
            temp_docx = output_path.replace('.txt', '_temp.docx')
            success, msg = self.convert_doc_to_docx(input_path, temp_docx)
            
            if success:
                success, msg = self.convert_docx_to_txt(temp_docx, output_path)
                if os.path.exists(temp_docx):
                    os.remove(temp_docx)
                return success, msg
            else:
                return False, f"DOC to TXT conversion failed: {msg}"
        except Exception as e:
            return False, f"DOC to TXT conversion failed: {str(e)}"
    
    def convert_doc_to_html(self, input_path, output_path):
        """DOC to HTML conversion"""
        try:
            temp_docx = output_path.replace('.html', '_temp.docx')
            success, msg = self.convert_doc_to_docx(input_path, temp_docx)
            
            if success:
                success, msg = self.convert_docx_to_html(temp_docx, output_path)
                if os.path.exists(temp_docx):
                    os.remove(temp_docx)
                return success, msg
            else:
                return False, f"DOC to HTML conversion failed: {msg}"
        except Exception as e:
            return False, f"DOC to HTML conversion failed: {str(e)}"
    
    def convert_file(self, input_path, output_path, target_format, **kwargs):
        """General conversion function"""
        source_format = self.get_file_extension(input_path)
        
        if not self.is_supported_format(source_format):
            return False, f"Unsupported source format: {source_format}"
        
        if target_format not in self.get_convertible_formats(source_format):
            return False, f"Conversion from {source_format} to {target_format} is not supported"
        
        # Select conversion method based on source and target formats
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
                    return True, "Successfully converted to HTML"
                except Exception as e:
                    return False, f"Excel to HTML conversion failed: {str(e)}"
        
        elif source_format == 'csv':
            if target_format == 'xlsx':
                return self.convert_csv_to_excel(input_path, output_path)
            elif target_format == 'json':
                return self.convert_csv_to_json(input_path, output_path)
            elif target_format == 'html':
                try:
                    df = pd.read_csv(input_path, encoding='utf-8')
                    df.to_html(output_path, index=False)
                    return True, "CSV转HTML"
                except Exception as e:
                    return False, f"CSV to HTML conversion failed: {str(e)}"
        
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
                    return True, "Successfully converted to text"
                except Exception as e:
                    return False, f"JSON to text conversion failed: {str(e)}"
        
        elif source_format == 'xml':
            if target_format == 'json':
                return self.convert_xml_to_json(input_path, output_path)
            elif target_format == 'txt':
                try:
                    tree = ET.parse(input_path)
                    with open(output_path, 'w', encoding='utf-8') as f:
                        f.write(ET.tostring(tree.getroot(), encoding='unicode', pretty_print=True))
                    return True, "Successfully converted to text"
                except Exception as e:
                    return False, f"XML to text conversion failed: {str(e)}"
        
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
        
        return False, f"Conversion from {source_format} to {target_format} is not yet supported"


class ModernConverterApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Format Converter Tool")
        self.root.geometry("800x700")
        self.root.resizable(True, True)
        
        # 设置主题色
        self.primary_color = "#2196F3"
        self.success_color = "#4CAF50"
        self.warning_color = "#FF9800"
        self.error_color = "#F44336"
        
        self.converter = ModernFormatConverter()
        self.setup_ui()
        
    def setup_ui(self):
        # 设置窗口图标和样式
        self.root.configure(bg='#f5f5f5')
        
        # 主容器
        main_container = tk.Frame(self.root, bg='#f5f5f5')
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # 标题
        title_frame = tk.Frame(main_container, bg='#f5f5f5')
        title_frame.pack(fill=tk.X, pady=(0, 20))
        
        title_label = tk.Label(title_frame, text="Format Converter Tool", 
                              font=('Arial', 24, 'bold'), 
                              fg=self.primary_color, bg='#f5f5f5')
        title_label.pack()
        
        subtitle_label = tk.Label(title_frame, text="Supports conversion between various formats including images, documents, tables, etc.", 
                                 font=('Arial', 12), 
                                 fg='#666', bg='#f5f5f5')
        subtitle_label.pack()
        
        # 文件选择区域
        file_frame = tk.LabelFrame(main_container, text="File Selection", 
                                  font=('Arial', 12, 'bold'),
                                  bg='white', fg=self.primary_color)
        file_frame.pack(fill=tk.X, pady=(0, 20))
        
        # 输入文件
        input_frame = tk.Frame(file_frame, bg='white')
        input_frame.pack(fill=tk.X, padx=15, pady=10)
        
        tk.Label(input_frame, text="Input File:", font=('Arial', 10), 
                bg='white').pack(anchor=tk.W)
        
        input_file_frame = tk.Frame(input_frame, bg='white')
        input_file_frame.pack(fill=tk.X, pady=5)
        
        self.file_var = tk.StringVar()
        self.file_entry = tk.Entry(input_file_frame, textvariable=self.file_var, 
                                  font=('Arial', 10), state='readonly')
        self.file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        select_btn = tk.Button(input_file_frame, text="Select File", 
                              command=self.select_file,
                              bg=self.primary_color, fg='white',
                              font=('Arial', 10), relief=tk.FLAT,
                              padx=15, pady=5)
        select_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        # 输出目录
        output_frame = tk.Frame(file_frame, bg='white')
        output_frame.pack(fill=tk.X, padx=15, pady=10)
        
        tk.Label(output_frame, text="Output Directory:", font=('Arial', 10), 
                bg='white').pack(anchor=tk.W)
        
        output_dir_frame = tk.Frame(output_frame, bg='white')
        output_dir_frame.pack(fill=tk.X, pady=5)
        
        self.output_var = tk.StringVar()
        self.output_entry = tk.Entry(output_dir_frame, textvariable=self.output_var, 
                                    font=('Arial', 10), state='readonly')
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        select_dir_btn = tk.Button(output_dir_frame, text="Select Directory", 
                                  command=self.select_output_dir,
                                  bg=self.primary_color, fg='white',
                                  font=('Arial', 10), relief=tk.FLAT,
                                  padx=15, pady=5)
        select_dir_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        # 格式信息区域
        info_frame = tk.LabelFrame(main_container, text="Format Information", 
                                  font=('Arial', 12, 'bold'),
                                  bg='white', fg=self.primary_color)
        info_frame.pack(fill=tk.X, pady=(0, 20))
        
        info_content = tk.Frame(info_frame, bg='white')
        info_content.pack(fill=tk.X, padx=15, pady=10)
        
        self.source_format_var = tk.StringVar(value="No file selected")
        self.target_format_var = tk.StringVar(value="Please select target format")
        
        tk.Label(info_content, text="Source Format:", font=('Arial', 10), 
                bg='white').grid(row=0, column=0, sticky=tk.W, pady=2)
        tk.Label(info_content, textvariable=self.source_format_var, 
                font=('Arial', 10), bg='white', fg=self.primary_color).grid(row=0, column=1, sticky=tk.W, padx=10)
        
        tk.Label(info_content, text="Target Format:", font=('Arial', 10), 
                bg='white').grid(row=1, column=0, sticky=tk.W, pady=2)
        tk.Label(info_content, textvariable=self.target_format_var, 
                font=('Arial', 10), bg='white', fg=self.primary_color).grid(row=1, column=1, sticky=tk.W, padx=10)
        
        # 转换设置区域
        convert_frame = tk.LabelFrame(main_container, text="Conversion Settings", 
                                     font=('Arial', 12, 'bold'),
                                     bg='white', fg=self.primary_color)
        convert_frame.pack(fill=tk.X, pady=(0, 20))
        
        convert_content = tk.Frame(convert_frame, bg='white')
        convert_content.pack(fill=tk.X, padx=15, pady=10)
        
        tk.Label(convert_content, text="Target Format:", font=('Arial', 10), 
                bg='white').pack(anchor=tk.W)
        
        self.target_format_combo = ttk.Combobox(convert_content, state="readonly", 
                                               font=('Arial', 10), width=30)
        self.target_format_combo.pack(anchor=tk.W, pady=5)
        self.target_format_combo.bind('<<ComboboxSelected>>', self.on_format_selected)
        
        # 进度区域
        progress_frame = tk.LabelFrame(main_container, text="Conversion Progress", 
                                      font=('Arial', 12, 'bold'),
                                      bg='white', fg=self.primary_color)
        progress_frame.pack(fill=tk.X, pady=(0, 20))
        
        progress_content = tk.Frame(progress_frame, bg='white')
        progress_content.pack(fill=tk.X, padx=15, pady=10)
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_content, variable=self.progress_var, 
                                           maximum=100, length=400)
        self.progress_bar.pack(fill=tk.X, pady=5)
        
        self.status_var = tk.StringVar(value="Ready")
        self.status_label = tk.Label(progress_content, textvariable=self.status_var, 
                                    font=('Arial', 10), bg='white', fg=self.primary_color)
        self.status_label.pack()
        
        # 按钮区域
        button_frame = tk.Frame(main_container, bg='#f5f5f5')
        button_frame.pack(fill=tk.X, pady=(0, 20))
        
        self.convert_btn = tk.Button(button_frame, text="Start Conversion", 
                                    command=self.start_conversion,
                                    bg=self.success_color, fg='white',
                                    font=('Arial', 12, 'bold'), relief=tk.FLAT,
                                    padx=30, pady=10)
        self.convert_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        about_btn = tk.Button(button_frame, text="About", 
                             command=self.show_about,
                             bg=self.primary_color, fg='white',
                             font=('Arial', 12), relief=tk.FLAT,
                             padx=30, pady=10)
        about_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        exit_btn = tk.Button(button_frame, text="Exit", 
                            command=self.root.quit,
                            bg=self.error_color, fg='white',
                            font=('Arial', 12), relief=tk.FLAT,
                            padx=30, pady=10)
        exit_btn.pack(side=tk.LEFT)
        
        # 日志区域
        log_frame = tk.LabelFrame(main_container, text="Conversion Log", 
                                 font=('Arial', 12, 'bold'),
                                 bg='white', fg=self.primary_color)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        log_content = tk.Frame(log_frame, bg='white')
        log_content.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
        
        # 创建文本框和滚动条
        text_frame = tk.Frame(log_content, bg='white')
        text_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = tk.Text(text_frame, height=10, font=('Consolas', 9),
                                bg='#f8f9fa', fg='#333', relief=tk.FLAT)
        scrollbar = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 绑定事件
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
    def select_file(self):
        """Select File"""
        file_path = filedialog.askopenfilename(
            title="Select file to convert",
            filetypes=[
                ("All supported files", "*.jpg *.jpeg *.png *.bmp *.tiff *.tif *.webp *.gif *.pdf *.txt *.docx *.doc *.xlsx *.xls *.csv *.json *.xml"),
                ("Image files", "*.jpg *.jpeg *.png *.bmp *.tiff *.tif *.webp *.gif"),
                ("Document files", "*.pdf *.txt *.docx *.doc"),
                ("Spreadsheet files", "*.xlsx *.xls *.csv"),
                ("Data files", "*.json *.xml"),
                ("All files", "*.*")
            ]
        )
        
        if file_path:
            self.file_var.set(file_path)
            self.update_format_info()
    
    def select_output_dir(self):
        """Select output directory"""
        dir_path = filedialog.askdirectory(title="Select output directory")
        if dir_path:
            self.output_var.set(dir_path)
    
    def update_format_info(self):
        """更新格式信息"""
        file_path = self.file_var.get()
        if file_path and os.path.exists(file_path):
            source_format = self.converter.get_file_extension(file_path)
            if self.converter.is_supported_format(source_format):
                self.source_format_var.set(f"{source_format.upper()} - {self.converter.format_descriptions.get(source_format, '未知格式')}")
                
                # 更新目标格式选项
                convertible_formats = self.converter.get_convertible_formats(source_format)
                format_options = []
                for fmt in convertible_formats:
                    desc = self.converter.format_descriptions.get(fmt, fmt.upper())
                    format_options.append(f"{fmt.upper()} - {desc}")
                
                self.target_format_combo['values'] = format_options
                if format_options:
                    self.target_format_combo.set(format_options[0])
            else:
                self.source_format_var.set(f"Unsupported format: {source_format}")
                self.target_format_combo['values'] = []
        else:
            self.source_format_var.set("No file selected")
            self.target_format_combo['values'] = []
    
    def on_format_selected(self, event):
        """格式选择事件"""
        selected = self.target_format_combo.get()
        if selected:
            format_name = selected.split(' - ')[0].lower()
            self.target_format_var.set(f"{format_name.upper()} - {selected.split(' - ')[1]}")
    
    def log_message(self, message, level="info"):
        """Add log message"""
        import datetime
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        
        if level == "error":
            color = self.error_color
        elif level == "warning":
            color = self.warning_color
        elif level == "success":
            color = self.success_color
        else:
            color = self.primary_color
        
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def update_progress(self, progress, status):
        """Update progress"""
        self.progress_var.set(progress)
        self.status_var.set(status)
        self.root.update()
    
    def start_conversion(self):
        """Start Conversion"""
        file_path = self.file_var.get()
        output_dir = self.output_var.get()
        
        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("Error", "Please select a valid input file")
            return
        
        if not output_dir:
            messagebox.showerror("Error", "Please select output directory")
            return
        
        selected_format = self.target_format_combo.get()
        if not selected_format:
            messagebox.showerror("Error", "Please select target format")
            return
        
        target_format = selected_format.split(' - ')[0].lower()
        
        # Execute conversion in new thread
        thread = threading.Thread(target=self.convert_file, 
                                args=(file_path, output_dir, target_format))
        thread.daemon = True
        thread.start()
    
    def convert_file(self, file_path, output_dir, target_format):
        """Convert file"""
        try:
            self.convert_btn.config(state=tk.DISABLED)
            self.update_progress(0, "Starting conversion...")
            self.log_message(f"Starting conversion of file: {os.path.basename(file_path)}")
            
            # Generate output file path
            file_name = Path(file_path).stem
            output_path = os.path.join(output_dir, f"{file_name}.{target_format}")
            
            self.update_progress(25, "Converting...")
            
            # Execute conversion
            success, message = self.converter.convert_file(file_path, output_path, target_format)
            
            if success:
                self.update_progress(100, "Conversion completed")
                self.log_message(f"Conversion successful: {message}", "success")
                messagebox.showinfo("Success", f"File conversion successful!\nOutput file: {output_path}")
            else:
                self.update_progress(0, "Conversion failed")
                self.log_message(f"Conversion failed: {message}", "error")
                messagebox.showerror("Error", f"Conversion failed: {message}")
                
        except Exception as e:
            self.update_progress(0, "Conversion error")
            self.log_message(f"Conversion error: {str(e)}", "error")
            messagebox.showerror("Error", f"Error occurred during conversion: {str(e)}")
        finally:
            self.convert_btn.config(state=tk.NORMAL)
    
    def show_about(self):
        """Show About dialog"""
        about_text = """Format Converter Tool v1.0.0

A powerful and user-friendly file format conversion tool that supports multiple formats including images, documents, spreadsheets, and data files.

Features:
• Convert between various image formats (JPG, PNG, BMP, TIFF, WebP, GIF)
• Document conversion (PDF, TXT, DOCX, DOC, HTML)
• Spreadsheet conversion (XLSX, XLS, CSV, JSON)
• Data format conversion (JSON, XML, CSV)
• Modern and intuitive interface
• Real-time progress tracking
• Multi-threading support

Note: PDF generation only supports English documents.

Technical Details:
• Built with Python and Tkinter
• Uses industry-standard libraries (Pillow, PyMuPDF, reportlab)
• Cross-platform compatibility
• Open source under MIT License

Copyright © 2024 Format Converter Tool
All rights reserved.

For more information, visit the project repository."""
        
        messagebox.showinfo("About Format Converter Tool", about_text)
    
    def on_closing(self):
        """Window closing event"""
        if messagebox.askokcancel("Exit", "Are you sure you want to exit?"):
            self.root.quit()
    
    def run(self):
        """Run application"""
        self.root.mainloop()


def main():
    """Main function"""
    app = ModernConverterApp()
    app.run()


if __name__ == "__main__":
    main() 