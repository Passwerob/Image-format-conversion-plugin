# Universal Format Converter Tool

This is a powerful file format conversion tool that supports conversion between various common formats.
Note: PDF generation only supports English documents.

## 支持的格式

### 图片格式
- **输入格式**: JPG, JPEG, PNG, BMP, TIFF, TIF, WebP, GIF
- **输出格式**: JPG, PNG, BMP, TIFF, WebP, PDF

### 文档格式
- **输入格式**: PDF, TXT, DOCX, DOC
- **输出格式**: 
  - PDF → JPG, PNG, TXT
  - TXT → PDF
  - DOCX → PDF, TXT, HTML
  - DOC → PDF, TXT, HTML, DOCX

### 表格格式
- **输入格式**: XLSX, XLS, CSV
- **输出格式**: CSV, JSON, HTML

### 数据格式
- **输入格式**: JSON, XML
- **输出格式**: XML, TXT, CSV

## 安装依赖

```bash
pip install -r requirements.txt
```

## 使用方法

### 图形界面模式
```bash
python format_converter.py
```

### 命令行模式
```bash
python format_converter.py -i input_file.docx -o output_file.pdf -f pdf
```

## 功能特点

1. **图形界面**: 直观的GUI界面，支持拖拽操作
2. **批量转换**: 支持同时转换多个文件
3. **格式检测**: 自动检测文件格式并显示可转换的目标格式
4. **进度显示**: 实时显示转换进度和状态
5. **错误处理**: 完善的错误处理和日志记录

## 特殊说明

### Word文档转换
- **DOCX文件**: 使用python-docx库进行读取和转换
- **DOC文件**: 使用pywin32库通过Microsoft Word进行转换（需要安装Microsoft Word）

### 中文支持
- 支持中文字体显示
- 自动处理中文编码问题

## 注意事项

1. 转换DOC文件需要安装Microsoft Word
2. 某些转换可能需要较长时间，请耐心等待
3. 建议在转换大文件前先备份原文件
4. 转换后的文件会保存在指定的输出目录中

## 系统要求

- Python 3.7+
- Windows 10/11 (用于DOC文件转换)
- 足够的磁盘空间用于临时文件

## 许可证

MIT License 