# Universal Format Converter Tool

A powerful file format conversion tool that supports conversion between a wide range of common formats.
**Note:** PDF generation supports **English documents only**.

## Supported Formats

### Image

* **Input:** JPG, JPEG, PNG, BMP, TIFF, TIF, WebP, GIF
* **Output:** JPG, PNG, BMP, TIFF, WebP, PDF

### Document

* **Input:** PDF, TXT, DOCX, DOC
* **Output:**

  * PDF → JPG, PNG, TXT
  * TXT → PDF
  * DOCX → PDF, TXT, HTML
  * DOC → PDF, TXT, HTML, DOCX

### Spreadsheet

* **Input:** XLSX, XLS, CSV
* **Output:** CSV, JSON, HTML

### Data

* **Input:** JSON, XML
* **Output:** XML, TXT, CSV

## Installation

```bash
pip install -r requirements.txt
```

## Usage

### GUI Mode

```bash
python format_converter.py
```

### Command-Line Mode

```bash
python format_converter.py -i input_file.docx -o output_file.pdf -f pdf
```

## Features

1. **Graphical Interface:** Intuitive GUI with drag-and-drop support
2. **Batch Conversion:** Convert multiple files at once
3. **Format Detection:** Automatically detects input format and shows supported targets
4. **Progress Display:** Real-time progress and status updates
5. **Error Handling:** Robust error handling and logging

## Special Notes

### Word Document Conversion

* **DOCX files:** Read and convert using `python-docx`
* **DOC files:** Converted via Microsoft Word through `pywin32` (requires Microsoft Word installed)

### Chinese Language Support

* Proper rendering of Chinese fonts
* Automatic handling of Chinese text encodings

## Important Notes

1. Converting **DOC** files requires Microsoft Word to be installed
2. Some conversions may take longer depending on file size and content
3. It’s recommended to back up large files before conversion
4. Converted files are saved to the specified output directory

## System Requirements

* Python 3.7+
* Windows 10/11 (required for **DOC** file conversion)
* Sufficient disk space for temporary files

## License

MIT License
