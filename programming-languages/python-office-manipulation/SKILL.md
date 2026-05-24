---
name: python-office-manipulation
description: Local Office file manipulation (Word, Excel, PowerPoint) using Python.
risk: safe
source: community
date_added: '2026-05-22'
---

# Python Office File Manipulation

This skill provides code patterns and guidelines for reading, writing, and modifying Microsoft Office files (Word `.docx`, Excel `.xlsx`, and PowerPoint `.pptx`) locally using python libraries.

## Installation

```bash
pip install python-docx openpyxl python-pptx pandas
```

---

## 1. Microsoft Word (.docx) - Using `python-docx`

### Read a Word File
```python
from docx import Document

def read_word_file(file_path):
    doc = Document(file_path)
    content = []
    
    # Read paragraphs
    for para in doc.paragraphs:
        if para.text.strip():
            content.append(para.text)
            
    # Read tables
    for table in doc.tables:
        for row in table.rows:
            row_data = [cell.text.strip() for cell in row.cells]
            content.append(" | ".join(row_data))
            
    return "\n".join(content)
```

### Search and Replace Text
```python
def replace_text_in_word(file_path, old_text, new_text, output_path):
    doc = Document(file_path)
    
    # Replace in paragraphs
    for para in doc.paragraphs:
        if old_text in para.text:
            para.text = para.text.replace(old_text, new_text)
            
    # Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if old_text in cell.text:
                    cell.text = cell.text.replace(old_text, new_text)
                    
    doc.save(output_path)
```

### Create a New Document
```python
from docx import Document
from docx.shared import Inches

def create_word_report(output_path):
    doc = Document()
    doc.add_heading('Báo Cáo Tự Động Hóa', level=0)
    
    doc.add_paragraph('Đây là một văn bản được tạo ra tự động bởi AI Agent.')
    
    # Add table
    table = doc.add_table(rows=1, cols=3)
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'STT'
    hdr_cells[1].text = 'Tên Công Việc'
    hdr_cells[2].text = 'Trạng Thái'
    
    # Add data row
    row_cells = table.add_row().cells
    row_cells[0].text = '1'
    row_cells[1].text = 'Cài đặt Skill mới'
    row_cells[2].text = 'Hoàn thành'
    
    doc.save(output_path)
```

---

## 2. Microsoft Excel (.xlsx) - Using `openpyxl` & `pandas`

### Read Excel Data with Pandas
```python
import pandas as pd

def read_excel_to_dataframe(file_path):
    # Reads the first sheet
    df = pd.read_excel(file_path)
    return df
```

### Write/Style Excel with OpenPyXL
```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

def create_styled_excel(output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Báo Cáo"
    
    # Write Headers
    ws['A1'] = "Danh Mục"
    ws['B1'] = "Doanh Thu"
    
    # Styling headers
    header_font = Font(name='Arial', size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    
    for col in ['A', 'B']:
        ws[f'{col}1'].font = header_font
        ws[f'{col}1'].fill = header_fill
        
    # Write Data
    ws.append(["Thiết bị Điện tử", 15000000])
    ws.append(["Đồ gia dụng", 8500000])
    
    wb.save(output_path)
```

---

## 3. Microsoft PowerPoint (.pptx) - Using `python-pptx`

### Create a Slide Deck
```python
from pptx import Presentation
from pptx.util import Inches, Pt

def create_presentation(output_path):
    prs = Presentation()
    
    # Slide 1: Title Slide (Layout index 0 is usually Title Slide)
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = "Tự Động Hóa Office với Python"
    subtitle.text = "Tạo bởi AI Agent của bạn"
    
    # Slide 2: Content Slide (Layout index 1 is Title and Content)
    bullet_slide_layout = prs.slide_layouts[1]
    slide2 = prs.slides.add_slide(bullet_slide_layout)
    
    shapes = slide2.shapes
    title_shape = shapes.title
    body_shape = shapes.placeholders[1]
    
    title_shape.text = "Tính năng chính"
    tf = body_shape.text_frame
    tf.text = "Đọc và viết các định dạng Office trực tiếp:"
    
    p = tf.add_paragraph()
    p.text = "Word (.docx) - Biên soạn báo cáo và tài liệu"
    p.level = 1
    
    p2 = tf.add_paragraph()
    p2.text = "Excel (.xlsx) - Phân tích dữ liệu & tính toán tài chính"
    p2.level = 1
    
    prs.save(output_path)
```

---

## Best Practices

1. **Memory management:** For large Excel files, prefer `pandas` with `chunksize` or use `openpyxl` read-only mode (`load_workbook(filename, read_only=True)`).
2. **File locks:** Always close/save files properly, and catch file lock errors (e.g. if the file is open in MS Office Desktop).
3. **Format Integrity:** Modifying files can occasionally break complex formatting (like macro-enabled templates or heavy charts). Always make a backup copy before modifying files.

## When to Use
Use this skill when the user asks to read, parse, edit, search-and-replace, or create Word documents, Excel sheets, or PowerPoint presentations directly on the filesystem.

## Limitations
- Editing complex visual elements (such as embedded Visio drawings, VBA Macros, or advanced SmartArt) can result in data loss or formatting bugs. Keep edits to text, tables, and standard charts.
