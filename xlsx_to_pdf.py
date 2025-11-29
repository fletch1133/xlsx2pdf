#!/usr/bin/env python3
"""
XLSX to PDF Converter - Web App
Upload Excel files and download professional single-page PDFs
"""

import io
import os
from flask import Flask, render_template_string, request, send_file
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.enums import TA_CENTER

app = Flask(__name__)

HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Excel to PDF Converter</title>
    <style>
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            display: flex;
            align-items: center;
            justify-content: center;
            padding: 20px;
        }
        .container {
            background: white;
            border-radius: 20px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            padding: 50px;
            max-width: 500px;
            width: 100%;
            text-align: center;
        }
        h1 {
            color: #2C3E50;
            margin-bottom: 10px;
            font-size: 28px;
        }
        .subtitle {
            color: #7f8c8d;
            margin-bottom: 40px;
            font-size: 14px;
        }
        .upload-area {
            border: 3px dashed #ddd;
            border-radius: 15px;
            padding: 40px 20px;
            margin-bottom: 25px;
            transition: all 0.3s ease;
            cursor: pointer;
        }
        .upload-area:hover, .upload-area.dragover {
            border-color: #667eea;
            background: #f8f9ff;
        }
        .upload-icon { font-size: 50px; margin-bottom: 15px; }
        .upload-text { color: #666; font-size: 16px; }
        .file-name {
            color: #27ae60;
            font-weight: 600;
            margin-top: 10px;
            word-break: break-all;
        }
        input[type="file"] { display: none; }
        input[type="text"] {
            width: 100%;
            padding: 15px;
            border: 2px solid #eee;
            border-radius: 10px;
            font-size: 16px;
            margin-bottom: 25px;
            transition: border-color 0.3s;
        }
        input[type="text"]:focus {
            outline: none;
            border-color: #667eea;
        }
        button {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            padding: 18px 50px;
            font-size: 18px;
            border-radius: 10px;
            cursor: pointer;
            transition: transform 0.2s, box-shadow 0.2s;
            font-weight: 600;
        }
        button:hover {
            transform: translateY(-2px);
            box-shadow: 0 10px 30px rgba(102, 126, 234, 0.4);
        }
        button:disabled {
            background: #ccc;
            cursor: not-allowed;
            transform: none;
            box-shadow: none;
        }
        .success { color: #27ae60; margin-top: 20px; }
        .error { color: #e74c3c; margin-top: 20px; }
    </style>
</head>
<body>
    <div class="container">
        <h1>📊 Excel to PDF</h1>
        <p class="subtitle">Convert your spreadsheet to a professional PDF</p>

        <form id="uploadForm" action="/convert" method="post" enctype="multipart/form-data">
            <div class="upload-area" onclick="document.getElementById('fileInput').click()">
                <div class="upload-icon">📁</div>
                <div class="upload-text">Click or drag to upload Excel file</div>
                <div class="file-name" id="fileName"></div>
            </div>
            <input type="file" id="fileInput" name="file" accept=".xlsx,.xls" required>

            <button type="submit" id="convertBtn" disabled>Convert to PDF</button>
        </form>
    </div>

    <script>
        const fileInput = document.getElementById('fileInput');
        const fileName = document.getElementById('fileName');
        const convertBtn = document.getElementById('convertBtn');
        const uploadArea = document.querySelector('.upload-area');

        fileInput.addEventListener('change', function() {
            if (this.files[0]) {
                fileName.textContent = '✓ ' + this.files[0].name;
                convertBtn.disabled = false;
            }
        });

        ['dragenter', 'dragover'].forEach(e => {
            uploadArea.addEventListener(e, (ev) => {
                ev.preventDefault();
                uploadArea.classList.add('dragover');
            });
        });

        ['dragleave', 'drop'].forEach(e => {
            uploadArea.addEventListener(e, (ev) => {
                ev.preventDefault();
                uploadArea.classList.remove('dragover');
            });
        });

        uploadArea.addEventListener('drop', (e) => {
            fileInput.files = e.dataTransfer.files;
            fileInput.dispatchEvent(new Event('change'));
        });
    </script>
</body>
</html>
'''


def read_xlsx(file_stream):
    """Read XLSX and extract title from row 2, return title and data"""
    df = pd.read_excel(file_stream, header=None, usecols="A:E")
    df = df.fillna("")

    # Get title from row 2 (index 1) - combine non-empty cells
    title_row = df.iloc[1].tolist()
    title = "  ".join(str(cell) for cell in title_row if str(cell).strip())

    # Remove row 2 (index 1) from data - keep row 1 as header, skip row 2
    df = pd.concat([df.iloc[:1], df.iloc[2:]]).reset_index(drop=True)

    # Remove rows where first column is just "$" or empty/whitespace only
    df = df[~df.iloc[:, 0].astype(str).str.strip().isin(['$', ''])].reset_index(drop=True)

    return df, title


def create_pdf(df: pd.DataFrame, title: str) -> io.BytesIO:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(letter),
        leftMargin=0.5*inch, rightMargin=0.5*inch,
        topMargin=0.5*inch, bottomMargin=0.5*inch)

    elements = []
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('CustomTitle', parent=styles['Heading1'],
        fontSize=18, textColor=colors.HexColor('#2C3E50'), spaceAfter=20,
        alignment=TA_CENTER, fontName='Helvetica-Bold')

    elements.append(Paragraph(title, title_style))
    elements.append(Spacer(1, 10))

    data = df.values.tolist()
    col_widths = [1.3*inch, 1.8*inch, 0.8*inch, 3.2*inch, 2.9*inch]
    num_rows = len(data)
    row_height = min(6.5 * inch / num_rows, 0.25*inch)

    table = Table(data, colWidths=col_widths, rowHeights=[row_height]*num_rows)
    table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 7),
        ('ROWBACKGROUNDS', (0, 0), (-1, -1), [colors.white, colors.HexColor('#F8F9FA')]),
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#EBF5FB')),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('ALIGN', (2, 0), (2, -1), 'RIGHT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#E5E8E8')),
        ('LINEBELOW', (0, -1), (-1, -1), 1, colors.HexColor('#2C3E50')),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]))
    elements.append(table)
    doc.build(elements)
    buffer.seek(0)
    return buffer


@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)


@app.route('/convert', methods=['POST'])
def convert():
    if 'file' not in request.files:
        return 'No file uploaded', 400

    file = request.files['file']
    if file.filename == '':
        return 'No file selected', 400

    df, title = read_xlsx(file)
    pdf_buffer = create_pdf(df, title)

    output_name = os.path.splitext(file.filename)[0] + '.pdf'
    return send_file(pdf_buffer, as_attachment=True, download_name=output_name, mimetype='application/pdf')


if __name__ == "__main__":
    print("\n✨ Excel to PDF Converter")
    print("=" * 40)
    print("Open your browser to: http://127.0.0.1:8080")
    print("Press Ctrl+C to stop the server")
    print("=" * 40 + "\n")
    app.run(host='127.0.0.1', port=8080, debug=False)

