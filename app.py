# /// script
# requires-python = "==3.11.*"
# dependencies = [
#   "flask==3.0.0",
#   "pdfplumber==0.11.0",
#   "pandas==2.1.4",
#   "openpyxl==3.1.2",
#   "Pillow==10.1.0",
#   "python-dateutil==2.8.2",
#   "werkzeug==3.0.1",
# ]
# ///

import os
import re
import io
import uuid
from datetime import datetime
from pathlib import Path
from typing import Dict, Any, List, Optional, Tuple

from flask import Flask, render_template, request, jsonify, send_file, url_for
from werkzeug.utils import secure_filename
import pdfplumber
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from dateutil import parser
from PIL import Image

# Flask app configuration
app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # 10MB limit
app.config['UPLOAD_FOLDER'] = 'static/uploads'
app.config['OUTPUT_FOLDER'] = 'output'

# Create necessary directories
Path(app.config['UPLOAD_FOLDER']).mkdir(parents=True, exist_ok=True)
Path(app.config['OUTPUT_FOLDER']).mkdir(parents=True, exist_ok=True)

# Allowed file extensions
ALLOWED_EXTENSIONS = {'pdf'}


def allowed_file(filename: str) -> bool:
    """Check if file extension is allowed."""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def parse_date(text: str) -> Optional[datetime]:
    """
    Attempt to parse text as date in DD-MM-YYYY format.
    Returns datetime object if successful, None otherwise.
    """
    if not text or not isinstance(text, str):
        return None
    
    text = text.strip()
    
    # Try DD-MM-YYYY pattern
    date_pattern = r'^\d{1,2}[-/]\d{1,2}[-/]\d{4}$'
    if re.match(date_pattern, text):
        try:
            # Replace / with - for consistent parsing
            normalized = text.replace('/', '-')
            return parser.parse(normalized, dayfirst=True)
        except (ValueError, parser.ParserError):
            pass
    
    return None


def parse_numeric(text: str) -> Optional[float]:
    """
    Attempt to parse text as numeric value.
    Handles thousands separators and decimal points.
    Returns float if successful, None otherwise.
    """
    if not text or not isinstance(text, str):
        return None
    
    text = text.strip()
    
    # Remove common currency symbols and spaces
    text = re.sub(r'[₹$€£,\s]', '', text)
    
    # Try to parse as float
    try:
        return float(text)
    except ValueError:
        return None


def detect_cell_type(text: str) -> Tuple[str, Any]:
    """
    Detect cell type and return (type, value).
    Types: 'date', 'numeric', 'text'
    """
    if not text or not isinstance(text, str):
        return ('text', text)
    
    # Try date first
    date_val = parse_date(text)
    if date_val:
        return ('date', date_val)
    
    # Try numeric
    num_val = parse_numeric(text)
    if num_val is not None:
        return ('numeric', num_val)
    
    # Default to text
    return ('text', text.strip())


def extract_tables_from_pdf(pdf_path: str) -> List[Dict[str, Any]]:
    """
    Extract tables from PDF with layout and formatting information.
    Returns list of table dictionaries with data and formatting.
    """
    tables_data = []
    
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, 1):
            # Extract tables with settings to preserve layout
            tables = page.extract_tables({
                'vertical_strategy': 'lines',
                'horizontal_strategy': 'lines',
                'intersection_tolerance': 3,
            })
            
            if not tables:
                # Try alternative extraction if no tables found
                tables = page.extract_tables({
                    'vertical_strategy': 'text',
                    'horizontal_strategy': 'text',
                })
            
            for table_idx, table in enumerate(tables):
                if not table or len(table) == 0:
                    continue
                
                # Process table data
                processed_rows = []
                for row in table:
                    if row:
                        processed_row = []
                        for cell in row:
                            if cell is None:
                                processed_row.append('')
                            else:
                                # Normalize unicode and whitespace
                                cleaned = ' '.join(str(cell).split())
                                processed_row.append(cleaned)
                        processed_rows.append(processed_row)
                
                # Get table bounding box for column width calculation
                table_bbox = None
                try:
                    # Try to get table boundaries
                    table_settings = page.find_tables()[table_idx]
                    if table_settings:
                        table_bbox = table_settings.bbox
                except:
                    pass
                
                # Calculate approximate column widths
                col_widths = []
                if table_bbox and len(processed_rows) > 0:
                    num_cols = len(processed_rows[0])
                    table_width = table_bbox[2] - table_bbox[0]
                    avg_width = table_width / num_cols if num_cols > 0 else 100
                    
                    for col_idx in range(num_cols):
                        # Calculate based on content length
                        max_length = max(
                            len(str(row[col_idx])) if col_idx < len(row) else 0
                            for row in processed_rows
                        )
                        # Convert to approximate Excel column width
                        width = min(max(max_length * 1.2, 10), 50)
                        col_widths.append(width)
                else:
                    # Fallback: calculate from content
                    if processed_rows:
                        num_cols = max(len(row) for row in processed_rows)
                        for col_idx in range(num_cols):
                            max_length = max(
                                len(str(row[col_idx])) if col_idx < len(row) else 0
                                for row in processed_rows
                            )
                            width = min(max(max_length * 1.2, 10), 50)
                            col_widths.append(width)
                
                tables_data.append({
                    'page': page_num,
                    'table_index': table_idx,
                    'data': processed_rows,
                    'col_widths': col_widths,
                    'has_borders': True  # Assume borders if table was detected
                })
    
    return tables_data


def create_excel_from_tables(tables: List[Dict[str, Any]], output_path: str):
    """
    Create Excel file from extracted tables with visual formatting.
    Preserves borders, alignment, and data types.
    """
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    # Define border styles
    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    for table_info in tables:
        page = table_info['page']
        table_idx = table_info['table_index']
        data = table_info['data']
        col_widths = table_info['col_widths']
        has_borders = table_info['has_borders']
        
        # Create sheet for each table
        sheet_name = f"Page{page}_Table{table_idx + 1}"
        ws = wb.create_sheet(title=sheet_name)
        
        # Write data with formatting
        for row_idx, row in enumerate(data, 1):
            for col_idx, cell_value in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                
                # Detect and set cell type
                cell_type, typed_value = detect_cell_type(cell_value)
                
                if cell_type == 'date':
                    cell.value = typed_value
                    cell.number_format = 'DD-MM-YYYY'
                elif cell_type == 'numeric':
                    cell.value = typed_value
                    cell.number_format = '#,##0.00'
                else:
                    cell.value = typed_value
                
                # Apply borders if table had visual borders
                if has_borders:
                    cell.border = thin_border
                
                # Apply alignment
                cell.alignment = Alignment(
                    horizontal='left' if cell_type == 'text' else 'right',
                    vertical='top',
                    wrap_text=False
                )
                
                # Make first row bold (header)
                if row_idx == 1:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color='E0E0E0', end_color='E0E0E0', fill_type='solid')
        
        # Set column widths
        for col_idx, width in enumerate(col_widths, 1):
            column_letter = get_column_letter(col_idx)
            ws.column_dimensions[column_letter].width = width
    
    # Save workbook
    wb.save(output_path)


def generate_pdf_thumbnail(pdf_path: str, output_path: str) -> bool:
    """Generate thumbnail of first PDF page."""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if len(pdf.pages) > 0:
                first_page = pdf.pages[0]
                # Convert to image
                img = first_page.to_image(resolution=150)
                # Save as PNG
                img.save(output_path, format='PNG')
                return True
    except Exception as e:
        print(f"Thumbnail generation error: {e}")
    return False


@app.route('/')
def index():
    """Render main upload page."""
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle PDF upload and conversion."""
    try:
        # Check if file is present
        if 'file' not in request.files:
            return jsonify({
                'status': 'error',
                'message': 'No file provided'
            }), 400
        
        file = request.files['file']
        
        # Check if filename is empty
        if file.filename == '':
            return jsonify({
                'status': 'error',
                'message': 'No file selected'
            }), 400
        
        # Validate file type
        if not allowed_file(file.filename):
            return jsonify({
                'status': 'error',
                'message': 'Invalid file type. Only PDF files are allowed.'
            }), 400
        
        # Generate unique filename
        original_filename = secure_filename(file.filename)
        file_id = str(uuid.uuid4())
        pdf_filename = f"{file_id}_{original_filename}"
        pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], pdf_filename)
        
        # Save uploaded file
        file.save(pdf_path)
        
        # Check file size after saving
        file_size = os.path.getsize(pdf_path)
        if file_size > 10 * 1024 * 1024:
            os.remove(pdf_path)
            return jsonify({
                'status': 'error',
                'message': 'File size exceeds 10MB limit'
            }), 400
        
        # Extract tables from PDF
        try:
            tables = extract_tables_from_pdf(pdf_path)
        except Exception as e:
            os.remove(pdf_path)
            return jsonify({
                'status': 'error',
                'message': f'Failed to process PDF: {str(e)}'
            }), 500
        
        # Check if any tables were found
        if not tables:
            os.remove(pdf_path)
            return jsonify({
                'status': 'error',
                'message': 'No tables detected in the PDF. Please ensure your PDF contains structured table data.'
            }), 400
        
        # Generate Excel file
        excel_filename = f"{file_id}_{original_filename.rsplit('.', 1)[0]}.xlsx"
        excel_path = os.path.join(app.config['OUTPUT_FOLDER'], excel_filename)
        
        try:
            create_excel_from_tables(tables, excel_path)
        except Exception as e:
            os.remove(pdf_path)
            return jsonify({
                'status': 'error',
                'message': f'Failed to create Excel file: {str(e)}'
            }), 500
        
        # Generate thumbnail
        thumbnail_filename = f"{file_id}_thumb.png"
        thumbnail_path = os.path.join(app.config['UPLOAD_FOLDER'], thumbnail_filename)
        generate_pdf_thumbnail(pdf_path, thumbnail_path)
        
        # Clean up PDF file
        os.remove(pdf_path)
        
        # Return success response
        return jsonify({
            'status': 'success',
            'message': f'Successfully converted {len(tables)} table(s) from PDF to Excel',
            'download_url': url_for('download_file', filename=excel_filename),
            'task_id': file_id,
            'tables_count': len(tables),
            'excel_filename': excel_filename
        }), 200
        
    except Exception as e:
        return jsonify({
            'status': 'error',
            'message': f'An unexpected error occurred: {str(e)}'
        }), 500


@app.route('/download/<filename>')
def download_file(filename: str):
    """Serve Excel file for download."""
    try:
        # Secure the filename
        safe_filename = secure_filename(filename)
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], safe_filename)
        
        # Check if file exists
        if not os.path.exists(file_path):
            return jsonify({
                'status': 'error',
                'message': 'File not found'
            }), 404
        
        # Send file
        return send_file(
            file_path,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=safe_filename
        )
        
    except Exception as e:
        return jsonify({
            'status': 'error',
            'message': f'Download failed: {str(e)}'
        }), 500


@app.errorhandler(413)
def request_entity_too_large(error):
    """Handle file too large error."""
    return jsonify({
        'status': 'error',
        'message': 'File size exceeds 10MB limit'
    }), 413


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8000))
    app.run(host='0.0.0.0', port=port, debug=True)