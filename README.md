# Kangra Hub - PDF to Excel Converter

A professional web-based application that converts PDF documents to Excel spreadsheets while preserving visual layout, table borders, column widths, cell alignment, and accurate data types (dates and numbers).

## Features

- 📊 **Layout Preservation**: Maintains table borders, alignment, and column widths
- 📅 **Smart Data Types**: Automatically converts dates (DD-MM-YYYY) and numeric values to proper Excel cell types
- 📄 **Multi-Page Support**: Processes multiple tables across all pages in a PDF
- ⚡ **Fast & Secure**: Quick processing with automatic file cleanup
- 🎨 **Modern UI**: Professional, responsive interface with drag-and-drop support
- 🔒 **Secure**: File validation, size limits, and sanitized filenames

## Tech Stack

### Backend
- **Python 3.11+**
- **Flask 3.0.0** - Web framework
- **pdfplumber 0.11.0** - PDF parsing and table detection
- **pandas 2.1.4** - Data manipulation
- **openpyxl 3.1.2** - Excel file generation with formatting
- **Pillow 10.1.0** - Image processing for thumbnails
- **python-dateutil 2.8.2** - Date parsing

### Frontend
- **Vanilla JavaScript** - No heavy frameworks
- **Modern CSS** - Responsive design with CSS Grid and Flexbox
- **AJAX/Fetch API** - Asynchronous file upload

## Installation & Setup

### Prerequisites
- Python 3.11 or higher
- pip package manager

### 1. Clone or Download the Project

```bash
# Create project directory
mkdir kangra_hub_pdf_to_excel
cd kangra_hub_pdf_to_excel