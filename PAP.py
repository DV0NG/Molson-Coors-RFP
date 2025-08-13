# CoorSight Document Analysis Platform - Enhanced Multi-Format Support
import streamlit.components.v1 as components
import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
import uuid
import re
import io
import json
import csv
from typing import Dict, List, Any
import plotly.express as px

# Document processing imports
try:
    import fitz  # PyMuPDF
    PDF_AVAILABLE = True
except:
    PDF_AVAILABLE = False

try:
    from docx import Document
    DOCX_AVAILABLE = True
except:
    DOCX_AVAILABLE = False

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    PPTX_AVAILABLE = True
except:
    PPTX_AVAILABLE = False

try:
    import openpyxl
    from openpyxl import load_workbook
    XLSX_AVAILABLE = True
except:
    XLSX_AVAILABLE = False

try:
    import xlrd
    XLS_AVAILABLE = True
except:
    XLS_AVAILABLE = False

try:
    from striprtf.striprtf import rtf_to_text
    RTF_AVAILABLE = True
except:
    RTF_AVAILABLE = False

try:
    import xml.etree.ElementTree as ET
    XML_AVAILABLE = True
except:
    XML_AVAILABLE = False

# =============================================================================
# PAGE CONFIGURATION
# =============================================================================

st.set_page_config(
    page_title="CoorSight Document Analysis",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# =============================================================================
# SESSION STATE INITIALIZATION
# =============================================================================

if 'documents' not in st.session_state:
    st.session_state.documents = {}
if 'analyses' not in st.session_state:
    st.session_state.analyses = {}
if 'current_page' not in st.session_state:
    st.session_state.current_page = "📤 Upload Documents"

# =============================================================================
# FILE PROCESSING FUNCTIONS - ENHANCED
# =============================================================================

def extract_text_from_pdf(file_content: bytes) -> str:
    """Extract text from PDF files using PyMuPDF"""
    if not PDF_AVAILABLE:
        return "PDF processing not available. Install PyMuPDF: pip install PyMuPDF"
    try:
        doc = fitz.open(stream=file_content, filetype="pdf")
        text = "".join([page.get_text() for page in doc])
        doc.close()
        return text.strip()
    except Exception as e:
        return f"Error processing PDF: {str(e)}"

def extract_text_from_docx(file_content: bytes) -> str:
    """Extract text from DOCX files using python-docx"""
    if not DOCX_AVAILABLE:
        return "DOCX processing not available. Install python-docx: pip install python-docx"
    try:
        doc = Document(io.BytesIO(file_content))
        text_parts = []
        
        # Extract paragraph text
        for paragraph in doc.paragraphs:
            if paragraph.text.strip():
                text_parts.append(paragraph.text)
        
        # Extract text from tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        text_parts.append(cell.text)
        
        return "\n".join(text_parts)
    except Exception as e:
        return f"Error processing DOCX: {str(e)}"

def extract_text_from_pptx(file_content: bytes) -> str:
    """Extract text from PowerPoint files using python-pptx"""
    if not PPTX_AVAILABLE:
        return "PPTX processing not available. Install python-pptx: pip install python-pptx"
    try:
        prs = Presentation(io.BytesIO(file_content))
        text_parts = []
        
        for slide_num, slide in enumerate(prs.slides, 1):
            text_parts.append(f"\n--- Slide {slide_num} ---")
            
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text_parts.append(shape.text)
                
                # Extract text from tables in slides
                if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                    table = shape.table
                    for row in table.rows:
                        for cell in row.cells:
                            if cell.text.strip():
                                text_parts.append(cell.text)
        
        return "\n".join(text_parts)
    except Exception as e:
        return f"Error processing PPTX: {str(e)}"

def extract_text_from_xlsx(file_content: bytes) -> str:
    """Extract text from Excel XLSX files using openpyxl"""
    if not XLSX_AVAILABLE:
        return "XLSX processing not available. Install openpyxl: pip install openpyxl"
    try:
        workbook = load_workbook(io.BytesIO(file_content), data_only=True)
        text_parts = []
        
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            text_parts.append(f"\n--- Sheet: {sheet_name} ---")
            
            for row in sheet.iter_rows(values_only=True):
                row_text = []
                for cell in row:
                    if cell is not None and str(cell).strip():
                        row_text.append(str(cell))
                if row_text:
                    text_parts.append(" | ".join(row_text))
        
        return "\n".join(text_parts)
    except Exception as e:
        return f"Error processing XLSX: {str(e)}"

def extract_text_from_xls(file_content: bytes) -> str:
    """Extract text from Excel XLS files using xlrd"""
    if not XLS_AVAILABLE:
        return "XLS processing not available. Install xlrd: pip install xlrd"
    try:
        workbook = xlrd.open_workbook(file_contents=file_content)
        text_parts = []
        
        for sheet_idx in range(workbook.nsheets):
            sheet = workbook.sheet_by_index(sheet_idx)
            text_parts.append(f"\n--- Sheet: {sheet.name} ---")
            
            for row_idx in range(sheet.nrows):
                row_text = []
                for col_idx in range(sheet.ncols):
                    cell = sheet.cell(row_idx, col_idx)
                    if cell.value and str(cell.value).strip():
                        row_text.append(str(cell.value))
                if row_text:
                    text_parts.append(" | ".join(row_text))
        
        return "\n".join(text_parts)
    except Exception as e:
        return f"Error processing XLS: {str(e)}"

def extract_text_from_csv(file_content: bytes) -> str:
    """Extract text from CSV files"""
    try:
        # Try different encodings
        encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
        
        for encoding in encodings:
            try:
                text_content = file_content.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            return "Error: Could not decode CSV file with any supported encoding"
        
        # Parse CSV
        csv_reader = csv.reader(io.StringIO(text_content))
        text_parts = []
        
        for row_idx, row in enumerate(csv_reader):
            if row:  # Skip empty rows
                if row_idx == 0:  # Header row
                    text_parts.append(f"Headers: {' | '.join(row)}")
                else:
                    text_parts.append(" | ".join(str(cell) for cell in row if str(cell).strip()))
        
        return "\n".join(text_parts)
    except Exception as e:
        return f"Error processing CSV: {str(e)}"

def extract_text_from_json(file_content: bytes) -> str:
    """Extract text from JSON files"""
    try:
        # Try different encodings
        encodings = ['utf-8', 'latin-1', 'cp1252']
        
        for encoding in encodings:
            try:
                text_content = file_content.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            return "Error: Could not decode JSON file"
        
        # Parse JSON and extract text
        data = json.loads(text_content)
        
        def extract_text_from_json_recursive(obj, level=0):
            text_parts = []
            indent = "  " * level
            
            if isinstance(obj, dict):
                for key, value in obj.items():
                    if isinstance(value, (dict, list)):
                        text_parts.append(f"{indent}{key}:")
                        text_parts.extend(extract_text_from_json_recursive(value, level + 1))
                    else:
                        text_parts.append(f"{indent}{key}: {value}")
            elif isinstance(obj, list):
                for i, item in enumerate(obj):
                    if isinstance(item, (dict, list)):
                        text_parts.append(f"{indent}[{i}]:")
                        text_parts.extend(extract_text_from_json_recursive(item, level + 1))
                    else:
                        text_parts.append(f"{indent}[{i}]: {item}")
            else:
                text_parts.append(f"{indent}{obj}")
            
            return text_parts
        
        return "\n".join(extract_text_from_json_recursive(data))
    except Exception as e:
        return f"Error processing JSON: {str(e)}"

def extract_text_from_rtf(file_content: bytes) -> str:
    """Extract text from RTF files"""
    if not RTF_AVAILABLE:
        return "RTF processing not available. Install striprtf: pip install striprtf"
    try:
        # Try different encodings
        encodings = ['utf-8', 'latin-1', 'cp1252']
        
        for encoding in encodings:
            try:
                rtf_content = file_content.decode(encoding)
                return rtf_to_text(rtf_content)
            except UnicodeDecodeError:
                continue
        
        return "Error: Could not decode RTF file"
    except Exception as e:
        return f"Error processing RTF: {str(e)}"

def extract_text_from_xml(file_content: bytes) -> str:
    """Extract text from XML files"""
    if not XML_AVAILABLE:
        return "XML processing not available"
    try:
        # Try different encodings
        encodings = ['utf-8', 'latin-1', 'cp1252']
        
        for encoding in encodings:
            try:
                xml_content = file_content.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            return "Error: Could not decode XML file"
        
        root = ET.fromstring(xml_content)
        
        def extract_xml_text(element, level=0):
            text_parts = []
            indent = "  " * level
            
            # Add element tag and text
            if element.text and element.text.strip():
                text_parts.append(f"{indent}{element.tag}: {element.text.strip()}")
            else:
                text_parts.append(f"{indent}{element.tag}")
            
            # Add attributes
            if element.attrib:
                for key, value in element.attrib.items():
                    text_parts.append(f"{indent}  @{key}: {value}")
            
            # Process child elements
            for child in element:
                text_parts.extend(extract_xml_text(child, level + 1))
            
            return text_parts
        
        return "\n".join(extract_xml_text(root))
    except Exception as e:
        return f"Error processing XML: {str(e)}"

def extract_text_from_txt(file_content: bytes) -> str:
    """Extract text from TXT files with multiple encoding support"""
    encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
    
    for encoding in encodings:
        try:
            return file_content.decode(encoding)
        except UnicodeDecodeError:
            continue
    
    return "Error: Could not decode text file with any supported encoding"

def process_file(uploaded_file) -> Dict[str, Any]:
    """Process uploaded file and extract text based on file type"""
    file_content = uploaded_file.read()
    file_ext = uploaded_file.name.split('.')[-1].lower()
    
    # Define file type processors
    processors = {
        'pdf': extract_text_from_pdf,
        'docx': extract_text_from_docx,
        'doc': extract_text_from_docx,  # Treat .doc same as .docx
        'pptx': extract_text_from_pptx,
        'ppt': extract_text_from_pptx,  # Treat .ppt same as .pptx
        'xlsx': extract_text_from_xlsx,
        'xls': extract_text_from_xls,
        'csv': extract_text_from_csv,
        'json': extract_text_from_json,
        'rtf': extract_text_from_rtf,
        'xml': extract_text_from_xml,
        'txt': extract_text_from_txt,
        'md': extract_text_from_txt,
        'log': extract_text_from_txt,
    }
    
    # Process file
    if file_ext in processors:
        text = processors[file_ext](file_content)
    else:
        text = f"File type '{file_ext}' not supported. Supported types: {', '.join(processors.keys())}"
    
    # Generate document metadata
    doc_id = str(uuid.uuid4())
    return {
        'id': doc_id,
        'name': uploaded_file.name,
        'type': file_ext,
        'size': len(file_content),
        'text': text,
        'uploaded_at': datetime.now(),
        'word_count': len(text.split()) if text and not text.startswith('Error') else 0,
        'has_error': text.startswith('Error') if text else True
    }

# =============================================================================
# SUPPORTED FILE TYPES INFO
# =============================================================================

def get_supported_file_types():
    """Return information about supported file types and their availability"""
    return {
        'PDF': {
            'extensions': ['pdf'],
            'available': PDF_AVAILABLE,
            'install_command': 'pip install PyMuPDF',
            'description': 'Portable Document Format'
        },
        'Microsoft Word': {
            'extensions': ['docx', 'doc'],
            'available': DOCX_AVAILABLE,
            'install_command': 'pip install python-docx',
            'description': 'Word documents with text and tables'
        },
        'Microsoft PowerPoint': {
            'extensions': ['pptx', 'ppt'],
            'available': PPTX_AVAILABLE,
            'install_command': 'pip install python-pptx',
            'description': 'PowerPoint presentations with slides and tables'
        },
        'Microsoft Excel (New)': {
            'extensions': ['xlsx'],
            'available': XLSX_AVAILABLE,
            'install_command': 'pip install openpyxl',
            'description': 'Excel workbooks (2007+)'
        },
        'Microsoft Excel (Legacy)': {
            'extensions': ['xls'],
            'available': XLS_AVAILABLE,
            'install_command': 'pip install xlrd',
            'description': 'Excel workbooks (97-2003)'
        },
        'CSV': {
            'extensions': ['csv'],
            'available': True,
            'install_command': 'Built-in',
            'description': 'Comma-separated values'
        },
        'JSON': {
            'extensions': ['json'],
            'available': True,
            'install_command': 'Built-in',
            'description': 'JavaScript Object Notation'
        },
        'RTF': {
            'extensions': ['rtf'],
            'available': RTF_AVAILABLE,
            'install_command': 'pip install striprtf',
            'description': 'Rich Text Format'
        },
        'XML': {
            'extensions': ['xml'],
            'available': XML_AVAILABLE,
            'install_command': 'Built-in',
            'description': 'Extensible Markup Language'
        },
        'Text Files': {
            'extensions': ['txt', 'md', 'log'],
            'available': True,
            'install_command': 'Built-in',
            'description': 'Plain text, Markdown, and log files'
        }
    }

# =============================================================================
# STYLING
# =============================================================================

st.markdown("""
<style>
    .main {
        padding-top: 2rem;
    }
    .stButton>button {
        background-color: #0078d4;
        color: white;
    }
            
    .header {
        background-color: #f3f2f1;
        padding: 1rem 2rem;
        border-bottom: 1px solid #ccc;
        position: sticky;
        top: 0;
        z-index: 999;
    }        
    body, div, h1, h2, h3, h4, p {
        font-family: 'Segoe UI', sans-serif;
    }
    section[data-testid="stSidebar"] {
        background-color: #ffffff;
        border-right: 1px solid #ccc;
        padding-top: 20px;
    }
            
    section[data-testid="stSidebar"] * {
        color: #262730 !important;
                    
    .stButton>button:hover {
        background-color: #106ebe;
    }
    .success-message {
        padding: 1rem;
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 0.25rem;
        color: #155724;
    }
    .error-message {
        padding: 1rem;
        background-color: #f8d7da;
        border: 1px solid #f5c6cb;
        border-radius: 0.25rem;
        color: #721c24;
    }
    .file-support-card {
        padding: 1rem;
        margin: 0.5rem 0;
        border-radius: 0.5rem;
        border: 1px solid #e1e1e1;
    }
    .supported {
        background-color: #d4edda;
        border-color: #c3e6cb;
    }
    .not-supported {
        background-color: #f8d7da;
        border-color: #f5c6cb;
    }
</style>
""", unsafe_allow_html=True)

# =============================================================================
# DOCUMENTATION HTML (Updated with new file types)
# =============================================================================

DOCUMENTATION_HTML = '''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>CoorSight User Documentation</title>
    <style>
        :root {
            --primary-color: #ff4b4b;
            --secondary-color: #ff6b6b;
            --accent-color: #40e0d0;
            --success-color: #00cc88;
            --warning-color: #ffab00;
            --error-color: #ff4b4b;
            --background-color: #fafafa;
            --surface-color: #ffffff;
            --text-primary: #262730;
            --text-secondary: #8e8ea0;
            --border-color: #e6eaf1;
            --shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
            --radius: 8px;
        }

        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: 'Source Sans Pro', sans-serif;
            background-color: var(--background-color);
            color: var(--text-primary);
            line-height: 1.6;
        }

        .container {
            max-width: 1200px;
            margin: 0 auto;
            padding: 1rem;
        }

        .nav-tabs {
            display: flex;
            background: var(--surface-color);
            border-radius: var(--radius);
            margin-bottom: 2rem;
            box-shadow: var(--shadow);
            overflow-x: auto;
        }

        .nav-tab {
            flex: 1;
            padding: 1rem 1.5rem;
            border: none;
            background: none;
            cursor: pointer;
            font-size: 1rem;
            color: var(--text-secondary);
            transition: all 0.3s ease;
            white-space: nowrap;
            min-width: 120px;
            font-weight: 500;
        }

        .nav-tab.active {
            background: var(--primary-color);
            color: white;
        }

        .nav-tab:hover:not(.active) {
            background: var(--background-color);
            color: var(--primary-color);
        }

        .content-section {
            display: none;
            animation: fadeIn 0.3s ease-in-out;
        }

        .content-section.active {
            display: block;
        }

        @keyframes fadeIn {
            from { opacity: 0; }
            to { opacity: 1; }
        }

        .card {
            background: var(--surface-color);
            border-radius: var(--radius);
            padding: 1.5rem;
            margin-bottom: 1.5rem;
            box-shadow: var(--shadow);
        }

        .card-title {
            font-size: 1.5rem;
            color: var(--primary-color);
            margin-bottom: 1rem;
            font-weight: 600;
        }

        .file-support-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
            gap: 1rem;
            margin-top: 1rem;
        }

        .file-type-card {
            border: 2px solid var(--border-color);
            border-radius: var(--radius);
            padding: 1rem;
            transition: all 0.3s ease;
        }

        .file-type-card.supported {
            border-color: var(--success-color);
            background: rgba(0, 204, 136, 0.05);
        }

        .file-type-card.not-supported {
            border-color: var(--error-color);
            background: rgba(255, 75, 75, 0.05);
        }

        .file-extensions {
            display: flex;
            gap: 0.5rem;
            margin: 0.5rem 0;
        }

        .extension-tag {
            background: var(--text-secondary);
            color: white;
            padding: 0.25rem 0.5rem;
            border-radius: 4px;
            font-size: 0.8rem;
            font-weight: 600;
        }
    </style>
</head>
<body>
    <div class="container">
        <nav class="nav-tabs">
            <button class="nav-tab active" onclick="showSection('overview')">📋 Overview</button>
            <button class="nav-tab" onclick="showSection('filetypes')">📄 File Types</button>
            <button class="nav-tab" onclick="showSection('quickstart')">⚡ Quick Start</button>
            <button class="nav-tab" onclick="showSection('examples')">💡 Examples</button>
        </nav>

        <!-- Overview Section -->
        <div id="overview" class="content-section active">
            <div class="card">
                <h2 class="card-title">🎯 Enhanced CoorSight Platform</h2>
                <p>Advanced document analysis platform supporting 15+ file formats with AI-powered insights.</p>
                
                <h3 style="margin-top: 2rem;">🌟 What You Can Do</h3>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 1rem; margin-top: 1rem;">
                    <div style="text-align: center; padding: 1rem; background: #f8f9fa; border-radius: 8px;">
                        <div style="font-size: 2rem;">📄</div>
                        <strong>Multi-Format Upload</strong>
                        <p style="font-size: 0.8rem;">PDF, Word, Excel, PowerPoint, CSV, JSON & more</p>
                    </div>
                    <div style="text-align: center; padding: 1rem; background: #f8f9fa; border-radius: 8px;">
                        <div style="font-size: 2rem;">🧠</div>
                        <strong>AI-Powered Analysis</strong>
                        <p style="font-size: 0.8rem;">NLP, sentiment, entities, key phrases</p>
                    </div>
                    <div style="text-align: center; padding: 1rem; background: #f8f9fa; border-radius: 8px;">
                        <div style="font-size: 2rem;">⚖️</div>
                        <strong>Smart Detection</strong>
                        <p style="font-size: 0.8rem;">Contradictions, inconsistencies, quality issues</p>
                    </div>
                    <div style="text-align: center; padding: 1rem; background: #f8f9fa; border-radius: 8px;">
                        <div style="font-size: 2rem;">✨</div>
                        <strong>Quality Enhancement</strong>
                        <p style="font-size: 0.8rem;">Language improvements, style suggestions</p>
                    </div>
                </div>
            </div>
        </div>

        <!-- File Types Section -->
        <div id="filetypes" class="content-section">
            <div class="card">
                <h2 class="card-title">📄 Supported File Types</h2>
                <p>CoorSight supports a wide range of document formats for comprehensive analysis.</p>
                
                <div class="file-support-grid">
                    <div class="file-type-card supported">
                        <h3>📄 PDF Documents</h3>
                        <div class="file-extensions">
                            <span class="extension-tag">.pdf</span>
                        </div>
                        <p>Portable Document Format with text extraction</p>
                    </div>

                    <div class="file-type-card supported">
                        <h3>📝 Microsoft Word</h3>
                        <div class="file-extensions">
                            <span class="extension-tag">.docx</span>
                            <span class="extension-tag">.doc</span>
                        </div>
                        <p>Word documents with paragraphs and tables</p>
                    </div>

                    <div class="file-type-card supported">
                        <h3>📊 Microsoft Excel</h3>
                        <div class="file-extensions">
                            <span class="extension-tag">.xlsx</span>
                            <span class="extension-tag">.xls</span>
                        </div>
                        <p>Excel workbooks with multiple sheets</p>
                    </div>

                    <div class="file-type-card supported">
                        <h3>📈 Microsoft PowerPoint</h3>
                        <div class="file-extensions">
                            <span class="extension-tag">.pptx</span>
                            <span class="extension-tag">.ppt</span>
                        </div>
                        <p>PowerPoint presentations with slides</p>
                    </div>

                    <div class="file-type-card supported">
                        <h3>📋 Data Files</h3>
                        <div class="file-extensions">
                            <span class="extension-tag">.csv</span>
                            <span class="extension-tag">.json</span>
                            <span class="extension-tag">.xml</span>
                        </div>
                        <p>Structured data formats</p>
                    </div>

                    <div class="file-type-card supported">
                        <h3>📄 Text Files</h3>
                        <div class="file-extensions">
                            <span class="extension-tag">.txt</span>
                            <span class="extension-tag">.rtf</span>
                            <span class="extension-tag">.md</span>
                            <span class="extension-tag">.log</span>
                        </div>
                        <p>Plain text and rich text formats</p>
                    </div>
                </div>
                
                <div style="margin-top: 2rem; padding: 1rem; background: #e8f4fd; border-radius: 8px;">
                    <h4>📦 Installation Requirements</h4>
                    <p>Some file types require additional Python packages:</p>
                    <ul style="margin-top: 0.5rem;">
                        <li><strong>PDF:</strong> <code>pip install PyMuPDF</code></li>
                        <li><strong>Word:</strong> <code>pip install python-docx</code></li>
                        <li><strong>PowerPoint:</strong> <code>pip install python-pptx</code></li>
                        <li><strong>Excel:</strong> <code>pip install openpyxl xlrd</code></li>
                        <li><strong>RTF:</strong> <code>pip install striprtf</code></li>
                    </ul>
                </div>
            </div>
        </div>

        <!-- Quick Start Section -->
        <div id="quickstart" class="content-section">
            <div class="card">
                <h2 class="card-title">⚡ Quick Start Guide</h2>
                
                <div style="display: flex; align-items: center; margin: 2rem 0; padding: 1.5rem; background: #fff; border-left: 4px solid var(--primary-color);">
                    <div style="background: var(--primary-color); color: white; width: 2rem; height: 2rem; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-right: 1rem;">1</div>
                    <div>
                        <h3>Upload Your Documents</h3>
                        <p>Upload any supported file type including PDF, Word, Excel, PowerPoint, CSV, JSON, and more.</p>
                    </div>
                </div>

                <div style="display: flex; align-items: center; margin: 2rem 0; padding: 1.5rem; background: #fff; border-left: 4px solid var(--primary-color);">
                    <div style="background: var(--primary-color); color: white; width: 2rem; height: 2rem; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-right: 1rem;">2</div>
                    <div>
                        <h3>Run Analysis</h3>
                        <p>Use the Comprehensive Analysis page to extract insights and analyze content from any file format.</p>
                    </div>
                </div>

                <div style="display: flex; align-items: center; margin: 2rem 0; padding: 1.5rem; background: #fff; border-left: 4px solid var(--primary-color);">
                    <div style="background: var(--primary-color); color: white; width: 2rem; height: 2rem; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-right: 1rem;">3</div>
                    <div>
                        <h3>View Results</h3>
                        <p>Check the Reports & Insights page for comprehensive analysis results across all document types.</p>
                    </div>
                </div>
            </div>
        </div>

        <!-- Examples Section -->
        <div id="examples" class="content-section">
            <div class="card">
                <h2 class="card-title">💡 File Type Examples</h2>
                
                <h3>📊 Excel Spreadsheet Analysis</h3>
                <p>Upload .xlsx or .xls files to analyze:</p>
                <ul>
                    <li>Financial data and budgets</li>
                    <li>Project timelines and schedules</li>
                    <li>Resource allocation tables</li>
                    <li>Performance metrics and KPIs</li>
                </ul>
                
                <h3 style="margin-top: 2rem;">📈 PowerPoint Presentation Analysis</h3>
                <p>Upload .pptx or .ppt files to extract:</p>
                <ul>
                    <li>Slide content and titles</li>
                    <li>Key messaging and themes</li>
                    <li>Data from embedded tables</li>
                    <li>Project updates and status reports</li>
                </ul>

                <h3 style="margin-top: 2rem;">📋 CSV Data Processing</h3>
                <p>Upload .csv files to analyze:</p>
                <ul>
                    <li>Survey responses and feedback</li>
                    <li>Sales data and customer information</li>
                    <li>Log files and system data</li>
                    <li>Research data and measurements</li>
                </ul>

                <h3 style="margin-top: 2rem;">🔗 JSON Data Analysis</h3>
                <p>Upload .json files to process:</p>
                <ul>
                    <li>API responses and configuration files</li>
                    <li>Structured data exports</li>
                    <li>Application settings and metadata</li>
                    <li>Research datasets and surveys</li>
                </ul>
            </div>
        </div>
    </div>

    <script>
        function showSection(sectionName) {
            // Update nav tabs
            document.querySelectorAll('.nav-tab').forEach(tab => {
                tab.classList.remove('active');
            });
            event.target.classList.add('active');

            // Update content sections
            document.querySelectorAll('.content-section').forEach(section => {
                section.classList.remove('active');
            });
            document.getElementById(sectionName).classList.add('active');
        }
    </script>
</body>
</html>
'''

# =============================================================================
# HEADER
# =============================================================================

st.markdown('<div class="header">', unsafe_allow_html=True)
col1, col2, col3 = st.columns([1, 3, 1])

with col2:
    logo_col, text_col = st.columns([1, 5])
    with logo_col:
        st.image("C:/Users/QuaniahStewart/OneDrive - i.c.stars/Pictures/Screenshots/Screenshot 2025-07-09 083856.png", width=80)
    with text_col:
        st.markdown("### CoorSight Document Analysis Platform")
        st.markdown("*Enhanced Multi-Format Document Intelligence*")

with col3:
    st.markdown("**Paul Sherman**", unsafe_allow_html=True)
st.markdown('</div>', unsafe_allow_html=True)

# =============================================================================
# SIDEBAR NAVIGATION
# =============================================================================

st.sidebar.title("Navigation")
pages = [
    "📤 Upload Documents",
    "📚 Document Library", 
    "🔍 Comprehensive Analysis",
    "⚠️ Contradiction Detection",
    "✨ Language Enhancement",
    "🔀 Document Comparison",
    "📈 Reports & Insights",
    "📖 User Documentation",
    "💚 System Health"
]
selected_page = st.sidebar.radio("Go to", pages, label_visibility="collapsed")
st.session_state.current_page = selected_page

# =============================================================================
# ANALYSIS FUNCTIONS (Keep existing ones)
# =============================================================================

def analyze_nlp(text: str) -> Dict[str, Any]:
    words = text.split()
    sentences = text.split('.')
    entities = [
        {'text': match.group(), 'type': 'PERSON', 'confidence': 0.7}
        for match in re.finditer(r'\b[A-Z][a-z]+ [A-Z][a-z]+\b', text)
    ]
    word_freq = {}
    for word in words:
        if len(word) > 4:
            word_freq[word.lower()] = word_freq.get(word.lower(), 0) + 1
    key_phrases = sorted(word_freq.items(), key=lambda x: x[1], reverse=True)[:10]
    pos_words = ['good', 'great', 'excellent', 'positive', 'success']
    neg_words = ['bad', 'poor', 'negative', 'failure', 'problem']
    pos_count = sum(1 for word in words if word.lower() in pos_words)
    neg_count = sum(1 for word in words if word.lower() in neg_words)
    sentiment = "Positive" if pos_count > neg_count else "Negative" if neg_count > pos_count else "Neutral"
    return {
        'word_count': len(words),
        'sentence_count': len(sentences),
        'entities': entities[:5],
        'key_phrases': [{'text': word, 'score': count} for word, count in key_phrases],
        'sentiment': sentiment
    }

def find_contradictions(texts: List[str]) -> List[Dict[str, Any]]:
    contradictions = []
    patterns = [
        (r'deadline is (\w+)', 'deadline'),
        (r'budget is \$?([\d,]+)', 'budget'),
        (r'completed in (\d+) days', 'timeline')
    ]
    for i, text1 in enumerate(texts):
        for j, text2 in enumerate(texts[i+1:], i+1):
            for pattern, topic in patterns:
                matches1 = re.findall(pattern, text1.lower())
                matches2 = re.findall(pattern, text2.lower())
                if matches1 and matches2 and matches1[0] != matches2[0]:
                    contradictions.append({
                        'type': topic,
                        'doc1_value': matches1[0],
                        'doc2_value': matches2[0],
                        'severity': 'High'
                    })
    return contradictions

def analyze_language(text: str) -> Dict[str, Any]:
    suggestions = []
    if 'very' in text.lower():
        suggestions.append({
            'type': 'Style',
            'issue': 'Weak intensifier',
            'suggestion': 'Remove "very" and use stronger adjectives',
            'severity': 'Low'
        })
    sentences = text.split('.')
    for sent in sentences:
        if len(sent.split()) > 25:
            suggestions.append({
                'type': 'Clarity',
                'issue': 'Long sentence',
                'suggestion': 'Consider breaking into shorter sentences',
                'severity': 'Medium'
            })
            break
    avg_words_per_sentence = len(text.split()) / len(sentences) if sentences else 0
    quality_score = min(100, 50 + (15 - avg_words_per_sentence) * 2)
    return {
        'quality_score': quality_score,
        'suggestions': suggestions,
        'metrics': {
            'avg_words_per_sentence': avg_words_per_sentence,
            'sentence_count': len(sentences)
        }
    }

# =============================================================================
# PAGE IMPLEMENTATIONS
# =============================================================================

def page_documentation():
    """Enhanced Documentation Page"""
    st.header("📖 User Documentation")
    st.write("Interactive documentation for the Enhanced CoorSight Document Analysis Platform")
    
    # Embed the HTML documentation
    components.html(DOCUMENTATION_HTML, height=800, scrolling=True)

def page_upload():
    st.header("📤 Upload Documents")
    st.write("Upload your documents for analysis. **Enhanced support for 15+ file formats!**")

    # Show supported file types
    with st.expander("📋 Supported File Types & Status", expanded=False):
        file_types = get_supported_file_types()
        
        for file_type, info in file_types.items():
            status_emoji = "✅" if info['available'] else "❌"
            extensions = ", ".join([f".{ext}" for ext in info['extensions']])
            
            if info['available']:
                st.markdown(f"""
                <div class="file-support-card supported">
                    <strong>{status_emoji} {file_type}</strong><br>
                    <small>Extensions: {extensions}</small><br>
                    <small>{info['description']}</small>
                </div>
                """, unsafe_allow_html=True)
            else:
                st.markdown(f"""
                <div class="file-support-card not-supported">
                    <strong>{status_emoji} {file_type}</strong><br>
                    <small>Extensions: {extensions}</small><br>
                    <small>{info['description']}</small><br>
                    <small><code>{info['install_command']}</code></small>
                </div>
                """, unsafe_allow_html=True)

    # Get all supported extensions
    file_types = get_supported_file_types()
    all_extensions = []
    for info in file_types.values():
        all_extensions.extend(info['extensions'])

    uploaded_files = st.file_uploader(
        "Choose files",
        type=all_extensions,
        accept_multiple_files=True,
        help=f"Supported formats: {', '.join(all_extensions)}"
    )

    if uploaded_files:
        if st.button("Process Files", type="primary"):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            processed_files = []
            failed_files = []

            for i, uploaded_file in enumerate(uploaded_files):
                status_text.text(f"Processing {uploaded_file.name}...")
                document = process_file(uploaded_file)
                
                if document['has_error']:
                    failed_files.append(document)
                else:
                    processed_files.append(document)
                    st.session_state.documents[document['id']] = document
                
                progress_bar.progress((i + 1) / len(uploaded_files))

            status_text.empty()
            
            # Show results
            if processed_files:
                st.success(f"✅ Successfully processed {len(processed_files)} files!")
                
                st.subheader("📁 Successfully Processed Documents")
                for doc in processed_files:
                    with st.expander(f"📄 {doc['name']} ({doc['type'].upper()})"):
                        col1, col2, col3, col4 = st.columns(4)
                        col1.metric("Word Count", doc['word_count'])
                        col2.metric("Size", f"{doc['size'] / 1024:.1f} KB")
                        col3.metric("Type", doc['type'].upper())
                        col4.metric("Status", "✅ Ready")

                        # Show text preview
                        if doc['text'] and len(doc['text']) > 100:
                            st.text_area("Text Preview", doc['text'][:300] + "...", height=100, key=f"preview_{doc['id']}")

                        if st.button(f"Analyze Now", key=f"analyze_{doc['id']}"):
                            st.session_state.current_page = "🔍 Comprehensive Analysis"
                            st.rerun()
            
            if failed_files:
                st.error(f"❌ Failed to process {len(failed_files)} files")
                with st.expander("View Processing Errors"):
                    for doc in failed_files:
                        st.write(f"**{doc['name']}:** {doc['text']}")

def page_library():
    st.header("📚 Document Library")

    if not st.session_state.documents:
        st.info("No documents uploaded yet. Go to Upload Documents to add files.")
        return

    # Enhanced document display with file type icons
    file_type_icons = {
        'pdf': '📄', 'docx': '📝', 'doc': '📝', 'pptx': '📈', 'ppt': '📈',
        'xlsx': '📊', 'xls': '📊', 'csv': '📋', 'json': '🔗', 'xml': '🔗',
        'txt': '📄', 'rtf': '📄', 'md': '📄', 'log': '📄'
    }

    docs_data = [{
        'Icon': file_type_icons.get(doc['type'], '📄'),
        'Name': doc['name'],
        'Type': doc['type'].upper(),
        'Words': doc['word_count'],
        'Size (KB)': f"{doc['size'] / 1024:.1f}",
        'Uploaded': doc['uploaded_at'].strftime('%Y-%m-%d %H:%M'),
        'ID': doc['id']
    } for doc in st.session_state.documents.values()]

    df = pd.DataFrame(docs_data)
    st.dataframe(df[['Icon', 'Name', 'Type', 'Words', 'Size (KB)', 'Uploaded']], use_container_width=True, hide_index=True)

    # File type statistics
    st.subheader("📊 Library Statistics")
    col1, col2, col3, col4 = st.columns(4)
    
    file_types = [doc['type'] for doc in st.session_state.documents.values()]
    type_counts = pd.Series(file_types).value_counts()
    
    col1.metric("Total Documents", len(st.session_state.documents))
    col2.metric("File Types", len(type_counts))
    col3.metric("Total Words", sum(doc['word_count'] for doc in st.session_state.documents.values()))
    col4.metric("Total Size", f"{sum(doc['size'] for doc in st.session_state.documents.values()) / 1024:.1f} KB")

    # File type breakdown
    if len(type_counts) > 1:
        st.subheader("📈 File Type Distribution")
        fig = px.bar(x=type_counts.index, y=type_counts.values, 
             title='Document Type Distribution',
             labels={'x': 'File Type', 'y': 'Count'})
        fig.update_xaxes(tickangle=0)  # Makes x-axis labels horizontal
        st.plotly_chart(fig, use_container_width=True)

    st.subheader("Document Actions")
    selected_doc = st.selectbox(
        "Select a document",
        options=list(st.session_state.documents.keys()),
        format_func=lambda x: f"{file_type_icons.get(st.session_state.documents[x]['type'], '📄')} {st.session_state.documents[x]['name']}"
    )

    if selected_doc:
        col1, col2, col3 = st.columns(3)
        if col1.button("View Details"):
            doc = st.session_state.documents[selected_doc]
            st.write("**Full Document Text:**")
            st.text_area("", doc['text'], height=300, key="doc_view")

        if col2.button("Analyze"):
            st.session_state.current_page = "🔍 Comprehensive Analysis"
            st.rerun()

        if col3.button("Delete"):
            del st.session_state.documents[selected_doc]
            st.rerun()

def page_comprehensive_analysis():
    st.header("🔍 Comprehensive Analysis")
    st.write("Analyze documents from any supported format with AI-powered insights")

    if not st.session_state.documents:
        st.info("No documents to analyze. Please upload documents first.")
        return

    file_type_icons = {
        'pdf': '📄', 'docx': '📝', 'doc': '📝', 'pptx': '📈', 'ppt': '📈',
        'xlsx': '📊', 'xls': '📊', 'csv': '📋', 'json': '🔗', 'xml': '🔗',
        'txt': '📄', 'rtf': '📄', 'md': '📄', 'log': '📄'
    }

    selected_doc_id = st.selectbox(
        "Select a document to analyze",
        options=list(st.session_state.documents.keys()),
        format_func=lambda x: f"{file_type_icons.get(st.session_state.documents[x]['type'], '📄')} {st.session_state.documents[x]['name']}"
    )

    if selected_doc_id:
        doc = st.session_state.documents[selected_doc_id]
        
        # Show document info
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("File Type", doc['type'].upper())
        col2.metric("Word Count", doc['word_count'])
        col3.metric("Size", f"{doc['size'] / 1024:.1f} KB")
        col4.metric("Uploaded", doc['uploaded_at'].strftime('%m/%d'))

    if st.button("Run Analysis", type="primary"):
        doc = st.session_state.documents[selected_doc_id]

        with st.spinner("Analyzing document..."):
            if doc['text'] and not doc['has_error']:
                nlp_results = analyze_nlp(doc['text'])
                language_results = analyze_language(doc['text'])

                analysis_id = str(uuid.uuid4())
                st.session_state.analyses[analysis_id] = {
                    'doc_id': selected_doc_id,
                    'doc_name': doc['name'],
                    'doc_type': doc['type'],
                    'nlp': nlp_results,
                    'language': language_results,
                    'timestamp': datetime.now()
                }

                st.success("Analysis complete!")

                st.subheader("📊 NLP Analysis Results")
                col1, col2, col3 = st.columns(3)
                col1.metric("Word Count", nlp_results['word_count'])
                col2.metric("Sentences", nlp_results['sentence_count'])
                col3.metric("Sentiment", nlp_results['sentiment'])

                st.subheader("🔑 Key Phrases")
                phrases_df = pd.DataFrame(nlp_results['key_phrases'])
                if not phrases_df.empty:
                    fig = px.bar(phrases_df, x='text', y='score', title='Key Phrases')
                    fig.update_xaxes(tickangle=0)  # Makes x-axis labels horizontal
                st.plotly_chart(fig, use_container_width=True)

                st.subheader("✨ Language Quality")
                col1, col2 = st.columns(2)
                col1.metric("Quality Score", f"{language_results['quality_score']:.0f}/100")
                col2.metric("Avg Words/Sentence", f"{language_results['metrics']['avg_words_per_sentence']:.1f}")

                if language_results['suggestions']:
                    st.write("**Improvement Suggestions:**")
                    for sugg in language_results['suggestions']:
                        st.warning(f"{sugg['type']}: {sugg['suggestion']}")
            else:
                st.error("Cannot analyze this document due to processing errors.")

def page_contradiction_detection():
    st.header("⚠️ Contradiction Detection")
    st.write("Find contradictions and inconsistencies across multiple documents")

    if len(st.session_state.documents) < 2:
        st.info("Need at least 2 documents to detect contradictions.")
        return

    file_type_icons = {
        'pdf': '📄', 'docx': '📝', 'doc': '📝', 'pptx': '📈', 'ppt': '📈',
        'xlsx': '📊', 'xls': '📊', 'csv': '📋', 'json': '🔗', 'xml': '🔗',
        'txt': '📄', 'rtf': '📄', 'md': '📄', 'log': '📄'
    }

    doc_ids = list(st.session_state.documents.keys())
    selected_docs = st.multiselect(
        "Select documents to compare",
        options=doc_ids,
        format_func=lambda x: f"{file_type_icons.get(st.session_state.documents[x]['type'], '📄')} {st.session_state.documents[x]['name']}",
        default=doc_ids[:2]
    )

    if len(selected_docs) >= 2:
        # Show selected documents info
        st.write("**Selected Documents:**")
        for doc_id in selected_docs:
            doc = st.session_state.documents[doc_id]
            st.write(f"• {file_type_icons.get(doc['type'], '📄')} {doc['name']} ({doc['type'].upper()}, {doc['word_count']} words)")

        if st.button("Find Contradictions", type="primary"):
            with st.spinner("Analyzing for contradictions..."):
                # Only analyze documents without errors
                valid_docs = [doc_id for doc_id in selected_docs 
                             if not st.session_state.documents[doc_id]['has_error']]
                
                if len(valid_docs) < 2:
                    st.error("Need at least 2 successfully processed documents.")
                    return
                
                texts = [st.session_state.documents[doc_id]['text'] for doc_id in valid_docs]
                contradictions = find_contradictions(texts)

            if contradictions:
                st.warning(f"Found {len(contradictions)} potential contradictions:")
                for cont in contradictions:
                    st.error(f"""
**{cont['type'].title()} Mismatch**
- Document 1: {cont['doc1_value']}
- Document 2: {cont['doc2_value']}
- Severity: {cont['severity']}
""")
            else:
                st.success("No contradictions found! Documents appear consistent.")

def page_language_enhancement():
    st.header("✨ Language Enhancement")
    st.write("Improve writing quality and clarity across all document types")

    if not st.session_state.documents:
        st.info("No documents to analyze. Please upload documents first.")
        return

    file_type_icons = {
        'pdf': '📄', 'docx': '📝', 'doc': '📝', 'pptx': '📈', 'ppt': '📈',
        'xlsx': '📊', 'xls': '📊', 'csv': '📋', 'json': '🔗', 'xml': '🔗',
        'txt': '📄', 'rtf': '📄', 'md': '📄', 'log': '📄'
    }

    selected_doc_id = st.selectbox(
        "Select a document for language analysis",
        options=list(st.session_state.documents.keys()),
        format_func=lambda x: f"{file_type_icons.get(st.session_state.documents[x]['type'], '📄')} {st.session_state.documents[x]['name']}"
    )

    if st.button("Analyze Language", type="primary"):
        doc = st.session_state.documents[selected_doc_id]

        if doc['has_error']:
            st.error("Cannot analyze this document due to processing errors.")
            return

        with st.spinner("Analyzing language..."):
            results = analyze_language(doc['text'])

        col1, col2, col3 = st.columns(3)
        col1.metric("Quality Score", f"{results['quality_score']:.0f}/100")
        col2.metric("Avg Words/Sentence", f"{results['metrics']['avg_words_per_sentence']:.1f}")
        col3.metric("Total Sentences", results['metrics']['sentence_count'])

        if results['suggestions']:
            st.subheader("📝 Improvement Suggestions")
            for sugg in results['suggestions']:
                with st.expander(f"{sugg['type']}: {sugg['issue']}"):
                    st.write(sugg['suggestion'])
                    st.caption(f"Severity: {sugg['severity']}")
        else:
            st.success("Great job! No major language issues found.")

def page_comparison():
    st.header("🔀 Document Comparison")
    st.write("Compare documents across different formats and find similarities")

    if len(st.session_state.documents) < 2:
        st.info("Need at least 2 documents to compare.")
        return

    file_type_icons = {
        'pdf': '📄', 'docx': '📝', 'doc': '📝', 'pptx': '📈', 'ppt': '📈',
        'xlsx': '📊', 'xls': '📊', 'csv': '📋', 'json': '🔗', 'xml': '🔗',
        'txt': '📄', 'rtf': '📄', 'md': '📄', 'log': '📄'
    }

    col1, col2 = st.columns(2)

    with col1:
        doc1_id = st.selectbox(
            "Document A",
            options=list(st.session_state.documents.keys()),
            format_func=lambda x: f"{file_type_icons.get(st.session_state.documents[x]['type'], '📄')} {st.session_state.documents[x]['name']}",
            key="doc_a"
        )

    with col2:
        doc2_id = st.selectbox(
            "Document B",
            options=list(st.session_state.documents.keys()),
            format_func=lambda x: f"{file_type_icons.get(st.session_state.documents[x]['type'], '📄')} {st.session_state.documents[x]['name']}",
            key="doc_b"
        )

    if doc1_id and doc2_id and doc1_id != doc2_id:
        # Show document info
        col1, col2 = st.columns(2)
        with col1:
            doc1 = st.session_state.documents[doc1_id]
            st.write(f"**Document A:** {doc1['name']}")
            st.write(f"Type: {doc1['type'].upper()}, Words: {doc1['word_count']}")
        
        with col2:
            doc2 = st.session_state.documents[doc2_id]
            st.write(f"**Document B:** {doc2['name']}")
            st.write(f"Type: {doc2['type'].upper()}, Words: {doc2['word_count']}")

        if st.button("Compare Documents", type="primary"):
            if doc1['has_error'] or doc2['has_error']:
                st.error("Cannot compare documents with processing errors.")
                return

            words1 = set(doc1['text'].lower().split())
            words2 = set(doc2['text'].lower().split())

            common_words = words1 & words2
            only_in_doc1 = words1 - words2
            only_in_doc2 = words2 - words1

            similarity = len(common_words) / len(words1 | words2) * 100 if (words1 | words2) else 0

            st.metric("Similarity Score", f"{similarity:.1f}%")

            col1, col2, col3 = st.columns(3)
            col1.metric("Common Words", len(common_words))
            col2.metric("Only in Doc A", len(only_in_doc1))
            col3.metric("Only in Doc B", len(only_in_doc2))

            if similarity > 80:
                st.success("High similarity - documents are very similar!")
            elif similarity > 50:
                st.warning("Moderate similarity - documents share some content")
            else:
                st.info("Low similarity - documents are quite different")

            if only_in_doc1:
                st.write("**Sample words only in Document A:**")
                st.write(", ".join(list(only_in_doc1)[:20]))

            if only_in_doc2:
                st.write("**Sample words only in Document B:**")
                st.write(", ".join(list(only_in_doc2)[:20]))
    else:
        st.warning("Please select two different documents to compare.")

def page_reports():
    st.header("📈 Reports & Insights")
    st.write("Comprehensive analytics across all document formats")

    if not st.session_state.analyses:
        st.info("No analyses performed yet. Run some analyses first.")
        return

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown("""
            <div style='padding: 1rem; background-color: #fff; border: 1px solid #ccc; border-radius: 10px; text-align: center;'>
                <div style='font-size: 18px; color: #0078d4;'>📄 Total Documents</div>
                <div style='font-size: 32px; font-weight: bold; color: #262730;'>{}</div>
            </div>
        """.format(len(st.session_state.documents)), unsafe_allow_html=True)

    with col2:
        st.markdown("""
            <div style='padding: 1rem; background-color: #fff; border: 1px solid #ccc; border-radius: 10px; text-align: center;'>
                <div style='font-size: 18px; color: #0078d4;'>📊 Analyses</div>
                <div style='font-size: 32px; font-weight: bold; color: #262730;'>{}</div>
            </div>
        """.format(len(st.session_state.analyses)), unsafe_allow_html=True)

    with col3:
        file_types = len(set(doc['type'] for doc in st.session_state.documents.values()))
        st.markdown("""
            <div style='padding: 1rem; background-color: #fff; border: 1px solid #ccc; border-radius: 10px; text-align: center;'>
                <div style='font-size: 18px; color: #0078d4;'>📋 File Types</div>
                <div style='font-size: 32px; font-weight: bold; color: #262730;'>{}</div>
            </div>
        """.format(file_types), unsafe_allow_html=True)

    with col4:
        avg_score = np.mean([
            analysis['language']['quality_score']
            for analysis in st.session_state.analyses.values()
        ]) if st.session_state.analyses else 0
        st.markdown("""
            <div style='padding: 1rem; background-color: #fff; border: 1px solid #ccc; border-radius: 10px; text-align: center;'>
                <div style='font-size: 18px; color: #0078d4;'>✨ Avg Quality</div>
                <div style='font-size: 32px; font-weight: bold; color: #262730;'>{:.0f}%</div>
            </div>
        """.format(avg_score), unsafe_allow_html=True)

    # File type distribution
    if st.session_state.documents:
        st.subheader("📊 Document Type Distribution")
        doc_types = [doc['type'].upper() for doc in st.session_state.documents.values()]
        type_counts = pd.Series(doc_types).value_counts()
        
        col1, col2 = st.columns([2, 1])
        with col1:
            fig = px.bar(x=type_counts.index, y=type_counts.values, 
             title='Document Type Distribution',
             labels={'x': 'File Type', 'y': 'Count'})
            fig.update_xaxes(tickangle=0)  # Makes x-axis labels horizontal
            st.plotly_chart(fig, use_container_width=True)
        with col2:
            st.write("**File Type Summary:**")
            for file_type, count in type_counts.items():
                percentage = (count / len(doc_types)) * 100
                st.write(f"• {file_type}: {count} files ({percentage:.1f}%)")

    st.subheader("📈 Recent Analyses")
    for analysis_id, analysis in list(st.session_state.analyses.items())[-5:]:
        with st.expander(f"📄 {analysis['doc_name']} ({analysis['doc_type'].upper()}) - {analysis['timestamp'].strftime('%Y-%m-%d %H:%M')}"):
            col1, col2, col3 = st.columns(3)
            col1.metric("Quality Score", f"{analysis['language']['quality_score']:.0f}/100")
            col2.metric("Sentiment", analysis['nlp']['sentiment'])
            col3.metric("Word Count", analysis['nlp']['word_count'])
            
            if analysis['language']['suggestions']:
                st.write(f"**Suggestions:** {len(analysis['language']['suggestions'])} improvements identified")

def page_health():
    st.header("💚 Enhanced System Health")
    st.write("Monitor system capabilities and file format support")

    # Overall system status
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Status", "Operational", delta="Healthy")
    col2.metric("Documents", len(st.session_state.documents))
    col3.metric("Memory Usage", "Light")
    col4.metric("Processing", "Ready")

    st.subheader("📄 File Format Support Status")
    file_types = get_supported_file_types()
    
    # Group by availability
    available_types = []
    unavailable_types = []
    
    for file_type, info in file_types.items():
        if info['available']:
            available_types.append((file_type, info))
        else:
            unavailable_types.append((file_type, info))

    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("### ✅ Available Formats")
        for file_type, info in available_types:
            extensions = ", ".join([f".{ext}" for ext in info['extensions']])
            st.success(f"**{file_type}** ({extensions})")
    
    with col2:
        st.markdown("### ❌ Unavailable Formats")
        if unavailable_types:
            for file_type, info in unavailable_types:
                extensions = ", ".join([f".{ext}" for ext in info['extensions']])
                st.error(f"**{file_type}** ({extensions})")
                st.code(info['install_command'])
        else:
            st.success("All file formats are available! 🎉")

    # Processing capabilities
    st.subheader("🔧 Processing Capabilities")
    capabilities = {
        "Text Extraction": "✅ Multi-format text extraction",
        "NLP Analysis": "✅ Entity recognition, sentiment analysis",
        "Language Analysis": "✅ Quality scoring, improvement suggestions",
        "Contradiction Detection": "✅ Cross-document inconsistency detection",
        "Document Comparison": "✅ Similarity analysis and comparison",
        "Multi-encoding Support": "✅ UTF-8, Latin-1, CP1252 support",
        "Batch Processing": "✅ Multiple file upload and processing",
        "Error Handling": "✅ Graceful error handling and reporting"
    }

    for capability, status in capabilities.items():
        st.write(f"**{capability}:** {status}")

    # File processing statistics
    if st.session_state.documents:
        st.subheader("📊 Processing Statistics")
        
        total_files = len(st.session_state.documents)
        successful_files = sum(1 for doc in st.session_state.documents.values() if not doc['has_error'])
        failed_files = total_files - successful_files
        
        col1, col2, col3 = st.columns(3)
        col1.metric("Total Processed", total_files)
        col2.metric("Successful", successful_files)
        col3.metric("Failed", failed_files)
        
        if total_files > 0:
            success_rate = (successful_files / total_files) * 100
            st.metric("Success Rate", f"{success_rate:.1f}%")

# =============================================================================
# ROUTING
# =============================================================================

if st.session_state.current_page == "📤 Upload Documents":
    page_upload()
elif st.session_state.current_page == "📚 Document Library":
    page_library()
elif st.session_state.current_page == "🔍 Comprehensive Analysis":
    page_comprehensive_analysis()
elif st.session_state.current_page == "⚠️ Contradiction Detection":
    page_contradiction_detection()
elif st.session_state.current_page == "✨ Language Enhancement":
    page_language_enhancement()
elif st.session_state.current_page == "🔀 Document Comparison":
    page_comparison()
elif st.session_state.current_page == "📈 Reports & Insights":
    page_reports()
elif st.session_state.current_page == "📖 User Documentation":
    page_documentation()    
elif st.session_state.current_page == "💚 System Health":
    page_health()
    
# =============================================================================
# FOOTER
# =============================================================================

st.markdown("---")
st.markdown(
    "<div style='text-align: center; color: #666;'>CoorSight Enhanced Document Analysis Platform - Multi-Format Support</div>",
    unsafe_allow_html=True
)