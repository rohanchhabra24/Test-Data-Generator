# engine/file_reader.py
import csv
import io
import openpyxl

def detect_line_ending(content_bytes):
    """Detects line endings from raw bytes (returns '\\r\\n' or '\\n')."""
    if b'\r\n' in content_bytes[:20480]:  # check first 20KB
        return '\r\n'
    return '\n'

def read_text_file(file_bytes, encoding='utf-8', header_count=0, trailer_count=0):
    """
    Reads a text file (CSV, TXT, TRN) and splits it into headers, data, and trailer lines.
    Preserves exact raw lines including original line endings.
    """
    line_ending = detect_line_ending(file_bytes)
    text_content = file_bytes.decode(encoding, errors='replace')
    
    # Split lines keeping line ending characters or splitting cleanly
    # We want to preserve exact lines
    raw_lines = text_content.splitlines(keepends=True)
    
    total_lines = len(raw_lines)
    
    headers = []
    data = []
    trailers = []
    
    if total_lines > 0:
        # Extract headers
        headers = raw_lines[:header_count]
        
        # Extract trailers
        if trailer_count > 0:
            data_end = max(header_count, total_lines - trailer_count)
            data = raw_lines[header_count:data_end]
            trailers = raw_lines[data_end:]
        else:
            data = raw_lines[header_count:]
            trailers = []
            
    return {
        "headers": headers,
        "data": data,
        "trailers": trailers,
        "line_ending": line_ending,
        "total_count": total_lines
    }

def read_xlsx_file(file_bytes, header_count=0, trailer_count=0):
    """
    Reads an Excel (XLSX) file using openpyxl.
    Returns row lists of cell values split into headers, data, and trailers,
    along with openpyxl metadata.
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
    sheet = wb.active
    
    rows = []
    # Read cell values from each row
    for r in sheet.iter_rows(values_only=False):
        row_vals = [cell.value for cell in r]
        rows.append(row_vals)
        
    total_rows = len(rows)
    headers = []
    data = []
    trailers = []
    
    if total_rows > 0:
        headers = rows[:header_count]
        if trailer_count > 0:
            data_end = max(header_count, total_rows - trailer_count)
            data = rows[header_count:data_end]
            trailers = rows[data_end:]
        else:
            data = rows[header_count:]
            trailers = []
            
    return {
        "headers": headers,
        "data": data,
        "trailers": trailers,
        "total_count": total_rows,
        "workbook": wb,
        "sheet_name": sheet.title
    }
