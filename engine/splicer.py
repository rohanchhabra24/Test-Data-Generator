# engine/splicer.py
import csv
import io

def splice_fixed(row_str, new_value, start_idx, length):
    """
    Splices a new value into a fixed-width string.
    Ensures the replacement is padded or truncated to the exact length.
    Preserves original newline characters if present.
    """
    new_value = new_value.ljust(length)[:length]
    
    # Preserve line endings
    newline = ""
    if row_str.endswith('\r\n'):
        row_core = row_str[:-2]
        newline = '\r\n'
    elif row_str.endswith('\n'):
        row_core = row_str[:-1]
        newline = '\n'
    else:
        row_core = row_str
        
    # Pad row_core if it is shorter than start_idx + length
    if len(row_core) < start_idx + length:
        row_core = row_core.ljust(start_idx + length)
        
    spliced_core = row_core[:start_idx] + new_value + row_core[start_idx + length:]
    return spliced_core + newline

def splice_csv(row_str, new_value, col_index, delimiter=','):
    """
    Splices a new value into a delimited CSV row string.
    Uses standard csv module to be quote-aware and handle nested separators.
    Preserves original newline characters.
    """
    newline = ""
    if row_str.endswith('\r\n'):
        row_core = row_str[:-2]
        newline = '\r\n'
    elif row_str.endswith('\n'):
        row_core = row_str[:-1]
        newline = '\n'
    else:
        row_core = row_str
        
    f = io.StringIO(row_core)
    reader = csv.reader(f, delimiter=delimiter)
    try:
        parts = next(reader)
    except StopIteration:
        parts = []
        
    # Pad columns if col_index is out of range
    if len(parts) <= col_index:
        parts.extend([''] * (col_index - len(parts) + 1))
        
    parts[col_index] = new_value
    
    out = io.StringIO()
    writer = csv.writer(out, delimiter=delimiter, lineterminator='')
    writer.writerow(parts)
    return out.getvalue() + newline

def find_column_index_by_header(header_row_str, header_name, delimiter=','):
    """
    Parses a CSV header row and returns the 0-based index of header_name.
    Returns -1 if not found.
    """
    if header_row_str.endswith('\r\n'):
        row_core = header_row_str[:-2]
    elif header_row_str.endswith('\n'):
        row_core = header_row_str[:-1]
    else:
        row_core = header_row_str
        
    f = io.StringIO(row_core)
    reader = csv.reader(f, delimiter=delimiter)
    try:
        parts = next(reader)
    except StopIteration:
        return -1
        
    # Trim and match case-insensitively for higher usability
    target = header_name.strip().lower()
    for idx, part in enumerate(parts):
        if part.strip().lower() == target:
            return idx
            
    return -1
