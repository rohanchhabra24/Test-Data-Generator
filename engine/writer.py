# engine/writer.py
import io
import openpyxl
from engine.splicer import splice_fixed, splice_csv

def generate_text_data_rows(template_row, scenarios_to_run, pan_fields, scenario_map, delimiter=',', file_type='CSV'):
    """
    Generates modified data rows for each active scenario.
    Handles both CSV and Fixed-width splicing.
    """
    generated_rows = []
    
    # Sort fixed-width fields right-to-left (start index descending) to prevent shifts
    fixed_fields = [f for f in pan_fields if f["location_type"] in ("fixed_width", "Fixed-width Position")]
    csv_fields = [f for f in pan_fields if f["location_type"] in ("column", "column_header", "Column Index", "Column Header Name")]
    
    # Ensure start is cast to int and sort descending
    fixed_fields.sort(key=lambda x: int(x.get("start", 0)), reverse=True)
    
    for scenario_idx in scenarios_to_run:
        row = template_row
        
        # 1. Apply fixed-width splices first (right-to-left)
        for field in fixed_fields:
            field_id = field["field_id"]
            scenarios = scenario_map.get(field_id, [])
            if scenario_idx < len(scenarios):
                scenario = scenarios[scenario_idx]
                mode = field["mode"].lower()
                val = scenario["token_value"] if mode == "tokenization" else scenario["detoken_value"]
                
                start_idx = int(field["start"]) - 1  # UI 1-based to 0-based
                length = int(field["length"])
                row = splice_fixed(row, val, start_idx, length)
                
        # 2. Apply CSV splices
        for field in csv_fields:
            field_id = field["field_id"]
            scenarios = scenario_map.get(field_id, [])
            if scenario_idx < len(scenarios):
                scenario = scenarios[scenario_idx]
                mode = field["mode"].lower()
                val = scenario["token_value"] if mode == "tokenization" else scenario["detoken_value"]
                
                col_index = int(field["column_index"]) - 1  # UI 1-based to 0-based
                row = splice_csv(row, val, col_index, delimiter)
                
        generated_rows.append(row)
        
    return generated_rows

def generate_xlsx_data_rows(template_row_list, scenarios_to_run, pan_fields, scenario_map):
    """
    Generates list of modified cell values for each active XLSX row scenario.
    """
    generated_rows = []
    
    for scenario_idx in scenarios_to_run:
        row_vals = list(template_row_list)  # Copy the cell values
        
        for field in pan_fields:
            field_id = field["field_id"]
            scenarios = scenario_map.get(field_id, [])
            if scenario_idx < len(scenarios):
                scenario = scenarios[scenario_idx]
                mode = field["mode"].lower()
                val = scenario["token_value"] if mode == "tokenization" else scenario["detoken_value"]
                
                col_index = int(field["column_index"]) - 1  # UI 1-based to 0-based
                
                # Pad list if index is out of bounds
                if len(row_vals) <= col_index:
                    row_vals.extend([None] * (col_index - len(row_vals) + 1))
                    
                row_vals[col_index] = val
                
        generated_rows.append(row_vals)
        
    return generated_rows

def assemble_text_file(headers, data_rows, trailers, line_ending, encoding='utf-8', 
                       update_trailer=False, trailer_config=None, delimiter=','):
    """
    Assembles text-based headers, generated data rows, and trailers.
    Optionally updates the trailer row count indicator.
    """
    if update_trailer and len(trailers) > 0 and trailer_config:
        # We update the first trailer row by default
        trailer_row = trailers[0]
        count_str = str(len(data_rows))
        
        pos_type = trailer_config.get("position_type", "fixed_width")
        
        if pos_type == "fixed_width":
            start_idx = int(trailer_config["start"]) - 1  # 1-based to 0-based
            length = int(trailer_config["length"])
            trailers[0] = splice_fixed(trailer_row, count_str, start_idx, length)
        else:
            col_index = int(trailer_config["column_index"]) - 1  # 1-based to 0-based
            trailers[0] = splice_csv(trailer_row, count_str, col_index, delimiter)
            
    # Combine everything
    full_content = "".join(headers) + "".join(data_rows) + "".join(trailers)
    return full_content.encode(encoding, errors='replace')

def assemble_xlsx_file(workbook, header_count, generated_data_rows, trailers):
    """
    Modifies the openpyxl workbook sheet by replacing data rows with generated scenarios.
    Preserves styles of other rows.
    """
    sheet = workbook.active
    
    # 1. Clear all rows starting from data rows
    sheet.delete_rows(header_count + 1, sheet.max_row)
    
    # 2. Write generated rows
    for r_idx, row_vals in enumerate(generated_data_rows):
        for c_idx, val in enumerate(row_vals):
            sheet.cell(row=header_count + 1 + r_idx, column=c_idx + 1, value=val)
            
    # 3. Write trailers
    for t_idx, row_vals in enumerate(trailers):
        for c_idx, val in enumerate(row_vals):
            sheet.cell(row=header_count + 1 + len(generated_data_rows) + t_idx, column=c_idx + 1, value=val)
            
    # Save workbook to bytes
    out = io.BytesIO()
    workbook.save(out)
    return out.getvalue()
