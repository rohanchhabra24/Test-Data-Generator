# app.py
import os
import io
import csv
import streamlit as st
import openpyxl

from constants import SCENARIOS_PAN1, SCENARIOS_PAN2, SCENARIO_MAP
from engine.file_reader import read_text_file, read_xlsx_file
from engine.splicer import find_column_index_by_header
from engine.writer import (
    generate_text_data_rows, 
    generate_xlsx_data_rows, 
    assemble_text_file, 
    assemble_xlsx_file
)

# Premium Page Configuration - Clean Light Design
st.set_page_config(
    page_title="PAN Test Data Generator",
    page_icon="💳",
    layout="wide"
)

# Custom Minimalist & High-Contrast Light Theme CSS
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'Outfit', sans-serif;
}

.stApp {
    background-color: #f8fafc;
    color: #0f172a;
}

.header-container {
    text-align: center;
    margin-bottom: 2rem;
    padding-bottom: 1rem;
    border-bottom: 1px solid #e2e8f0;
}

.main-title {
    color: #1e293b;
    font-weight: 700;
    font-size: 2.5rem;
    margin-bottom: 0.3rem;
}

.subtitle {
    color: #475569;
    font-size: 1.1rem;
}

.section-card {
    background-color: #ffffff;
    border-radius: 8px;
    padding: 24px;
    border: 1px solid #e2e8f0;
    box-shadow: 0 1px 3px 0 rgba(0, 0, 0, 0.05);
    margin-bottom: 24px;
}

.section-title {
    font-size: 1.25rem;
    font-weight: 600;
    color: #1e293b;
    margin-bottom: 1rem;
    padding-bottom: 0.5rem;
    border-bottom: 1px solid #f1f5f9;
}

/* Custom buttons */
div.stButton > button {
    background-color: #2563eb !important;
    color: #ffffff !important;
    font-weight: 600 !important;
    border: none !important;
    border-radius: 6px !important;
    padding: 8px 20px !important;
    transition: all 0.15s ease-in-out !important;
    width: 100%;
}

div.stButton > button:hover {
    background-color: #1d4ed8 !important;
    transform: translateY(-1px);
}

div.stDownloadButton > button {
    background-color: #16a34a !important;
    color: #ffffff !important;
    font-weight: 600 !important;
    border: none !important;
    border-radius: 6px !important;
    padding: 8px 20px !important;
    transition: all 0.15s ease-in-out !important;
    width: 100%;
}

div.stDownloadButton > button:hover {
    background-color: #15803d !important;
    transform: translateY(-1px);
}

/* Sidebar override if rendered (we don't render it, but for safety) */
section[data-testid="stSidebar"] {
    display: none;
}
</style>
""", unsafe_allow_html=True)

# ----------------- MAIN TITLE -----------------
st.markdown("""
<div class="header-container">
    <div class="main-title">💳 PAN Test Data Generator</div>
    <div class="subtitle">Compliance QA data generator for CSV, Pipe, Fixed-width, and XLSX records.</div>
</div>
""", unsafe_allow_html=True)

# Initialize Session States
if "pan_fields" not in st.session_state:
    st.session_state["pan_fields"] = [
        {
            "field_id": "PAN1",
            "scenario_dataset": "PAN1",
            "mode": "Tokenization",
            "location_type": "Column Index",
            "column_index": 1,
            "column_header": "",
            "start": 1,
            "length": 10
        }
    ]

# Helper to add field definition
def add_pan_field():
    new_idx = len(st.session_state["pan_fields"]) + 1
    st.session_state["pan_fields"].append({
        "field_id": f"PAN{new_idx}",
        "scenario_dataset": "PAN1" if new_idx % 2 != 0 else "PAN2",
        "mode": "Tokenization",
        "location_type": "Column Index",
        "column_index": 1,
        "column_header": "",
        "start": 1,
        "length": 10
    })

# Helper to remove field definition
def remove_pan_field(idx):
    if len(st.session_state["pan_fields"]) > 1:
        st.session_state["pan_fields"].pop(idx)
    else:
        st.warning("You must maintain at least one PAN field configuration.")

# ----------------- UPLOAD FILE -----------------
st.markdown('<div class="section-card"><div class="section-title">Upload Template File</div>', unsafe_allow_html=True)
uploaded_file = st.file_uploader("Upload your template record document", type=["csv", "txt", "trn", "xlsx"])
st.markdown('</div>', unsafe_allow_html=True)

if uploaded_file is not None:
    file_bytes = uploaded_file.read()
    filename = uploaded_file.name
    file_ext = os.path.splitext(filename)[1].lower()
    
    # ----------------- FILE CONFIGURATION -----------------
    st.markdown('<div class="section-card"><div class="section-title">File Configuration</div>', unsafe_allow_html=True)
    
    c1, c2, c3 = st.columns(3)
    with c1:
        default_type_idx = 0
        if file_ext == ".csv":
            default_type_idx = 0
        elif file_ext in (".txt", ".trn"):
            # Default to delimited for txt if possible, but let them pick
            default_type_idx = 0
        elif file_ext == ".xlsx":
            default_type_idx = 2
            
        file_type = st.radio(
            "File Structure Type", 
            ["Delimited Text (CSV, Pipe, Tab, etc.)", "Fixed-width Text (TXT, TRN, etc.)", "Excel Spreadsheet (XLSX)"], 
            index=default_type_idx
        )
        
    with c2:
        encoding = st.selectbox(
            "File Encoding", 
            ["UTF-8", "UTF-16", "ASCII", "Latin-1"], 
            index=0,
            disabled=(file_type == "Excel Spreadsheet (XLSX)")
        )
        
    with c3:
        # Delimiter input is enabled whenever Delimited Text is selected
        is_delimited = (file_type == "Delimited Text (CSV, Pipe, Tab, etc.)")
        delimiter = st.text_input(
            "Column Delimiter", 
            value="|", 
            max_chars=2, 
            disabled=not is_delimited,
            help="E.g., comma (,) or pipe (|) or tab (\\t) for delimited files."
        )
        if delimiter == "\\t":
            delimiter = "\t"

    c4, c5, c6 = st.columns(3)
    with c4:
        header_rows = st.number_input(
            "Number of Header Rows (Kept As-Is)", 
            min_value=0, 
            value=0, 
            step=1
        )
    with c5:
        trailer_rows = st.number_input(
            "Number of Trailer Rows (Kept As-Is)", 
            min_value=0, 
            value=0, 
            step=1
        )
    with c6:
        has_trailer_count = st.checkbox(
            "Trailer contains a row count field?", 
            value=False,
            disabled=(trailer_rows == 0 or file_type == "Excel Spreadsheet (XLSX)")
        )

    # If trailer row count checked, ask details
    trailer_config = {}
    if has_trailer_count:
        st.markdown("##### **Trailer Count Field Settings**")
        tc1, tc2 = st.columns(2)
        if file_type == "Fixed-width Text (TXT, TRN, etc.)":
            with tc1:
                trailer_config["start"] = st.number_input("Start Position in Trailer Line (1-based index)", min_value=1, value=1, key="tr_start")
            with tc2:
                trailer_config["length"] = st.number_input("Field Length in Trailer Line", min_value=1, value=2, key="tr_length")
            trailer_config["position_type"] = "fixed_width"
        else: # Delimited
            with tc1:
                trailer_config["column_index"] = st.number_input("Trailer Column Index (1-based index)", min_value=1, value=1, key="tr_col")
            trailer_config["position_type"] = "column"
            
    st.markdown('</div>', unsafe_allow_html=True)

    # ----------------- PARSE FILE -----------------
    try:
        if file_type == "Excel Spreadsheet (XLSX)":
            parsed_data = read_xlsx_file(file_bytes, header_count=header_rows, trailer_count=trailer_rows)
            headers = parsed_data["headers"]
            data_rows = parsed_data["data"]
            trailers = parsed_data["trailers"]
            wb = parsed_data["workbook"]
            line_ending = "\n"
        else:
            parsed_data = read_text_file(
                file_bytes, 
                encoding=encoding.lower(), 
                header_count=header_rows, 
                trailer_count=trailer_rows
            )
            headers = parsed_data["headers"]
            data_rows = parsed_data["data"]
            trailers = parsed_data["trailers"]
            line_ending = parsed_data["line_ending"]
            wb = None

        total_lines = parsed_data["total_count"]
    except Exception as e:
        st.error(f"Error parsing file: {e}")
        st.stop()

    # ----------------- FILE PREVIEW & TEMPLATE -----------------
    st.markdown('<div class="section-card"><div class="section-title">File Preview</div>', unsafe_allow_html=True)
    
    st.write(f"Total rows: **{total_lines}** | Header rows: **{len(headers)}** | Data rows: **{len(data_rows)}** | Trailer rows: **{len(trailers)}**")
    
    if len(data_rows) == 0:
        st.error("No data rows found. Check your header/trailer settings.")
        st.stop()
        
    # Render preview
    preview_rows = []
    if file_type == "Excel Spreadsheet (XLSX)":
        all_rows = headers + data_rows + trailers
        for idx, row in enumerate(all_rows[:20]):
            preview_rows.append({"Row #": idx + 1, "Content (Cells list)": str(row)})
    elif file_type == "Delimited Text (CSV, Pipe, Tab, etc.)":
        all_rows = headers + data_rows + trailers
        for idx, row in enumerate(all_rows[:20]):
            row_core = row[:-2] if row.endswith('\r\n') else (row[:-1] if row.endswith('\n') else row)
            f_io = io.StringIO(row_core)
            rdr = csv.reader(f_io, delimiter=delimiter)
            try:
                cells = next(rdr)
            except StopIteration:
                cells = []
            preview_rows.append({"Row #": idx + 1, "Cells": cells})
    else: # Fixed width Text
        all_rows = headers + data_rows + trailers
        for idx, row in enumerate(all_rows[:20]):
            row_core = row[:-2] if row.endswith('\r\n') else (row[:-1] if row.endswith('\n') else row)
            preview_rows.append({"Row #": idx + 1, "Content (Raw string)": row_core})
            
    st.dataframe(preview_rows, use_container_width=True)

    # Template Row Picker
    default_template_row = header_rows + 1
    if default_template_row > total_lines:
        default_template_row = 1
        
    template_row_num = st.number_input(
        "Which row is your template data row? (1-based row number)",
        min_value=1,
        max_value=total_lines,
        value=default_template_row
    )
    
    # Map back to 0-based data rows index
    data_idx = template_row_num - 1 - header_rows
    if data_idx < 0 or data_idx >= len(data_rows):
        st.warning(f"Note: Row {template_row_num} falls into the Header/Trailer area. Choose a row in the Data area (Rows {header_rows + 1} to {total_lines - trailer_rows}).")
        data_idx = max(0, min(data_idx, len(data_rows) - 1))
        
    chosen_template_data = data_rows[data_idx]
    st.info(f"Row {template_row_num} successfully selected as template.")
    
    st.markdown('</div>', unsafe_allow_html=True)

    # ----------------- PAN FIELDS SPECIFICATIONS -----------------
    st.markdown('<div class="section-card"><div class="section-title">Template Row & PAN Field Settings</div>', unsafe_allow_html=True)
    
    if st.button("➕ Add PAN Field"):
        add_pan_field()
        st.rerun()
        
    # Render configured fields
    for idx, field in enumerate(st.session_state["pan_fields"]):
        st.markdown(f"---")
        c_title, c_del = st.columns([6, 1])
        with c_title:
            st.markdown(f"**PAN Field Configuration #{idx+1}**")
        with c_del:
            if st.button("🗑️ Remove", key=f"btn_remove_{idx}"):
                remove_pan_field(idx)
                st.rerun()
                
        f1, f2, f3 = st.columns(3)
        with f1:
            field["field_id"] = st.text_input(
                "Field Unique ID", 
                value=field.get("field_id", f"PAN{idx+1}"), 
                key=f"field_id_{idx}"
            )
        with f2:
            dataset_options = ["PAN1", "PAN2"]
            cur_ds = field.get("scenario_dataset", "PAN1")
            ds_idx = dataset_options.index(cur_ds) if cur_ds in dataset_options else 0
            field["scenario_dataset"] = st.selectbox(
                "Scenario Dataset Set", 
                dataset_options, 
                index=ds_idx, 
                key=f"ds_{idx}"
            )
        with f3:
            cur_mode = field.get("mode", "Tokenization")
            mode_idx = 0 if cur_mode == "Tokenization" else 1
            field["mode"] = st.radio(
                "Splicing Mode", 
                ["Tokenization", "Detokenization"], 
                index=mode_idx, 
                key=f"mode_{idx}",
                horizontal=True
            )
            
        f4, f5 = st.columns([1, 2])
        with f4:
            # Enable location options depending on parsing file type
            if file_type == "Fixed-width Text (TXT, TRN, etc.)":
                location_opts = ["Fixed-width Position"]
            elif file_type == "Excel Spreadsheet (XLSX)":
                location_opts = ["Column Index", "Column Header Name"]
            else: # Delimited
                location_opts = ["Column Index", "Column Header Name", "Fixed-width Position"]
                
            cur_loc = field.get("location_type", "Column Index")
            if cur_loc not in location_opts:
                cur_loc = location_opts[0]
            loc_idx = location_opts.index(cur_loc)
            
            field["location_type"] = st.radio(
                "PAN Location Type", 
                location_opts, 
                index=loc_idx, 
                key=f"loc_{idx}"
            )
            
        with f5:
            if field["location_type"] == "Column Index":
                field["column_index"] = st.number_input(
                    "Column Index (1-based column number)", 
                    min_value=1, 
                    value=int(field.get("column_index", 1)), 
                    key=f"col_index_{idx}",
                    help="E.g., type the column number here. Column 1 is first column."
                )
            elif field["location_type"] == "Column Header Name":
                field["column_header"] = st.text_input(
                    "Column Header Name (exact match)", 
                    value=field.get("column_header", ""), 
                    key=f"col_header_{idx}"
                )
            else: # Fixed-width Position
                fw1, fw2 = st.columns(2)
                with fw1:
                    field["start"] = st.number_input(
                        "Start Position (1-based char)", 
                        min_value=1, 
                        value=int(field.get("start", 1)), 
                        key=f"start_{idx}"
                    )
                with fw2:
                    field["length"] = st.number_input(
                        "Field Character Length", 
                        min_value=1, 
                        value=int(field.get("length", 10)), 
                        key=f"len_{idx}"
                    )
                    
    st.markdown('</div>', unsafe_allow_html=True)

    # ----------------- SCENARIO CHECKLIST -----------------
    st.markdown('<div class="section-card"><div class="section-title">Scenario Configuration</div>', unsafe_allow_html=True)
    
    st.write("Review or filter the 24 scenarios to generate:")
    select_all = st.checkbox("Select / Deselect All Scenarios", value=True)
    
    c_scen_1, c_scen_2, c_scen_3 = st.columns(3)
    scenarios_to_run = []
    
    for i in range(24):
        col = c_scen_1 if i % 3 == 0 else (c_scen_2 if i % 3 == 1 else c_scen_3)
        scenario = SCENARIOS_PAN1[i]
        label = f"**{scenario['id']}**: {scenario['label']}"
        
        with col:
            is_selected = st.checkbox(label, value=select_all, key=f"scenario_cb_{i}")
            if is_selected:
                scenarios_to_run.append(i)
                
    st.markdown('</div>', unsafe_allow_html=True)

    # ----------------- GENERATION & DOWNLOAD -----------------
    st.markdown('<div class="section-card"><div class="section-title">Generate Records</div>', unsafe_allow_html=True)
    
    if st.button("🚀 Generate Test Data"):
        validation_passed = True
        resolved_pan_fields = []
        
        for idx, field in enumerate(st.session_state["pan_fields"]):
            field_copy = dict(field)
            
            if field_copy["location_type"] == "Column Header Name":
                hdr_name = field_copy["column_header"]
                if not hdr_name.strip():
                    st.error(f"Error in Field #{idx+1}: Column Header Name cannot be empty.")
                    validation_passed = False
                    continue
                    
                resolved_idx = -1
                
                if file_type == "Excel Spreadsheet (XLSX)":
                    if len(headers) > 0:
                        header_vals = headers[-1]
                        for col_idx, cell in enumerate(header_vals):
                            if cell and str(cell).strip().lower() == hdr_name.strip().lower():
                                resolved_idx = col_idx
                                break
                    else:
                        st.error(f"Error in Field #{idx+1}: XLSX requires header rows to match names.")
                        validation_passed = False
                        continue
                else: # Delimited text
                    if len(headers) > 0:
                        resolved_idx = find_column_index_by_header(headers[-1], hdr_name, delimiter=delimiter)
                    else:
                        resolved_idx = find_column_index_by_header(data_rows[0], hdr_name, delimiter=delimiter)
                        
                if resolved_idx == -1:
                    st.error(f"Error in Field #{idx+1}: Column header name '{hdr_name}' was not found in the file.")
                    validation_passed = False
                    continue
                else:
                    field_copy["column_index"] = resolved_idx + 1 # UI 1-based index
                    field_copy["location_type"] = "Column Index"
                    
            resolved_pan_fields.append(field_copy)
            
        if len(scenarios_to_run) == 0:
            st.error("Select at least one scenario to generate.")
            validation_passed = False
            
        if validation_passed:
            with st.spinner("Executing Splicer Engine..."):
                try:
                    # Dynamically map the selected scenarios mapping per field ID
                    scenario_lookup = {}
                    for field in resolved_pan_fields:
                        fid = field["field_id"]
                        dataset_set = field["scenario_dataset"]
                        scenario_lookup[fid] = SCENARIO_MAP[dataset_set]
                        
                    if file_type == "Excel Spreadsheet (XLSX)":
                        generated_data = generate_xlsx_data_rows(
                            chosen_template_data, 
                            scenarios_to_run, 
                            resolved_pan_fields, 
                            scenario_lookup
                        )
                        output_bytes = assemble_xlsx_file(
                            wb, 
                            header_count=header_rows, 
                            generated_data_rows=generated_data, 
                            trailers=trailers
                        )
                        
                        # Generate preview to display
                        preview_df = []
                        for s_idx, row in enumerate(generated_data[:5]):
                            preview_df.append({"Scenario Row #": s_idx + 1, "Values": str(row)})
                    else:
                        # Text parsing
                        generated_data = generate_text_data_rows(
                            chosen_template_data, 
                            scenarios_to_run, 
                            resolved_pan_fields, 
                            scenario_lookup, 
                            delimiter=delimiter, 
                            file_type="CSV" if is_delimited else "Fixed-width TXT / TRN"
                        )
                        output_bytes = assemble_text_file(
                            headers, 
                            generated_data, 
                            trailers, 
                            line_ending, 
                            encoding=encoding.lower(),
                            update_trailer=has_trailer_count, 
                            trailer_config=trailer_config, 
                            delimiter=delimiter
                        )
                        
                        # Generate preview to display
                        preview_df = []
                        for s_idx, row in enumerate(generated_data[:5]):
                            row_clean = row.rstrip('\r\n')
                            preview_df.append({"Scenario Row #": s_idx + 1, "Line Content": row_clean})
                            
                    st.success(f"Successfully generated file containing {len(headers) + len(generated_data) + len(trailers)} lines/rows!")
                    st.markdown("##### **First 5 rows output preview:**")
                    st.dataframe(preview_df, use_container_width=True)
                    
                    name_base, name_ext = os.path.splitext(filename)
                    download_filename = f"{name_base}_test_scenarios{name_ext}"
                    
                    st.markdown("---")
                    st.download_button(
                        label="📥 Download Generated File",
                        data=output_bytes,
                        file_name=download_filename,
                        mime="application/octet-stream"
                    )
                except Exception as ex:
                    st.error(f"Splicer engine failure: {ex}")
                    st.exception(ex)
                    
    st.markdown('</div>', unsafe_allow_html=True)
else:
    st.info("👋 Please upload a template record document to begin.")
