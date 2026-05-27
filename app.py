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

# Set page configuration for high-fidelity desktop experience
st.set_page_config(
    page_title="PAN Test Data Generator",
    page_icon="💳",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom High-Aesthetic Dark Theme CSS
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'Outfit', sans-serif;
}

.stApp {
    background: linear-gradient(135deg, #0f172a 0%, #1e1b4b 100%);
    color: #f1f5f9;
}

.main-title {
    background: linear-gradient(90deg, #38bdf8 0%, #818cf8 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    font-weight: 700;
    font-size: 2.8rem;
    margin-bottom: 0.2rem;
    text-align: center;
}

.subtitle {
    color: #94a3b8;
    font-size: 1.1rem;
    text-align: center;
    margin-bottom: 2rem;
}

.step-card {
    background: rgba(255, 255, 255, 0.03);
    border-radius: 12px;
    padding: 20px;
    border: 1px solid rgba(255, 255, 255, 0.08);
    box-shadow: 0 4px 20px 0 rgba(0, 0, 0, 0.25);
    margin-bottom: 20px;
    transition: all 0.3s ease-in-out;
}

.step-card:hover {
    border-color: rgba(99, 102, 241, 0.3);
    box-shadow: 0 6px 25px 0 rgba(99, 102, 241, 0.1);
}

.step-num {
    background: linear-gradient(135deg, #6366f1 0%, #4f46e5 100%);
    color: white;
    font-weight: 700;
    border-radius: 50%;
    width: 28px;
    height: 28px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    margin-right: 10px;
}

.step-header {
    font-size: 1.3rem;
    font-weight: 600;
    color: #f8fafc;
    margin-bottom: 15px;
    display: flex;
    align-items: center;
}

/* Sidebar Custom Styling */
section[data-testid="stSidebar"] {
    background-color: rgba(15, 23, 42, 0.8) !important;
    border-right: 1px solid rgba(255, 255, 255, 0.05);
}

div[data-testid="stExpander"] {
    background-color: rgba(255, 255, 255, 0.02) !important;
    border: 1px solid rgba(255, 255, 255, 0.05) !important;
    border-radius: 8px !important;
}

/* Accent Buttons */
div.stButton > button {
    background: linear-gradient(90deg, #38bdf8 0%, #6366f1 100%) !important;
    color: #ffffff !important;
    font-weight: 600 !important;
    border: none !important;
    border-radius: 8px !important;
    padding: 10px 24px !important;
    box-shadow: 0 4px 15px rgba(99, 102, 241, 0.2) !important;
    transition: all 0.2s ease-in-out !important;
    width: 100%;
}

div.stButton > button:hover {
    transform: translateY(-1px) !important;
    box-shadow: 0 6px 20px rgba(99, 102, 241, 0.4) !important;
}

div.stDownloadButton > button {
    background: linear-gradient(90deg, #10b981 0%, #059669 100%) !important;
    color: #ffffff !important;
    font-weight: 600 !important;
    border: none !important;
    border-radius: 8px !important;
    padding: 10px 24px !important;
    box-shadow: 0 4px 15px rgba(16, 185, 129, 0.2) !important;
    transition: all 0.2s ease-in-out !important;
    width: 100%;
}

div.stDownloadButton > button:hover {
    transform: translateY(-1px) !important;
    box-shadow: 0 6px 20px rgba(16, 185, 129, 0.4) !important;
}
</style>
""", unsafe_allow_html=True)

# ----------------- SIDEBAR CONTENT -----------------
with st.sidebar:
    st.image("https://img.icons8.com/nolan/96/bank-card-back_side.png", width=70)
    st.markdown("### **Developer Tool Console**")
    st.markdown("Use this utility to generate clean compliance mock data mimicking 24 standard high-fidelity validation cases.")
    
    st.markdown("---")
    st.markdown("### **System Status**")
    st.success("Splicer Engine: Active")
    st.info("Version: 1.1.0 (Multi-Field)")
    
    st.markdown("---")
    st.markdown("#### **Design Guidelines**")
    st.markdown("""
    - Splicing order: Right-to-Left (highest start position first) is strictly enforced for Fixed-width TXT/TRN files to protect index boundaries.
    - Quoted CSV fields are safely parsed using Python's standard `csv` reader/writer.
    - XLS/XLSX modification is direct and handles cell styles.
    """)

# ----------------- MAIN TITLE -----------------
st.markdown('<div class="main-title">💳 PAN Test Data Generator</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Generate clean files covering 24 validation cases by splicing scenario strings into one or more custom columns or positions.</div>', unsafe_allow_html=True)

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

# ----------------- STEP-BY-STEP WORKFLOW -----------------

# Step 1: Upload File
st.markdown('<div class="step-card"><div class="step-header"><span class="step-num">1</span>Step 1: Upload Template File</div>', unsafe_allow_html=True)
uploaded_file = st.file_uploader("Upload your template document (CSV, Fixed-width TXT, TRN, or Excel XLSX)", type=["csv", "txt", "trn", "xlsx"])
st.markdown('</div>', unsafe_allow_html=True)

if uploaded_file is not None:
    file_bytes = uploaded_file.read()
    filename = uploaded_file.name
    file_ext = os.path.splitext(filename)[1].lower()
    
    # Step 2: File Structure
    st.markdown('<div class="step-card"><div class="step-header"><span class="step-num">2</span>Step 2: File Structure Configurations</div>', unsafe_allow_html=True)
    
    c1, c2, c3 = st.columns(3)
    with c1:
        # Infer file type
        default_type_idx = 0
        if file_ext == ".csv":
            default_type_idx = 0
        elif file_ext in (".txt", ".trn"):
            default_type_idx = 1
        elif file_ext == ".xlsx":
            default_type_idx = 2
            
        file_type = st.radio(
            "File Structure Type", 
            ["CSV", "Fixed-width TXT / TRN", "XLSX"], 
            index=default_type_idx,
            help="Choose the parsing mode for the data."
        )
        
    with c2:
        encoding = st.selectbox(
            "File Encoding", 
            ["UTF-8", "UTF-16", "ASCII", "Latin-1"], 
            index=0,
            disabled=(file_type == "XLSX"),
            help="Only applicable to text based layouts."
        )
        
    with c3:
        delimiter = st.text_input(
            "Column Delimiter", 
            value=",", 
            max_chars=2, 
            disabled=(file_type != "CSV"),
            help="E.g., comma (,) or tab (\\t) for CSV structures."
        )
        # Handle tab code literally
        if delimiter == "\\t":
            delimiter = "\t"

    c4, c5, c6 = st.columns(3)
    with c4:
        header_rows = st.number_input(
            "Number of Header Rows (Kept As-Is)", 
            min_value=0, 
            value=0, 
            step=1,
            help="The number of header lines that should not be edited."
        )
    with c5:
        trailer_rows = st.number_input(
            "Number of Trailer Rows (Kept As-Is)", 
            min_value=0, 
            value=0, 
            step=1,
            help="The number of trailer lines at the end of the file."
        )
    with c6:
        # Checkbox for trailer count update
        has_trailer_count = st.checkbox(
            "Trailer contains a row count field?", 
            value=False,
            disabled=(trailer_rows == 0 or file_type == "XLSX"),
            help="Check if you want to update a row count integer inside the trailer to match the final number of rows generated."
        )

    # If trailer row count checked, ask details
    trailer_config = {}
    if has_trailer_count:
        st.markdown("##### **Trailer Count Field Specification**")
        tc1, tc2 = st.columns(2)
        if file_type == "Fixed-width TXT / TRN":
            with tc1:
                trailer_config["start"] = st.number_input("Start Position in Trailer Line (1-based char index)", min_value=1, value=1, key="tr_start")
            with tc2:
                trailer_config["length"] = st.number_input("Field Length in Trailer Line", min_value=1, value=2, key="tr_length")
            trailer_config["position_type"] = "fixed_width"
        else: # CSV
            with tc1:
                trailer_config["column_index"] = st.number_input("Trailer Column Index (1-based index)", min_value=1, value=1, key="tr_col")
            trailer_config["position_type"] = "column"
            
    st.markdown('</div>', unsafe_allow_html=True)

    # ----------------- PARSE FILE -----------------
    try:
        if file_type == "XLSX":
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

    # Step 3: Raw File Preview & Template Selection
    st.markdown('<div class="step-card"><div class="step-header"><span class="step-num">3</span>Step 3: Preview File & Select Template Row</div>', unsafe_allow_html=True)
    
    st.write(f"Parsed **{total_lines}** rows/lines in total. Header rows: **{len(headers)}**, Data rows: **{len(data_rows)}**, Trailer rows: **{len(trailers)}**.")
    
    if len(data_rows) == 0:
        st.error("No data rows found in this file with the current header/trailer counts. Please adjust your config.")
        st.stop()
        
    st.markdown("##### **First 20 lines preview of uploaded file:**")
    
    # Render premium preview depending on layout
    preview_rows = []
    if file_type == "XLSX":
        # Render XLSX rows
        all_rows = headers + data_rows + trailers
        for idx, row in enumerate(all_rows[:20]):
            preview_rows.append({"Row #": idx + 1, "Content (Cell values list)": str(row)})
    elif file_type == "CSV":
        # Parse CSV strings into nice lists for columns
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
    else: # Fixed width TXT / TRN
        all_rows = headers + data_rows + trailers
        for idx, row in enumerate(all_rows[:20]):
            row_core = row[:-2] if row.endswith('\r\n') else (row[:-1] if row.endswith('\n') else row)
            preview_rows.append({"Row #": idx + 1, "Content (Raw string)": row_core})
            
    st.dataframe(preview_rows, use_container_width=True)

    # Template Row Picker
    default_template_row = header_rows + 1
    # Check bounds
    if default_template_row > total_lines:
        default_template_row = 1
        
    template_row_num = st.number_input(
        "Which row is your template data row? (1-based file row number)",
        min_value=1,
        max_value=total_lines,
        value=default_template_row,
        help="Select the exact row in the preview table that contains the template record you wish to replicate."
    )
    
    # Calculate index in data_rows
    # template_row_num corresponds to file 1-based index.
    # Data rows start at index header_rows.
    # Therefore, 0-based index in data_rows is (template_row_num - 1 - header_rows).
    data_idx = template_row_num - 1 - header_rows
    
    if data_idx < 0 or data_idx >= len(data_rows):
        st.warning(f"Note: Row {template_row_num} falls into the configured Header or Trailer area. We recommend choosing a row in the Data area (Rows {header_rows + 1} to {total_lines - trailer_rows}).")
        # Find closest fallback
        data_idx = max(0, min(data_idx, len(data_rows) - 1))
        
    chosen_template_data = data_rows[data_idx]
    st.info(f"Selected Row {template_row_num} as the template row successfully.")
    
    st.markdown('</div>', unsafe_allow_html=True)

    # Step 4: PAN Fields Configuration
    st.markdown('<div class="step-card"><div class="step-header"><span class="step-num">4</span>Step 4: PAN Fields Specifications</div>', unsafe_allow_html=True)
    
    st.markdown("Define one or more PAN field locations where the scenario values should be spliced. Each field maintains its own independent configuration and tokenization/detokenization modes.")
    
    # Add PAN Field button
    if st.button("➕ Add PAN Field"):
        add_pan_field()
        st.rerun()
        
    # Render fields
    for idx, field in enumerate(st.session_state["pan_fields"]):
        st.markdown(f"---")
        c_title, c_del = st.columns([6, 1])
        with c_title:
            st.markdown(f"##### **PAN Field Configuration #{idx+1}**")
        with c_del:
            if st.button("🗑️ Remove", key=f"btn_remove_{idx}"):
                remove_pan_field(idx)
                st.rerun()
                
        f1, f2, f3 = st.columns(3)
        with f1:
            field["field_id"] = st.text_input(
                "Field Unique ID", 
                value=field.get("field_id", f"PAN{idx+1}"), 
                key=f"field_id_{idx}",
                help="A unique name mapping to a constant scenario set (e.g. PAN1, PAN2)."
            )
        with f2:
            dataset_options = ["PAN1", "PAN2"]
            cur_ds = field.get("scenario_dataset", "PAN1")
            ds_idx = dataset_options.index(cur_ds) if cur_ds in dataset_options else 0
            field["scenario_dataset"] = st.selectbox(
                "Scenario Dataset Set", 
                dataset_options, 
                index=ds_idx, 
                key=f"ds_{idx}",
                help="Set 1 (Base: ABCDE1234F) or Set 2 (Base: PQRST5678L)."
            )
        with f3:
            cur_mode = field.get("mode", "Tokenization")
            mode_idx = 0 if cur_mode == "Tokenization" else 1
            field["mode"] = st.radio(
                "Splicing Mode", 
                ["Tokenization", "Detokenization"], 
                index=mode_idx, 
                key=f"mode_{idx}",
                horizontal=True,
                help="Mode defines which column of the 24 scenarios is chosen (Token vs Detoken)."
            )
            
        f4, f5 = st.columns([1, 2])
        with f4:
            # Enforce column or fixed-width depending on file type
            if file_type == "Fixed-width TXT / TRN":
                location_opts = ["Fixed-width Position"]
            elif file_type == "XLSX":
                location_opts = ["Column Index", "Column Header Name"]
            else: # CSV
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
                    "Column Index (1-based index)", 
                    min_value=1, 
                    value=int(field.get("column_index", 1)), 
                    key=f"col_index_{idx}",
                    help="First column is index 1."
                )
            elif field["location_type"] == "Column Header Name":
                field["column_header"] = st.text_input(
                    "Column Header Name", 
                    value=field.get("column_header", ""), 
                    key=f"col_header_{idx}",
                    help="Specify the exact column header name (e.g. CardNumber)."
                )
            else: # Fixed-width Position
                fw1, fw2 = st.columns(2)
                with fw1:
                    field["start"] = st.number_input(
                        "Start Position (1-based character position)", 
                        min_value=1, 
                        value=int(field.get("start", 1)), 
                        key=f"start_{idx}",
                        help="Start character position in the row (1-based)."
                    )
                with fw2:
                    field["length"] = st.number_input(
                        "Field Character Length", 
                        min_value=1, 
                        value=int(field.get("length", 10)), 
                        key=f"len_{idx}",
                        help="Exact length of character column (e.g. 10)."
                    )
                    
    st.markdown('</div>', unsafe_allow_html=True)

    # Step 5: Scenario Checklist
    st.markdown('<div class="step-card"><div class="step-header"><span class="step-num">5</span>Step 5: Scenario Selection & Preview</div>', unsafe_allow_html=True)
    
    st.markdown("All 24 test scenarios are listed below. Uncheck any scenarios to skip their generation.")
    
    # We display them inside an expander or columns to save space
    select_all = st.checkbox("Select / Deselect All", value=True)
    
    # To render 24 checkboxes in columns
    c_scen_1, c_scen_2, c_scen_3 = st.columns(3)
    scenarios_to_run = []
    
    for i in range(24):
        col = c_scen_1 if i % 3 == 0 else (c_scen_2 if i % 3 == 1 else c_scen_3)
        scenario = SCENARIOS_PAN1[i]
        
        # Determine labels depending on selected datasets
        label = f"**{scenario['id']}**: {scenario['label']}"
        
        with col:
            is_selected = st.checkbox(label, value=select_all, key=f"scenario_cb_{i}")
            if is_selected:
                scenarios_to_run.append(i)
                
    st.markdown('</div>', unsafe_allow_html=True)

    # Step 6: Generate & Download
    st.markdown('<div class="step-card"><div class="step-header"><span class="step-num">6</span>Step 6: Generate compliance records</div>', unsafe_allow_html=True)
    
    if st.button("🚀 Generate Test Data"):
        # Perform dynamic validation checks
        validation_passed = True
        
        # Make a copy of pan_fields list to work with
        resolved_pan_fields = []
        
        for idx, field in enumerate(st.session_state["pan_fields"]):
            field_copy = dict(field)
            
            # Resolve Column Header names if selected
            if field_copy["location_type"] == "Column Header Name":
                hdr_name = field_copy["column_header"]
                if not hdr_name.strip():
                    st.error(f"Error in Field #{idx+1}: Column Header Name cannot be empty.")
                    validation_passed = False
                    continue
                    
                resolved_idx = -1
                
                # Check headers to resolve column name
                if file_type == "XLSX":
                    # xlsx header row
                    if len(headers) > 0:
                        header_vals = headers[-1] # take last header row
                        for col_idx, cell in enumerate(header_vals):
                            if cell and str(cell).strip().lower() == hdr_name.strip().lower():
                                resolved_idx = col_idx
                                break
                    else:
                        st.error(f"Error in Field #{idx+1}: XLSX requires at least 1 header row to resolve column headers by name.")
                        validation_passed = False
                        continue
                else: # CSV
                    if len(headers) > 0:
                        resolved_idx = find_column_index_by_header(headers[-1], hdr_name, delimiter=delimiter)
                    else:
                        # Fallback to the first data line if no headers configured
                        resolved_idx = find_column_index_by_header(data_rows[0], hdr_name, delimiter=delimiter)
                        
                if resolved_idx == -1:
                    st.error(f"Error in Field #{idx+1}: Column header name '{hdr_name}' was not found in the file.")
                    validation_passed = False
                    continue
                else:
                    field_copy["column_index"] = resolved_idx + 1 # translate to 1-based index
                    field_copy["location_type"] = "column" # treat as normal column
                    
            resolved_pan_fields.append(field_copy)
            
        if len(scenarios_to_run) == 0:
            st.error("You must select at least one scenario to generate.")
            validation_passed = False
            
        if validation_passed:
            with st.spinner("Executing Splicer Engine..."):
                try:
                    # Dynamically map the selected scenarios mapping per field ID
                    # SCENARIO_MAP maps 'PAN1' -> SCENARIOS_PAN1, etc.
                    scenario_lookup = {}
                    for field in resolved_pan_fields:
                        fid = field["field_id"]
                        dataset_set = field["scenario_dataset"]
                        scenario_lookup[fid] = SCENARIO_MAP[dataset_set]
                        
                    if file_type == "XLSX":
                        # Generate XLSX rows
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
                        # Generate Text rows
                        generated_data = generate_text_data_rows(
                            chosen_template_data, 
                            scenarios_to_run, 
                            resolved_pan_fields, 
                            scenario_lookup, 
                            delimiter=delimiter, 
                            file_type=file_type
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
                            
                    st.success(f"Successfully generated test file containing {len(headers) + len(generated_data) + len(trailers)} lines/rows!")
                    
                    st.markdown("##### **First 5 rows output preview:**")
                    st.dataframe(preview_df, use_container_width=True)
                    
                    # Create custom download name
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
    st.info("👋 Please upload a template file above to begin the Step-by-Step workflow.")
