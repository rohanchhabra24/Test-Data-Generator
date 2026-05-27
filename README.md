# 💳 PAN Test Data Generator

A modern, high-fidelity developer and compliance QA utility designed to generate extensive test documents by replicating a template row and splicing **24 specific PAN (Permanent Account Number) scenarios** (valid formats, spaces, boundary cases, special characters, mixed casing, null values, and unicode). 

The tool supports CSV, Fixed-width TXT, TRN, and Excel XLSX files. It relies on standard Python libraries (`csv`, `openpyxl`) and raw string operations to guarantee that spacing, quoting, cell styles, and custom text encodings are perfectly preserved.

---

## 🚀 Key Features

* **Dynamic Multi-Field Configuration**: Configure multiple independent PAN fields with unique locations (Column Index, Column Header Name, or Fixed-width position) and modes (Tokenization or Detokenization).
* **Right-to-Left Fixed-Width Splicing**: Splicing order sorts positions descending internally. This prevents index shifting, preserving column layouts in TXT/TRN files.
* **Safe Delimited Splicing**: CSV parsing utilizes Python's built-in `csv` module to handle double-quoted text containing commas safely.
* **Direct XLSX Sheet Modification**: Updates rows in Excel sheets without third-party frameworks like Pandas, preserving cell formats, borders, fonts, and sheets.
* **Trailer Metadata Row-Count Synchronization**: Scans and updates row count digits in fixed-width or CSV trailer lines automatically.
* **Comprehensive Test Coverage**: Hardcoded datasets (`PAN1` and `PAN2`) with 24 distinct scenarios (e.g. leading/trailing spaces, ASCII/Unicode bounds, lowercase, truncated/overflow lengths, tab suffixes, etc.).

---

## 🛠️ Project Structure

```
Test Data Generator/
├── app.py                      # Main Streamlit UI and session state coordinator
├── constants.py                # 24 hardcoded scenarios for PAN1 and PAN2
├── requirements.txt            # Project dependencies (streamlit, openpyxl)
├── README.md                   # Repository documentation
└── engine/                     # File splicing core package
    ├── __init__.py
    ├── file_reader.py          # Handles line endings, encoding, and sheet splits
    ├── splicer.py              # Performs low-level fixed-width and CSV string editing
    └── writer.py               # Assembles headers, data, trailers, and updates counts
```

---

## 🏃 Getting Started

### 1. Prerequisites
Ensure you have Python 3.9 or higher installed.

### 2. Installation
Clone the repository, navigate to the folder, and install dependencies:
```bash
pip install -r requirements.txt
```

### 3. Running the App
Start the Streamlit application:
```bash
streamlit run app.py
```
This will launch the application and open it in your default web browser (typically at `http://localhost:8501`).

---

## 📖 How to Use

1. **Step 1: Upload File**: Upload a sample CSV, Fixed-width TXT, TRN, or Excel XLSX template.
2. **Step 2: File Structure**: Select the parsing configuration (Encoding, Delimiter, Headers/Trailers lines counts).
3. **Step 3: Choose Template**: Select which line number in the preview represents the base template row you wish to replicate 24 times.
4. **Step 4: PAN Fields**: Click `[+ Add PAN Field]` to configure one or more targets, selecting their dataset (PAN1 vs PAN2), mode, and coordinate parameters.
5. **Step 5: Scenario Checklist**: Review or filter the 24 scenarios you want to run.
6. **Step 6: Generate & Download**: Click "Generate Test Data", inspect the 5-row preview, and download the finished file!
