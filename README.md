# UBC Sleep Study – Automated Data Extraction Pipeline

An automated Python pipeline for extracting bibliographic metadata and structured table data from sleep research publications and exporting the results into Excel.

## Overview

This project aims to streamline the extraction of study characteristics, clinical measurements, and research findings from published sleep literature. It is being developed to support the systematic collection and organization of data across a large collection of research papers for the UBC Sleep Study.

The pipeline processes research PDFs, identifies and reconstructs tables, preserves extracted data in structured JSON files, and consolidates the results into an Excel workbook.

The initial development and testing phase uses individual research papers to evaluate extraction accuracy before scaling the workflow to a larger literature collection.

## Key Features

- **PDF processing:** Processes research papers stored in a designated input directory.
- **Metadata extraction:** Retrieves available bibliographic information, including paper title, authors, publication year, DOI, and page count.
- **Automated table detection:** Uses Docling's table-structure recognition to identify tables within research PDFs.
- **Table reconstruction:** Uses PDF word coordinates and detected table boundaries to reconstruct rows and columns while reducing the inclusion of surrounding body text.
- **Continuation handling:** Identifies and combines tables that continue across multiple pages.
- **Structured JSON output:** Saves extracted metadata and table contents as individual JSON files for each paper.
- **Excel generation:** Consolidates extracted information into a formatted workbook with a paper index and individual worksheets for each publication.
- **Extraction caching:** Reuses previously generated JSON files to avoid unnecessarily processing papers again.

## Pipeline Architecture

The pipeline follows a modular workflow:

```text
Research PDFs
     |
     v
PDF Input Directory
     |
     v
Metadata Extraction
(PyMuPDF)
     |
     v
Table Detection
(Docling)
     |
     v
Table Reconstruction
(PyMuPDF + PDF Coordinates)
     |
     v
Structured JSON Output
     |
     v
Excel Generation
(openpyxl)
     |
     v
Consolidated Excel Workbook
```

### Processing Modules

| Module | Responsibility |
|---|---|
| `main.py` | Coordinates PDF processing, JSON generation, caching, and Excel export. |
| `extraction/metadata_extractor.py` | Extracts bibliographic metadata from PDF properties and first-page text. |
| `extraction/table_extractor.py` | Detects tables, reconstructs table structures, and captures captions, page numbers, headers, and rows. |
| `schemas/excel_exporter.py` | Consolidates extracted JSON files and generates the formatted Excel workbook. |

## Repository Structure

```text
UBC-Sleep-Study-Automated-Data-Extraction-Pipeline/
│
├── data/
│   ├── input/                 # Research PDFs to be processed
│   └── output/
│       └── extracted_tables/  # Individual JSON extraction files
│
├── extraction/
│   ├── metadata_extractor.py  # Bibliographic metadata extraction
│   └── table_extractor.py     # Table detection and reconstruction
│
├── schemas/
│   └── excel_exporter.py      # Excel workbook generation
│
├── logs/                      # Extraction logs
│
├── main.py                    # Pipeline entry point
├── requirements.txt           # Python dependencies
└── README.md
```
## Technologies

| Technology | Purpose |
|---|---|
| Python | Core programming language and pipeline orchestration |
| Docling | PDF document parsing and table-structure recognition |
| PyMuPDF | PDF metadata extraction and coordinate-based text reconstruction |
| Pandas | Tabular data manipulation |
| openpyxl | Excel workbook creation and formatting |
| Pydantic | Data validation dependency |

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/alykhan10/UBC-Sleep-Study-Automated-Data-Extraction-Pipeline.git
```

Navigate into the project directory:

```bash
cd UBC-Sleep-Study-Automated-Data-Extraction-Pipeline
```

### 2. Create a virtual environment

```bash
python -m venv .venv
```

Activate the environment:

**Windows:**
```bash
.venv\Scripts\activate
```

**macOS / Linux:**
```bash
source .venv/bin/activate
```

### 3. Install dependencies

```bash
python -m pip install -r requirements.txt
```

## Implementation

### 1. Add research papers

Place the PDF files you want to process in:

```text
data/input/
```

The pipeline automatically discovers PDF files in this directory.

### 2. Run the pipeline

From the repository root, execute:

```bash
python main.py
```

For each PDF, the pipeline:

1. Extracts available bibliographic metadata.
2. Detects and reconstructs tables.
3. Saves the extracted information as a JSON file.
4. Collects the JSON outputs for Excel generation.
5. Exports the results into a consolidated workbook.

### 3. Access the outputs

Generated files are saved under:

```text
data/output/
│
├── extracted_tables/
│   ├── Paper_1.json
│   ├── Paper_2.json
│   └── ...
│
└── SleepStudies_Extracted.xlsx
```

The Excel workbook contains:

- **Index:** A summary of processed publications, including bibliographic information and links to their corresponding worksheets.
- **Individual paper worksheets:** Metadata and extracted table contents for each publication, organized into separate sections.

### 4. Reprocess previously extracted papers

The pipeline caches existing JSON extractions and reuses them by default.

To force a paper to be processed again, change the following setting at the bottom of `main.py`:

```python
run_pipeline(force_reprocess=False)
```

to:

```python
run_pipeline(force_reprocess=True)
```

This bypasses the existing JSON cache and regenerates the extraction outputs.
