# UBC Sleep Study – Automated Data Extraction Pipeline

An automated Python pipeline for extracting bibliographic metadata and structured table data from sleep research publications and exporting the results into Excel.

## Overview

This project aims to streamline the extraction of study characteristics, clinical measurements, and research findings from published sleep literature. It is being developed to support the systematic collection and organization of data across a large collection of research papers for the UBC Sleep Study.

The pipeline processes research PDFs, identifies and reconstructs tables, preserves extracted data in structured JSON files, and consolidates the results into an Excel workbook.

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

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/alykhan10/UBC-Sleep-Study-Automated-Data-Extraction-Pipeline.git
```

Navigate into the project directory:

```bash
cd UBC-Sleep-Study-Automated-Data-Extraction

