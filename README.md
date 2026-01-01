# Doc Toolkit

**Doc Toolkit** is a powerful document manipulation suite built with Python and Streamlit. It offers tools for PDF merging, format conversion, and compression.

![Python](https://img.shields.io/badge/Python-3.8%2B-blue)
![Streamlit](https://img.shields.io/badge/Streamlit-App-FF4B4B)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Linux%20(Cloud)-lightgrey)

## Features

-   **PDF Merger**: Combine multiple PDF files into one seamless document.
-   **Document Converter**:
    -   **PDF to Word**: Extract content to editable `.docx`.
    -   **PDF to Excel**: Intelligent table extraction to `.xlsx`.
    -   **Word/Excel to PDF** (Windows Only): High-fidelity conversion using Microsoft Office.
-   **PDF Compressor**: Optimize file size with three intensity levels (Normal, Medium, Extra).

## Installation

### Prerequisites
-   Python 3.8 or higher
-   Microsoft Word/Excel (Required only for specific conversion features on Windows)

### Quick Start
1.  **Clone the repository**:
    ```bash
    git clone https://github.com/sankalpjoe/doc-toolkit.git
    cd doc-toolkit
    ```

2.  **Install Dependencies**:
    ```bash
    pip install -r requirements.txt
    ```

3.  **Run the Application**:
    ```bash
    streamlit run app.py
    ```
    *Or on Windows, simply double-click `run.bat`*

## Cloud / Linux Support
The application is Cloud-Ready (e.g., Streamlit Cloud).
> **Note**: Features requiring Microsoft Office (`Docx to PDF`, `Excel to PDF`) are automatically disabled on Linux/Cloud environments to prevent errors. All other features function normally.

## Built With
-   [Streamlit](https://streamlit.io/)
-   [PyPDF](https://pypdf.readthedocs.io/)
-   [pdf2docx](https://github.com/dothinking/pdf2docx)
-   [PyMuPDF (Fitz)](https://pymupdf.readthedocs.io/)
-   [Pandas](https://pandas.pydata.org/)

---
© 2025 Doc Toolkit
