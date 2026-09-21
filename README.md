# Doc Toolkit

### Merge, convert, and compress documents in one Streamlit workspace

Doc Toolkit brings common PDF and Office document tasks into a single browser
interface. Combine PDFs, extract editable Word content or spreadsheet tables,
convert Office files to PDF on supported Windows systems, and reduce PDF file
size without switching between separate utilities.

[Features](#features) · [Workflow](#how-it-works) ·
[Installation](#installation) · [Platform support](#platform-support) ·
[Built with](#built-with)

---

## Features

| Tool | Input | Output | What it does |
| --- | --- | --- | --- |
| PDF merger | Multiple `.pdf` files | One `.pdf` | Combines documents in the selected order |
| PDF to Word | `.pdf` | `.docx` | Extracts document content into an editable Word file |
| PDF to Excel | `.pdf` with tables | `.xlsx` | Extracts detected tables into a spreadsheet |
| Word to PDF | `.docx` | `.pdf` | Uses Microsoft Word for high-fidelity conversion on Windows |
| Excel to PDF | `.xlsx` | `.pdf` | Uses Microsoft Excel for high-fidelity conversion on Windows |
| PDF compressor | `.pdf` | Smaller `.pdf` | Offers Normal, Medium, and Extra compression levels |

PDF extraction results depend on the source file. Complex layouts, scanned
pages, and irregular tables may need manual review after conversion.

## How it works

```mermaid
flowchart LR
    A["Choose files"] --> B{"Select a tool"}
    B --> C["Merge PDFs"]
    B --> D["Convert format"]
    B --> E["Compress PDF"]
    C --> F["Review and download result"]
    D --> F
    E --> F
```

The conversion options follow two paths:

```mermaid
flowchart TB
    PDF["PDF"] --> Word["Editable Word document"]
    PDF --> Excel["Extracted Excel tables"]
    Docx["Word document"] --> Office["Microsoft Office automation on Windows"]
    Xlsx["Excel workbook"] --> Office
    Office --> Output["PDF"]
```

## Installation

### Prerequisites

- Python 3.8 or newer
- Microsoft Word and Excel for the **Office-to-PDF** tools on Windows

### Quick start

```bash
git clone https://github.com/sankalpjoe/doc-toolkit.git
cd doc-toolkit
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

On Windows, you can also launch the application with `run.bat` after installing
the dependencies. Streamlit will display a local URL in the terminal; open it
in your browser to use the toolkit.

## Platform support

| Feature | Windows | Linux / cloud deployment |
| --- | :---: | :---: |
| PDF merge | Supported | Supported |
| PDF to Word | Supported | Supported |
| PDF to Excel | Supported | Supported |
| PDF compression | Supported | Supported |
| Word to PDF | Requires Microsoft Word | Disabled |
| Excel to PDF | Requires Microsoft Excel | Disabled |

The app is designed to run on a cloud-hosted Streamlit instance for features
that do not depend on Microsoft Office. On Linux or cloud environments, the
Office-to-PDF controls are automatically disabled rather than attempting an
unsupported conversion.

## Compression levels

| Level | Intended use |
| --- | --- |
| Normal | Start here when readability and file size both matter |
| Medium | Try a stronger size reduction |
| Extra | Use the most aggressive available setting, then inspect the result |

The amount of reduction depends on the contents of the source PDF. Compare
the output visually when using stronger compression.

## Built with

- [Streamlit](https://streamlit.io/) for the interface
- [PyPDF](https://pypdf.readthedocs.io/) and
  [PyMuPDF](https://pymupdf.readthedocs.io/) for PDF handling
- [pdf2docx](https://github.com/dothinking/pdf2docx) for Word extraction
- [Pandas](https://pandas.pydata.org/) for tabular data handling

---

© 2025 Doc Toolkit
