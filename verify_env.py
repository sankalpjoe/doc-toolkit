try:
    import streamlit
    print("streamlit: OK")
    import pypdf
    print("pypdf: OK")
    import pdf2docx
    print("pdf2docx: OK")
    import docx2pdf
    print("docx2pdf: OK")
    import pandas
    print("pandas: OK")
    import openpyxl
    print("openpyxl: OK")
    import pdfplumber
    print("pdfplumber: OK")
    import fitz
    print("pymupdf (fitz): OK")
    import win32com.client
    print("pywin32: OK")
    print("\nAll imports successful!")
except ImportError as e:
    print(f"\nImport Error: {e}")
except Exception as e:
    print(f"\nError: {e}")
