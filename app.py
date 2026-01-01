import streamlit as st
import os
import io
import tempfile
import pandas as pd
from pypdf import PdfWriter, PdfReader
from pdf2docx import Converter
import pdfplumber
import fitz  # PyMuPDF

# --- Conditional Imports for Cloud/Linux Compatibility ---
try:
    from docx2pdf import convert as docx_to_pdf
    import pythoncom
    import win32com.client as win32
    WINDOWS_DEPENDENCIES_INSTALLED = True
except ImportError:
    WINDOWS_DEPENDENCIES_INSTALLED = False

# Set page configuration with a modern layout
st.set_page_config(
    page_title="Doc Toolkit",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- Custom CSS for Aesthetics (Segoe UI Enforced) ---
st.markdown("""
    <style>
    /* Main Background & Font */
    html, body, [class*="css"] {
        font-family: 'Segoe UI', 'Roboto', sans-serif !important;
    }
    
    /* Header Styling */
    h1 {
        color: #2c3e50;
        text-align: center;
        font-weight: 700;
        margin-bottom: 0.5rem;
    }
    
    .subtitle {
        text-align: center;
        color: #7f8c8d;
        font-size: 1.1rem;
        margin-bottom: 2.5rem;
    }
    
    /* Card-like Containers */
    .stApp > header {
        background-color: transparent;
    }
    
    .block-container {
        padding-top: 2rem;
    }

    /* Buttons */
    .stButton>button {
        width: 100%;
        background-color: #2980b9;
        color: white;
        border-radius: 8px;
        height: 3rem;
        font-weight: 600;
        border: none;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        background-color: #1a5276;
        box-shadow: 0 4px 8px rgba(0,0,0,0.2);
    }
    
    /* File Uploader */
    .stFileUploader {
        border: 2px dashed #bdc3c7;
        border-radius: 10px;
        padding: 2rem;
        text-align: center;
    }
    
    /* Selectbox & Radio */
    .stSelectbox label, .stRadio label {
        color: #34495e;
        font-weight: 600;
    }
    
    /* Footer */
    .footer {
        text-align: center;
        color: #95a5a6;
        margin-top: 4rem;
        font-size: 0.8rem;
    }
    </style>
""", unsafe_allow_html=True)

# --- Helper Functions ---

def convert_pdf_to_word(uploaded_file):
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
        tmp_pdf.write(uploaded_file.read())
        tmp_pdf_path = tmp_pdf.name

    docx_path = tmp_pdf_path.replace(".pdf", ".docx")
    try:
        cv = Converter(tmp_pdf_path)
        cv.convert(docx_path)
        cv.close()
        
        with open(docx_path, "rb") as f:
            data = f.read()
        return data, "converted.docx"
    finally:
        if os.path.exists(tmp_pdf_path): os.remove(tmp_pdf_path)
        if os.path.exists(docx_path): os.remove(docx_path)

def convert_word_to_pdf(uploaded_file):
    if not WINDOWS_DEPENDENCIES_INSTALLED:
        raise OSError("This feature requires Windows and Microsoft Word.")

    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp_docx:
        tmp_docx.write(uploaded_file.read())
        tmp_docx_path = os.path.abspath(tmp_docx.name)
    
    pdf_path = tmp_docx_path.replace(".docx", ".pdf")
    try:
        pythoncom.CoInitialize() # Needed for COM in threads
        docx_to_pdf(tmp_docx_path, pdf_path)
        
        with open(pdf_path, "rb") as f:
            data = f.read()
        return data, "converted.pdf"
    except Exception as e:
        raise e
    finally:
        if os.path.exists(tmp_docx_path): os.remove(tmp_docx_path)
        if os.path.exists(pdf_path): os.remove(pdf_path)

def convert_pdf_to_excel(uploaded_file):
    with pdfplumber.open(uploaded_file) as pdf:
        all_tables = []
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                df = pd.DataFrame(table)
                all_tables.append(df)
    
    if not all_tables:
        st.warning("No tables found in PDF.")
        return None, None
        
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for i, df in enumerate(all_tables):
            df.to_excel(writer, sheet_name=f"Table_{i+1}", index=False, header=False)
    output.seek(0)
    return output, "converted.xlsx"

def convert_excel_to_pdf(uploaded_file):
    if not WINDOWS_DEPENDENCIES_INSTALLED:
        raise OSError("This feature requires Windows and Microsoft Excel.")

    # Using COM for Excel to PDF (Windows only)
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_xl:
        tmp_xl.write(uploaded_file.read())
        tmp_xl_path = os.path.abspath(tmp_xl.name)
    
    pdf_path = tmp_xl_path.replace(".xlsx", ".pdf")
    excel = None
    try:
        pythoncom.CoInitialize()
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        wb = excel.Workbooks.Open(tmp_xl_path)
        
        # 0 = xlTypePDF
        wb.ExportAsFixedFormat(0, pdf_path)
        wb.Close(False)
        
        with open(pdf_path, "rb") as f:
            data = f.read()
        return data, "converted.pdf"
    except Exception as e:
        raise e
    finally:
        if excel:
            try: excel.Quit()
            except: pass
        if os.path.exists(tmp_xl_path): os.remove(tmp_xl_path)
        if os.path.exists(pdf_path): os.remove(pdf_path)

def compress_pdf(uploaded_file, level):
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
        tmp_pdf.write(uploaded_file.read())
        tmp_pdf_path = tmp_pdf.name
        
    doc = fitz.open(tmp_pdf_path)
    output_path = tmp_pdf_path.replace(".pdf", "_compressed.pdf")
    
    params = {"deflate": True, "garbage": 4, "clean": True}
    if level == "Extra":
        doc.save(output_path, **params)
    elif level == "Medium":
        doc.save(output_path, **params)
    else:
        # Normal - lighter touch
        doc.save(output_path, deflate=True)
            
    doc.close()
    
    with open(output_path, "rb") as f:
        data = f.read()
    
    os.remove(tmp_pdf_path)
    os.remove(output_path)
    return data, "compressed.pdf"


def main():
    st.title("⚡ Doc Toolkit")
    st.markdown("<div class='subtitle'>All-in-One Document Manipulation Tool</div>", unsafe_allow_html=True)

    # --- Main Tool Selector ---
    tool_choice = st.selectbox(
        "Select Tool",
        ["PDF Merge", "Document Converter", "PDF Compressor"],
        index=1,
        help="Choose the functionality you need."
    )

    st.markdown("---")

    # --- PDF Merge Section ---
    if tool_choice == "PDF Merge":
        st.subheader("🔗 PDF Merger")
        files = st.file_uploader("Upload PDFs", type="pdf", accept_multiple_files=True)
        if files:
            st.info(f"{len(files)} files uploaded.")
            if st.button("Merge Files"):
                merger = PdfWriter()
                for file in files:
                    merger.append(file)
                output = io.BytesIO()
                merger.write(output)
                merger.close()
                output.seek(0)
                st.success("Merged Successfully!")
                st.download_button("Download Merged PDF", output, "merged.pdf", "application/pdf")

    # --- Document Converter Section ---
    elif tool_choice == "Document Converter":
        st.subheader("🔄 Format Converter")
        
        col1, col2 = st.columns([1, 2])
        with col1:
            conversion_type = st.radio(
                "Conversion Type",
                ["PDF to Docx", "Docx to PDF", "PDF to Excel", "Excel to PDF"]
            )
        
        with col2:
            st.markdown(f"**Selected Operation: {conversion_type}**")
            
            # Warn about Cloud Limitations
            if conversion_type in ["Docx to PDF", "Excel to PDF"] and not WINDOWS_DEPENDENCIES_INSTALLED:
                st.error("⚠️ This feature is currently only available on Windows machines with Microsoft Office installed.")
                st.info("Hosting on the Cloud/Linux? We recommend using PDF to Word/Excel features which are fully supported!")
            
            else:
                if conversion_type == "PDF to Docx":
                    file = st.file_uploader("Upload PDF", type="pdf")
                    if file and st.button("Convert to Word"):
                        with st.spinner("Converting..."):
                            data, name = convert_pdf_to_word(file)
                            st.success("Conversion Complete!")
                            st.download_button("Download Docx", data, name, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                
                elif conversion_type == "Docx to PDF":
                    file = st.file_uploader("Upload Word Doc", type="docx")
                    if file and st.button("Convert to PDF"):
                        with st.spinner("Converting..."):
                            try:
                                data, name = convert_word_to_pdf(file)
                                st.success("Conversion Complete!")
                                st.download_button("Download PDF", data, name, "application/pdf")
                            except Exception as e:
                                st.error(f"Error: {str(e)}")

                elif conversion_type == "PDF to Excel":
                    file = st.file_uploader("Upload PDF", type="pdf")
                    if file and st.button("Convert to Excel"):
                        with st.spinner("Extracting Tables..."):
                            data, name = convert_pdf_to_excel(file)
                            if data:
                                st.success("Extraction Complete!")
                                st.download_button("Download Excel", data, name, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

                elif conversion_type == "Excel to PDF":
                    file = st.file_uploader("Upload Excel", type="xlsx")
                    if file and st.button("Convert to PDF"):
                        with st.spinner("Converting..."):
                            try:
                                data, name = convert_excel_to_pdf(file)
                                st.success("Conversion Complete!")
                                st.download_button("Download PDF", data, name, "application/pdf")
                            except Exception as e:
                                st.error(f"Error: {str(e)}")

    # --- Compression Section ---
    elif tool_choice == "PDF Compressor":
        st.subheader("📉 PDF Compressor")
        
        level = st.radio("Compression Level", ["Normal", "Medium", "Extra"], horizontal=True)
        st.caption("Normal: Basic Cleanup | Medium: Optimization | Extra: Max Compression")
        
        file = st.file_uploader("Upload PDF to Compress", type="pdf")
        if file and st.button("Compress PDF"):
            with st.spinner("Compressing..."):
                data, name = compress_pdf(file, level)
                st.success("Compression Complete!")
                st.download_button("Download Compressed PDF", data, name, "application/pdf")

    st.markdown("<div class='footer'>© 2025 Doc Toolkit</div>", unsafe_allow_html=True)

if __name__ == "__main__":
    main()
