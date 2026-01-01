import io
from pypdf import PdfWriter, PdfReader
from app import merge_pdfs

def create_dummy_pdf(text):
    writer = PdfWriter()
    writer.add_blank_page(width=100, height=100)
    output = io.BytesIO()
    writer.write(output)
    output.seek(0)
    output.name = f"{text}.pdf" # Mock name attribute
    return output

def test_merge_pdfs():
    print("Creating dummy PDFs...")
    pdf1 = create_dummy_pdf("file1")
    pdf2 = create_dummy_pdf("file2")
    
    print("Merging PDFs...")
    merged_output = merge_pdfs([pdf1, pdf2])
    
    print("Verifying merged content...")
    reader = PdfReader(merged_output)
    num_pages = len(reader.pages)
    
    if num_pages == 2:
        print("SUCCESS: Merged PDF has 2 pages as expected.")
    else:
        print(f"FAILURE: Merged PDF has {num_pages} pages, expected 2.")
        exit(1)

if __name__ == "__main__":
    test_merge_pdfs()
