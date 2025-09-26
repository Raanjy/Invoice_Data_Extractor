import os
import pdfplumber
import pytesseract
from PIL import Image
import fitz  # PyMuPDF

# Path setup
INVOICE_FOLDER = r"D:\ML\Invoice_Data_Extraction_Automation\Invoices"
OUTPUT_FOLDER = r"D:\ML\Invoice_Data_Extraction_Automation\extracted_text"

# Tell pytesseract where Tesseract is installed (update path if needed)
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

def extract_text_from_pdf(pdf_path, output_txt_path):
    text = ""

    try:
        # Try digital extraction first
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                extracted = page.extract_text()
                if extracted:
                    text += extracted + "\n"

        # If no text found (scanned PDF), use OCR
        if not text.strip():
            print(f"🔍 Using OCR for scanned PDF: {os.path.basename(pdf_path)}")
            doc = fitz.open(pdf_path)
            for page_num in range(len(doc)):
                page = doc[page_num]
                pix = page.get_pixmap()  # Convert page to image
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                text += pytesseract.image_to_string(img) + "\n"

        # Save extracted text
        with open(output_txt_path, "w", encoding="utf-8") as f:
            f.write(text)

        print(f"✅ Extracted text saved: {output_txt_path}")

    except Exception as e:
        print(f"⚠️ Error processing {pdf_path}: {e}")


if __name__ == "__main__":
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    for file in os.listdir(INVOICE_FOLDER):
        if file.endswith(".pdf"):
            pdf_path = os.path.join(INVOICE_FOLDER, file)
            output_txt_path = os.path.join(OUTPUT_FOLDER, file.replace(".pdf", ".txt"))
            extract_text_from_pdf(pdf_path, output_txt_path)
