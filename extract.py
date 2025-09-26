import fitz
import re
import os
from openpyxl import load_workbook
import tkinter as tk
from tkinter import filedialog, messagebox
import pdfplumber
import pytesseract
from PIL import Image

# IMPORTANT: Ensure Tesseract is installed and in your system's PATH.
# If not, you must specify the path to its executable here:
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

def get_pdf_text(pdf_path):
    """
    Extracts text from a PDF, falling back to OCR if a page is scanned.
    """
    try:
        doc = fitz.open(pdf_path)
        text = ""
        for page in doc:
            page_text = page.get_text("text")
            if len(page_text.strip()) < 100:
                print(f"Direct text extraction failed for page {page.number}. Attempting OCR...")
                pix = page.get_pixmap(matrix=fitz.Matrix(300 / 72, 300 / 72))
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                page_text = pytesseract.image_to_string(img)
            text += page_text + "\n"
        doc.close()
        return text
    except Exception as e:
        messagebox.showerror("Extraction Error", f"An error occurred during text extraction: {e}")
        return None

def extract_invoice_data(pdf_path):
    """
    Extracts invoice data by using regex for headers and pdfplumber for line items.
    """
    header_data = {
        "Invoice #": "N/A",
        "Invoice Date": "N/A",
        "PO #": "N/A"
    }
    items_list = []

    try:
        # Step 1: Extract header data using simple regex on the full text
        text = get_pdf_text(pdf_path)
        if not text:
            return {"Header": header_data, "Items": items_list}

        invoice_number_match = re.search(r'Invoice\s*#[:\s]*([\w-]+)', text, re.IGNORECASE)
        if invoice_number_match:
            header_data["Invoice #"] = invoice_number_match.group(1).strip()
        
        invoice_date_match = re.search(r'Invoice\s*Date[:\s]*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})', text, re.IGNORECASE)
        if invoice_date_match:
            header_data["Invoice Date"] = invoice_date_match.group(1).strip()

        po_number_match = re.search(r'P\.?O\.?\s*#?[:\s]*([\w/-]+)', text, re.IGNORECASE)
        if po_number_match:
            header_data["PO #"] = po_number_match.group(1).strip()

        # Step 2: Use pdfplumber for robust table extraction
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()

                for table in tables:
                    for i, row in enumerate(table):
                        if row and "Item Code" in str(row):
                            continue
                        
                        if not row or len(row) < 6 or not any(row):
                            continue
                            
                        try:
                            item_code = row[0] if row[0] is not None else ""
                            description = row[1] if row[1] is not None else ""
                            start_date = row[2] if row[2] is not None else ""
                            end_date = row[3] if row[3] is not None else ""
                            
                            qty_str = str(row[4]) if row[4] is not None else ""
                            amount_str = str(row[5]) if row[5] is not None else ""

                            # Clean the strings before conversion
                            qty_clean = re.sub(r'[^\d]', '', qty_str)
                            amount_clean = re.sub(r'[^\d.]', '', amount_str)
                            
                            qty = int(qty_clean) if qty_clean else 0
                            amount = float(amount_clean) if amount_clean else 0.0
                            
                            item = {
                                "Item Code": item_code,
                                "Description": description,
                                "Start Date": start_date,
                                "End Date": end_date,
                                "Qty": qty,
                                "Amount": amount
                            }
                            items_list.append(item)
                        except (ValueError, IndexError, TypeError) as e:
                            print(f"Skipping row due to data format error in pdfplumber extraction: {e} -> Row: {row}")
                            continue

    except Exception as e:
        print(f"An error occurred during extraction: {e}")
        return {"Header": header_data, "Items": items_list}
    
    return {"Header": header_data, "Items": items_list}

def save_to_excel(invoice_data, excel_file_path):
    """
    Saves extracted data to an Excel file, matching the template columns.
    """
    try:
        workbook = load_workbook(excel_file_path)
        sheet = workbook.active
        
        header = invoice_data.get("Header", {})
        
        for item in invoice_data.get("Items", []):
            row_data = [
                header.get("Invoice #", ""),
                header.get("Invoice Date", ""),
                header.get("PO #", ""),
                item.get("Item Code", ""),
                item.get("Description", ""),
                item.get("Start Date", ""),
                item.get("End Date", ""),
                item.get("Qty", ""),
                item.get("Amount", "")
            ]
            sheet.append(row_data)
        
        workbook.save(excel_file_path)
        return True
    except FileNotFoundError:
        messagebox.showerror("File Error", f"Error: The file {excel_file_path} was not found.")
        return False
    except Exception as e:
        messagebox.showerror("Save Error", f"An error occurred while saving to Excel: {e}")
        return False

# --- UI Logic ---
def browse_pdf():
    file_path = filedialog.askopenfilename(
        title="Select PDF Invoice",
        filetypes=[("PDF files", "*.pdf")]
    )
    if file_path:
        pdf_path_entry.delete(0, tk.END)
        pdf_path_entry.insert(0, file_path)

def browse_excel():
    file_path = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if file_path:
        excel_path_entry.delete(0, tk.END)
        excel_path_entry.insert(0, file_path)

def process_files():
    pdf_path = pdf_path_entry.get()
    excel_path = excel_path_entry.get()

    if not pdf_path or not excel_path:
        messagebox.showwarning("Input Missing", "Please select both a PDF and an Excel file.")
        return

    if not os.path.exists(pdf_path):
        messagebox.showerror("File Error", "The specified PDF file does not exist.")
        return
    
    status_label.config(text="Processing...", fg="blue")
    
    invoice_data = extract_invoice_data(pdf_path)
    
    if invoice_data["Items"]:
        success = save_to_excel(invoice_data, excel_path)
        if success:
            status_label.config(text="Success! Data saved to Excel.", fg="green")
        else:
            status_label.config(text="An error occurred during saving.", fg="red")
    else:
        status_label.config(text="No items extracted from the PDF. The format may be too complex.", fg="orange")
        print("Debugging: No items found.")

# Create the main application window
root = tk.Tk()
root.title("Invoice Data Extractor")
root.geometry("500x250")

# --- UI Widgets ---
pdf_frame = tk.Frame(root)
pdf_frame.pack(pady=10, padx=10, fill='x')
tk.Label(pdf_frame, text="PDF Invoice:").pack(side=tk.LEFT)
pdf_path_entry = tk.Entry(pdf_frame, width=50)
pdf_path_entry.pack(side=tk.LEFT, padx=5, expand=True, fill='x')
tk.Button(pdf_frame, text="Browse", command=browse_pdf).pack(side=tk.LEFT)

excel_frame = tk.Frame(root)
excel_frame.pack(pady=5, padx=10, fill='x')
tk.Label(excel_frame, text="Excel File:").pack(side=tk.LEFT)
excel_path_entry = tk.Entry(excel_frame, width=50)
excel_path_entry.pack(side=tk.LEFT, padx=5, expand=True, fill='x')
tk.Button(excel_frame, text="Browse", command=browse_excel).pack(side=tk.LEFT)

process_button = tk.Button(root, text="Process and Save to Excel", command=process_files, bg="lightgreen", fg="black")
process_button.pack(pady=20)

status_label = tk.Label(root, text="Waiting for input...", fg="gray")
status_label.pack()

root.mainloop()