import fitz
import re
import os
from openpyxl import load_workbook
import tkinter as tk
from tkinter import filedialog, messagebox

# --- Your existing data extraction and saving functions ---

def extract_invoice_data(pdf_path):
    """
    Extracts header and structured item-level data from a PDF invoice.
    """
    try:
        doc = fitz.open(pdf_path)
        text = ""
        for page in doc:
            text += page.get_text("text")
        doc.close()

        header_data = {
            "Invoice #": "N/A",
            "Invoice Date": "N/A",
            "PO #": "N/A",
        }
        
        invoice_number_match = re.search(r'Invoice\s*#[:\s]*([\w-]+)', text, re.IGNORECASE)
        if invoice_number_match:
            header_data["Invoice #"] = invoice_number_match.group(1).strip()
        
        invoice_date_match = re.search(r'Invoice\s*Date[:\s]*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})', text, re.IGNORECASE)
        if invoice_date_match:
            header_data["Invoice Date"] = invoice_date_match.group(1).strip()

        po_number_match = re.search(r'P\.?O\.?\s*#?[:\s]*([\w/-]+)', text, re.IGNORECASE)
        if po_number_match:
            header_data["PO #"] = po_number_match.group(1).strip()
            
        items_list = []
        
        table_block_pattern = re.compile(
            r'Item Code & Description\s+Start Date\s+End Date\s+Qty\s+Amount\s+\(INR\)(.*?)Sub Total:',
            re.DOTALL | re.IGNORECASE
        )
        table_block_match = table_block_pattern.search(text)
        
        if table_block_match:
            table_text = table_block_match.group(1).strip()
            lines = table_text.split('\n')
            
            for i in range(0, len(lines), 6):
                if i + 5 < len(lines):
                    item = {
                        "Item Code": lines[i].strip(),
                        "Description": lines[i+1].strip(),
                        "Start Date": lines[i+2].strip(),
                        "End Date": lines[i+3].strip(),
                        "Qty": int(lines[i+4].strip()),
                        "Amount": float(lines[i+5].replace(',', '').strip())
                    }
                    items_list.append(item)

        return {"Header": header_data, "Items": items_list}
    except Exception as e:
        print(f"An error occurred while processing the PDF: {e}")
        return {"Header": {}, "Items": []}

def save_to_excel(invoice_data, excel_file_path):
    """
    Saves extracted data to an Excel file.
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
        status_label.config(text="No items extracted from the PDF.", fg="orange")

# Create the main application window
root = tk.Tk()
root.title("Invoice Data Extractor")
root.geometry("500x250")

# --- UI Widgets ---

# PDF Selection
pdf_frame = tk.Frame(root)
pdf_frame.pack(pady=10, padx=10, fill='x')
tk.Label(pdf_frame, text="PDF Invoice:").pack(side=tk.LEFT)
pdf_path_entry = tk.Entry(pdf_frame, width=50)
pdf_path_entry.pack(side=tk.LEFT, padx=5, expand=True, fill='x')
tk.Button(pdf_frame, text="Browse", command=browse_pdf).pack(side=tk.LEFT)

# Excel Selection
excel_frame = tk.Frame(root)
excel_frame.pack(pady=5, padx=10, fill='x')
tk.Label(excel_frame, text="Excel File:").pack(side=tk.LEFT)
excel_path_entry = tk.Entry(excel_frame, width=50)
excel_path_entry.pack(side=tk.LEFT, padx=5, expand=True, fill='x')
tk.Button(excel_frame, text="Browse", command=browse_excel).pack(side=tk.LEFT)

# Process Button
process_button = tk.Button(root, text="Process and Save to Excel", command=process_files, bg="lightgreen", fg="black")
process_button.pack(pady=20)

# Status Label
status_label = tk.Label(root, text="Waiting for input...", fg="gray")
status_label.pack()

# Run the application
root.mainloop()