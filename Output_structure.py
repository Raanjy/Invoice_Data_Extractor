import os
import re
import pdfplumber
import pandas as pd
from openpyxl import load_workbook

# Paths
invoice_folder = r"D:\ML\Invoice_Data_Extraction_Automation\Invoices"
excel_path = r"D:\ML\Invoice_Data_Extraction_Automation\Extracted\Extracted_Invoices.xlsx"

# The only columns needed for the Excel output
COLUMNS = [
    "Invoice #", "Invoice Date", "PO #", "Item Code", "Description",
    "Start Date", "End Date", "Qty", "Amount (INR)",
    "Bill To", "Ship To", "Sales Rep", "Payment Terms"
]

# -----------------------------
# Function: Extract text from PDF
# -----------------------------
def extract_text_from_pdf(pdf_path):
    """
    Extracts text from a PDF, handling potential errors.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = "".join(page.extract_text() or "" for page in pdf.pages)
        return text
    except Exception as e:
        print(f"Error during text extraction from {pdf_path}: {e}")
        return None

# -----------------------------
# Parsing Strategy 1: Standard Format
# -----------------------------
def parse_strategy_1(text):
    """
    Parses a PDF with a standard, well-structured format.
    """
    data = {col: "" for col in COLUMNS}
    
    invoice_number_match = re.search(r"Invoice\s*#?\s*[:\s]*([\w-]+)", text, re.IGNORECASE)
    data["Invoice #"] = invoice_number_match.group(1).strip() if invoice_number_match else ""

    invoice_date_match = re.search(r"Invoice\s*Date\s*:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
    data["Invoice Date"] = invoice_date_match.group(1).strip() if invoice_date_match else ""

    po_number_match = re.search(r"P\.?O\.?\s*#?\s*:\s*([\w/-]+)", text, re.IGNORECASE)
    data["PO #"] = po_number_match.group(1).strip() if po_number_match else ""

    bill_to_match = re.search(r"Bill To\s*:\s*(.*?)(?=\n\s*Ship To|\n\s*Sales Rep|\n\s*Invoice Number)", text, re.IGNORECASE | re.DOTALL)
    data["Bill To"] = bill_to_match.group(1).strip().replace('\n', ' ') if bill_to_match else ""

    ship_to_match = re.search(r"Ship To\s*:\s*(.*?)(?=\n\s*Sales Rep|\n\s*Payment Terms|\n\s*Invoice Number)", text, re.IGNORECASE | re.DOTALL)
    data["Ship To"] = ship_to_match.group(1).strip().replace('\n', ' ') if ship_to_match else ""
    
    sales_rep_match = re.search(r"Sales Rep\s*:\s*(.*?)(?=\n\s*Payment Terms|\n\s*Item Code)", text, re.IGNORECASE | re.DOTALL)
    data["Sales Rep"] = sales_rep_match.group(1).strip() if sales_rep_match else ""
    
    payment_terms_match = re.search(r"Payment Terms\s*:\s*(.*?)(?=\n\s*Item Code|\n\s*Amount|\n\s*Sub Total)", text, re.IGNORECASE | re.DOTALL)
    data["Payment Terms"] = payment_terms_match.group(1).strip() if payment_terms_match else ""

    table_block_match = re.search(
        r'Item Code & Description\s+Start Date\s+End Date\s+Qty\s+Amount.*?(SPN.*?)(?=\s*Sub Total|Grand Total|End of Document)',
        text, re.DOTALL | re.IGNORECASE
    )

    if table_block_match:
        table_text = table_block_match.group(1).strip()
        line_item_pattern = re.compile(
            r'([\w-]+)\s+(.+?)\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}/\d{2}/\d{4})\s+([\d,.]+)\s+([\d,.]+)',
            re.IGNORECASE | re.DOTALL
        )
        line_item_match = line_item_pattern.search(table_text)
        if line_item_match:
            data["Item Code"] = line_item_match.group(1).strip()
            data["Description"] = line_item_match.group(2).strip().replace('\n', ' ')
            data["Start Date"] = line_item_match.group(3).strip()
            data["End Date"] = line_item_match.group(4).strip()
            data["Qty"] = re.sub(r'[^\d.]', '', line_item_match.group(5).strip())
            data["Amount (INR)"] = re.sub(r'[^\d.]', '', line_item_match.group(6).strip())
    
    return data

# -----------------------------
# Parsing Strategy 2: Different Format (add specific regex for a new format)
# -----------------------------
def parse_strategy_2(text):
    """
    Parses a PDF with a different, specific format.
    This is where you would add new regex patterns for a different invoice template.
    For this example, it's a placeholder.
    """
    data = {col: "" for col in COLUMNS}
    # Example: A different regex for a completely different layout
    # if a different pattern is found, fill the data dictionary accordingly
    # ... placeholder for new regex patterns ...
    return data

# -----------------------------
# Master Parsing Function
# -----------------------------
def parse_invoice(text):
    """
    Tries different parsing strategies until one succeeds.
    """
    # Define a list of parsing strategies to try
    parsing_strategies = [
        parse_strategy_1,
        # Add other parsing strategies here
        # parse_strategy_2,
        # parse_strategy_3,
    ]
    
    for strategy in parsing_strategies:
        extracted_data = strategy(text)
        # Check if the extraction was successful (e.g., if key fields are populated)
        if extracted_data.get("Invoice #") and extracted_data.get("PO #"):
            print(f"✓ Found a match using {strategy.__name__}")
            return extracted_data
    
    print("❌ No parsing strategy succeeded.")
    return {col: "" for col in COLUMNS} # Return empty if all fail

# -----------------------------
# Function: Save data to Excel
# -----------------------------
def save_to_excel(data, excel_path):
    df_new = pd.DataFrame([data], columns=COLUMNS)
    
    if os.path.exists(excel_path):
        try:
            with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="overlay") as writer:
                df_new.to_excel(writer, sheet_name="Sheet1", index=False, header=False, startrow=writer.book.active.max_row)
            return True
        except Exception as e:
            print(f"Error appending to Excel file: {e}")
            return False
    else:
        try:
            df_new.to_excel(excel_path, index=False, sheet_name="Sheet1")
            return True
        except Exception as e:
            print(f"Error creating new Excel file: {e}")
            return False

# -----------------------------
# Main Script
# -----------------------------
if __name__ == "__main__":
    if not os.path.exists(invoice_folder):
        print(f"Error: Invoice folder not found at {invoice_folder}")
        
    for file_name in os.listdir(invoice_folder):
        if file_name.lower().endswith(".pdf"):
            pdf_path = os.path.join(invoice_folder, file_name)
            print(f"Processing {file_name}...")
            
            text = extract_text_from_pdf(pdf_path)
            if text:
                extracted_data = parse_invoice(text)
                success = save_to_excel(extracted_data, excel_path)
                
                if success:
                    print(f"✅ Extracted and saved: {file_name}")
                else:
                    print(f"❌ Failed to save data for: {file_name}")