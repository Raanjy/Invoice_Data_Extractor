import os
import re
import pdfplumber
import pandas as pd
from openpyxl import load_workbook

# --- Paths ---
invoice_folder = r"D:\ML\Invoice_Data_Extraction_Automation\Invoices"
excel_path = r"D:\ML\Invoice_Data_Extraction_Automation\Extracted\Extracted_Invoices.xlsx"

# The only columns needed for the Excel output
COLUMNS = [
    "Invoice #", "Invoice Date", "PO #", "Item Code", "Description",
    "Start Date", "End Date", "Qty", "Amount (INR)",
    "Bill To", "Ship To", "Sales Rep", "Payment Terms"
]

def extract_data_from_pdf(pdf_path):
    """
    Extracts data from a PDF using a robust, multi-stage regex approach.
    """
    data = {col: "" for col in COLUMNS}
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = "".join(page.extract_text() or "" for page in pdf.pages)
            
            if not text:
                print("No text extracted from PDF.")
                return None
            
            # --- Extract Header Data (This part is working) ---
            invoice_number_match = re.search(r"Invoice\s*#?\s*[:\s]*([\w-]+)", text, re.IGNORECASE)
            if invoice_number_match:
                data["Invoice #"] = invoice_number_match.group(1).strip()

            invoice_date_match = re.search(r"Invoice\s*Date\s*:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
            if invoice_date_match:
                data["Invoice Date"] = invoice_date_match.group(1).strip()

            po_number_match = re.search(r"P\.?O\.?\s*#?\s*:\s*([\w/-]+)", text, re.IGNORECASE)
            if po_number_match:
                data["PO #"] = po_number_match.group(1).strip()
            
            bill_to_match = re.search(r"Bill To\s*:\s*(.*?)(?=\n\s*Ship To|\n\s*Sales Rep|\n\s*Invoice Number)", text, re.IGNORECASE | re.DOTALL)
            if bill_to_match:
                data["Bill To"] = bill_to_match.group(1).strip().replace('\n', ' ')

            ship_to_match = re.search(r"Ship To\s*:\s*(.*?)(?=\n\s*Sales Rep|\n\s*Payment Terms|\n\s*Invoice Number)", text, re.IGNORECASE | re.DOTALL)
            if ship_to_match:
                data["Ship To"] = ship_to_match.group(1).strip().replace('\n', ' ')
            
            sales_rep_match = re.search(r"Sales Rep\s*:\s*(.*?)(?=\n\s*Payment Terms|\n\s*Item Code)", text, re.IGNORECASE | re.DOTALL)
            if sales_rep_match:
                data["Sales Rep"] = sales_rep_match.group(1).strip()
            
            payment_terms_match = re.search(r"Payment Terms\s*:\s*(.*?)(?=\n\s*Item Code|\n\s*Amount|\n\s*Sub Total)", text, re.IGNORECASE | re.DOTALL)
            if payment_terms_match:
                data["Payment Terms"] = payment_terms_match.group(1).strip()
            
            # --- Extract Line-Item Data (The problematic part) ---
            # This robust regex handles item code and description on separate lines or with varied spacing
            # It uses a non-greedy approach for the description
            line_item_pattern = re.compile(
                r'((?:Item Code & Description|Item Code).+?)\s*(?:Start Date|Start Date)\s*(?:End Date|End Date)\s*(?:Qty|Qty)\s*(?:Amount|Amount).*?((?:SPN-[\w-]+)\s*(.*?)(?=\s+\d{2}/\d{2}/\d{4}))',
                re.DOTALL | re.IGNORECASE
            )

            # Let's try a simpler, more direct regex as a fallback
            line_item_pattern_simple = re.compile(
                r'(SPN-[\w-]+)\s+(.+?)\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}/\d{2}/\d{4})\s+([\d,.]+)\s+([\d,.]+)',
                re.DOTALL | re.IGNORECASE
            )

            line_item_match = line_item_pattern_simple.search(text)

            if line_item_match:
                data["Item Code"] = line_item_match.group(1).strip()
                data["Description"] = line_item_match.group(2).strip().replace('\n', ' ')
                data["Start Date"] = line_item_match.group(3).strip()
                data["End Date"] = line_item_match.group(4).strip()
                data["Qty"] = re.sub(r'[^\d.]', '', line_item_match.group(5).strip())
                data["Amount (INR)"] = re.sub(r'[^\d.]', '', line_item_match.group(6).strip())
            else:
                # Fallback to the previous, more complex regex if the simple one fails
                print("Simple regex failed, trying multi-line regex.")
                line_item_pattern_fallback = re.compile(
                    r'(SPN-[\w-]+)\s*(.*?)\s*(\d{2}/\d{2}/\d{4})\s*(\d{2}/\d{2}/\d{4})\s*([\d,.]+)\s*([\d,.]+)',
                    re.IGNORECASE | re.DOTALL
                )
                fallback_match = line_item_pattern_fallback.search(text)
                if fallback_match:
                    data["Item Code"] = fallback_match.group(1).strip()
                    data["Description"] = fallback_match.group(2).strip().replace('\n', ' ')
                    data["Start Date"] = fallback_match.group(3).strip()
                    data["End Date"] = fallback_match.group(4).strip()
                    data["Qty"] = re.sub(r'[^\d.]', '', fallback_match.group(5).strip())
                    data["Amount (INR)"] = re.sub(r'[^\d.]', '', fallback_match.group(6).strip())

    except Exception as e:
        print(f"An error occurred during extraction: {e}")
        return None
    
    return data

def save_to_excel(data, excel_path):
    """
    Saves data to an Excel file, handling both new files and appending to existing ones.
    """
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
            
            extracted_data = extract_data_from_pdf(pdf_path)
            
            if extracted_data and extracted_data.get("Invoice #"):
                success = save_to_excel(extracted_data, excel_path)
                
                if success:
                    print(f"✅ Extracted and saved: {file_name}")
                else:
                    print(f"❌ Failed to save data for: {file_name}")
            else:
                print(f"❌ Failed to extract data for: {file_name}")