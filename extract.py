import pdfplumber
import pandas as pd
import os
import re
import sys

def extract_invoice_data(pdf_path):
    """Extracts invoice details from a single PDF."""
    data = {
        "File": os.path.basename(pdf_path),
        "Invoice #": None,
        "Invoice Date": None,
        "Item Code": None,
        "Start Date": None,
        "End Date": None,
        "Amount": None
    }

    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages:
                text += page.extract_text() or ""

        # --- Regex Patterns (make them flexible) ---
        invoice_no_match = re.search(r"(Invoice\s*No\.?|Invoice\s*#)\s*[:\-]?\s*([A-Za-z0-9\-\/]+)", text, re.IGNORECASE)
        date_match = re.search(r"(Invoice\s*Date|Date)\s*[:\-]?\s*([\d]{1,2}[\/\.\-][\d]{1,2}[\/\.\-][\d]{2,4})", text, re.IGNORECASE)
        item_code_match = re.search(r"(Item\s*Code|Code)\s*[:\-]?\s*([A-Za-z0-9\-]+)", text, re.IGNORECASE)
        start_date_match = re.search(r"(Start\s*Date)\s*[:\-]?\s*([\d]{1,2}[\/\.\-][\d]{1,2}[\/\.\-][\d]{2,4})", text, re.IGNORECASE)
        end_date_match = re.search(r"(End\s*Date)\s*[:\-]?\s*([\d]{1,2}[\/\.\-][\d]{1,2}[\/\.\-][\d]{2,4})", text, re.IGNORECASE)
        amount_match = re.search(r"(Total\s*Amount|Grand\s*Total|Amount\s*Payable)\s*[:\-]?\s*([₹\$\d,\.]+)", text, re.IGNORECASE)

        # --- Assign values ---
        if invoice_no_match:
            data["Invoice #"] = invoice_no_match.group(2)
        if date_match:
            data["Invoice Date"] = date_match.group(2)
        if item_code_match:
            data["Item Code"] = item_code_match.group(2)
        if start_date_match:
            data["Start Date"] = start_date_match.group(2)
        if end_date_match:
            data["End Date"] = end_date_match.group(2)
        if amount_match:
            data["Amount"] = amount_match.group(2)

    except Exception as e:
        print(f"⚠️ Error processing {pdf_path}: {e}")

    return data


def process_invoices(folder_path, excel_output):
    """Processes all invoices in a folder and saves to Excel."""
    results = []

    for file in os.listdir(folder_path):
        if file.endswith(".pdf"):
            pdf_path = os.path.join(folder_path, file)
            print(f"📄 Processing {file}...")
            invoice_data = extract_invoice_data(pdf_path)
            results.append(invoice_data)

    # Save results to Excel
    df = pd.DataFrame(results)
    df.to_excel(excel_output, index=False)
    print(f"\n✅ Extraction complete! Data saved to: {excel_output}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("⚠️ Please provide a folder path. Example:\npython extract.py Invoices")
        sys.exit(1)

    folder = sys.argv[1]
    output_file = "Extracted_Invoices.xlsx"
    process_invoices(folder, output_file)
