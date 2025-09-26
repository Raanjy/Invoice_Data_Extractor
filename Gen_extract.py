"""
Invoice Data Extractor (Robust)
- Header label-aware regex extraction
- Table extraction (pdfplumber) with flexible headers
- Fallback heuristic: ItemCode regex (SPN-..., FP-..., etc.) with a new, robust multi-step process to handle unstructured text.
- Multi-item row splitting (e.g. "SPN-3101-L ... SPN-4513-F ...")
- OCR fallback (pytesseract + pdf2image) if no selectable text
- Editable Preview UI for header + line items
- Append rows to Excel (openpyxl)
- Added: Show Raw Text and Show Parsed JSON popups
"""

import os
import re
import sys
import json
import pdfplumber
from openpyxl import Workbook, load_workbook
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

# Optional OCR
try:
    import pytesseract
    from pdf2image import convert_from_path
    OCR_AVAILABLE = True
except Exception:
    OCR_AVAILABLE = False


# ----------------------------- CONFIG ---------------------------------
COLUMNS = [
    "Invoice #", "Invoice Date", "PO #",
    "Item Code", "Description", "Start Date", "End Date", "Qty", "Amount (INR)",
    "Bill To", "Ship To", "Sales Rep", "Payment Terms", "SourceFile"
]


# ----------------------------- HELPERS --------------------------------
def first_match(text, patterns):
    for p in patterns:
        m = re.search(p, text, re.IGNORECASE | re.DOTALL)
        if m:
            return (m.group(1) or "").strip().replace("\n", " ")
    return ""


def ensure_excel_with_headers(path, columns=COLUMNS):
    if not os.path.exists(path):
        dirname = os.path.dirname(path)
        if dirname and not os.path.exists(dirname):
            os.makedirs(dirname, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "Invoices"
        ws.append(columns)
        wb.save(path)


def append_rows_to_excel(rows, path, columns=COLUMNS):
    if not rows:
        return False, "No rows to append."
    ensure_excel_with_headers(path, columns)
    wb = load_workbook(path)
    if "Invoices" not in wb.sheetnames:
        ws = wb.create_sheet("Invoices")
        ws.append(columns)
    else:
        ws = wb["Invoices"]
    for r in rows:
        row_values = [r.get(col, "") for col in columns]
        ws.append(row_values)
    wb.save(path)
    return True, f"Appended {len(rows)} row(s)."


# -------------------- TEXT / OCR EXTRACTION --------------------------
def extract_text_with_fallback(pdf_path):
    full_text = ""
    ocr_used = False
    try:
        with pdfplumber.open(pdf_path) as pdf:
            texts = []
            for page in pdf.pages:
                pt = page.extract_text() or ""
                texts.append(pt)
            full_text = "\n".join(texts).strip()

            if (not full_text or len(full_text) < 20) and OCR_AVAILABLE:
                ocr_used = True
                images = convert_from_path(pdf_path)
                full_text = "\n".join(pytesseract.image_to_string(img) for img in images)
    except Exception:
        if OCR_AVAILABLE:
            ocr_used = True
            images = convert_from_path(pdf_path)
            full_text = "\n".join(pytesseract.image_to_string(img) for img in images)
        else:
            raise
    return full_text, ocr_used


# -------------------- HEADER EXTRACTION ------------------------------
def extract_header_fields(full_text):
    header = {}

    invoice_no_patterns = [
        r"Invoice\s*#\s*[:\-]?\s*([A-Za-z0-9\/\-\._]+)",
        r"Invoice\s*No\.?\s*[:\-]?\s*([A-Za-z0-9\/\-\._]+)",
    ]
    invoice_date_patterns = [
        r"Invoice\s*Date\s*[:\-]?\s*([0-9]{1,2}[\/\-\.][0-9]{1,2}[\/\-\.][0-9]{2,4})",
        r"Date\s*[:\-]?\s*([0-9]{1,2}[\/\-\.][0-9]{1,2}[\/\-\.][0-9]{2,4})",
    ]
    po_patterns = [
        r"P\.?O\.?\s*#?\s*[:\-]?\s*([A-Za-z0-9\/\-\._]+)",
    ]
    billto_patterns = [
        r"Bill\s*To\s*[:\-]?\s*(.+?)(?=(Ship\s*To|Invoice|PO|Item|Total))",
    ]
    shipto_patterns = [
        r"Ship\s*To\s*[:\-]?\s*(.+?)(?=(Invoice|PO|Item|Total))",
    ]

    header["Invoice #"] = first_match(full_text, invoice_no_patterns)
    header["Invoice Date"] = first_match(full_text, invoice_date_patterns)
    header["PO #"] = first_match(full_text, po_patterns)
    header["Bill To"] = first_match(full_text, billto_patterns)
    header["Ship To"] = first_match(full_text, shipto_patterns)
    header["Sales Rep"] = first_match(full_text, [r"Sales Rep\s*:\s*(.*?)(?=\s+Payment Terms|$)"])
    header["Payment Terms"] = first_match(full_text, [r"Payment Terms\s*:\s*(.*?)(?=\s+Remarks|Bill TO|$)"])

    for k, v in header.items():
        header[k] = re.sub(r"\s{2,}", " ", v).strip()
    return header


# -------------------- ITEM EXTRACTION -------------------------------
def split_multi_item_row(item):
    """
    Splits a row if it contains multiple Item Codes and corresponding values.
    Example: "SPN-3101-L ... SPN-4513-F ..." becomes two rows.
    """
    item_code_text = item.get("Item Code", "")
    if not item_code_text:
        return [item]

    # Find all item codes (SPN-..., FP-..., etc.)
    codes = re.findall(
        r"(SPN-\w+-\w+|FP-\S+|IMANS|Creo\s+Design\s+Essentials|\bThingWorx\s+Connected\s+PLM|\bIMANS\s+Host\s+Windchill\s+PLM)",
        item_code_text, flags=re.IGNORECASE)

    if len(codes) <= 1:
        return [item]

    # Split other fields by whitespace (preserve number of tokens)
    start_dates = item.get("Start Date", "").split()
    end_dates = item.get("End Date", "").split()
    qtys = item.get("Qty", "").split()
    amounts = item.get("Amount (INR)", "").split()

    rows = []
    for i, code in enumerate(codes):
        rows.append({
            **item,
            "Item Code": code.strip(),
            "Start Date": start_dates[i] if i < len(start_dates) else "",
            "End Date": end_dates[i] if i < len(end_dates) else "",
            "Qty": qtys[i] if i < len(qtys) else "",
            "Amount (INR)": amounts[i] if i < len(amounts) else ""
        })
    return rows


def extract_items_with_pdfplumber(pdf_path):
    items = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    if not table or not table[0]:
                        continue
                    headers = [str(h).replace("\n", " ").strip().lower() if h else "" for h in table[0]]

                    # Flexible header mapping
                    mapping = {}
                    for i, h in enumerate(headers):
                        if "item" in h and ("code" in h or "no" in h or "number" in h):
                            mapping["Item Code"] = i
                        elif "desc" in h or "detail" in h or "narration" in h:
                            mapping["Description"] = i
                        elif "start" in h:
                            mapping["Start Date"] = i
                        elif "end" in h:
                            mapping["End Date"] = i
                        elif "qty" in h or "quantity" in h:
                            mapping["Qty"] = i
                        elif "amount" in h or "value" in h:
                            mapping["Amount (INR)"] = i

                    if not mapping:
                        continue

                    for row in table[1:]:
                        if not any(row):
                            continue
                        vals = [str(x).replace("\n", " ").strip() if x else "" for x in row]

                        item = {
                            "Item Code": vals[mapping.get("Item Code")] if "Item Code" in mapping else "",
                            "Description": vals[mapping.get("Description")] if "Description" in mapping else "",
                            "Start Date": vals[mapping.get("Start Date")] if "Start Date" in mapping else "",
                            "End Date": vals[mapping.get("End Date")] if "End Date" in mapping else "",
                            "Qty": vals[mapping.get("Qty")] if "Qty" in mapping else "",
                            "Amount (INR)": vals[mapping.get("Amount (INR)")] if "Amount (INR)" in mapping else ""
                        }

                        # Split multi-item rows
                        items.extend(split_multi_item_row(item))
    except Exception:
        pass
    return items


def extract_items_heuristic(full_text):
    """
    Extracts line items from text using a robust, multi-step process.
    This is designed to handle jumbled and unstructured text by anchoring on
    the Item Code and then sequentially extracting other fields.
    """
    items = []
    lines = full_text.split('\n')

    # Regex to find all Item Codes (flexible list)
    item_code_re = re.compile(
        r"(SPN-\w+-\w+|FP-\S+|IMANS|Creo\s+Design\s+Essentials|\bThingWorx\s+Connected\s+PLM|\bIMANS\s+Host\s+Windchill\s+PLM)",
        re.IGNORECASE)

    date_re = re.compile(r"\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}")
    amount_re = re.compile(r"[\d,]+\.\d{2}")
    qty_re = re.compile(r"\b\d+\b")

    for i, line in enumerate(lines):
        item_code_match = item_code_re.search(line)
        if item_code_match:
            item_code = item_code_match.group(0).strip()

            # Start a new item
            current_item = {"Item Code": item_code}

            # Extract info from the rest of the current line
            remaining_text = line[item_code_match.end():].strip()

            # Extract description by looking for a description-like phrase before the first numeric value
            description = ""
            desc_end_match = re.search(r"(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}|[\d,]+\.\d{2}|\b\d+\b)", remaining_text)

            if desc_end_match:
                description = remaining_text[:desc_end_match.start()].strip()
                remaining_text = remaining_text[desc_end_match.start():].strip()

            # If no description found, append remaining text to item code
            if not description and remaining_text:
                current_item["Item Code"] += " " + remaining_text
                current_item["Description"] = ""
                remaining_text = ""
            else:
                current_item["Description"] = description

            # Extract dates, amount, and quantity from the remaining text
            start_date_match = date_re.search(remaining_text)
            if start_date_match:
                current_item["Start Date"] = start_date_match.group(0)
                remaining_text = remaining_text.replace(start_date_match.group(0), '', 1).strip()

            end_date_match = date_re.search(remaining_text)
            if end_date_match:
                current_item["End Date"] = end_date_match.group(0)
                remaining_text = remaining_text.replace(end_date_match.group(0), '', 1).strip()

            amount_match = amount_re.search(remaining_text)
            if amount_match:
                current_item["Amount (INR)"] = amount_match.group(0).replace(",", "")
                remaining_text = remaining_text.replace(amount_match.group(0), '', 1).strip()

            qty_match = qty_re.search(remaining_text)
            if qty_match:
                current_item["Qty"] = qty_match.group(0)
                remaining_text = remaining_text.replace(qty_match.group(0), '', 1).strip()

            # Append the extracted item
            if any(current_item.values()):
                items.append(current_item)

    # Split multi-item rows that might still exist
    all_items = []
    for item in items:
        all_items.extend(split_multi_item_row(item))

    return all_items


# -------------------- FULL EXTRACTION PIPELINE -----------------------
def extract_invoice(pdf_path):
    full_text, ocr_used = extract_text_with_fallback(pdf_path)
    header = extract_header_fields(full_text)

    items = extract_items_with_pdfplumber(pdf_path)
    if not items:
        # fallback heuristic if table extraction didn't find items
        items = extract_items_heuristic(full_text)

    for it in items:
        it["SourceFile"] = os.path.basename(pdf_path)
    return header, items, ocr_used, full_text


# -------------------- PREVIEW & EDIT UI ------------------------------
def preview_and_edit(header, items, excel_path, root, full_text):
    root.deiconify()  # Make window visible
    root.title("Preview & Edit Extracted Data")
    root.geometry("1200x700")

    # HEADER
    header_frame = tk.Frame(root, padx=8, pady=6)
    header_frame.pack(fill="x")

    hdr_labels = ["Invoice #", "Invoice Date", "PO #", "Bill To", "Ship To", "Sales Rep", "Payment Terms"]
    header_vars = {}
    for i, lab in enumerate(hdr_labels):
        tk.Label(header_frame, text=lab + ":", anchor="w", width=15).grid(row=i, column=0, sticky="w", pady=2)
        ent = tk.Entry(header_frame, width=90)
        ent.insert(0, str(header.get(lab, "")))
        ent.grid(row=i, column=1, sticky="w", pady=2)
        header_vars[lab] = ent

    # --- NEW BUTTONS: Show Raw Text + Show Parsed JSON (placed between header and items) ---
    btn_frame = tk.Frame(root, pady=4)
    btn_frame.pack(fill="x")

    def show_raw_text():
        win = tk.Toplevel(root)
        win.title("Raw Extracted Text")
        txt = scrolledtext.ScrolledText(win, wrap="word", width=120, height=30)
        txt.insert("1.0", full_text)
        txt.configure(state="normal")
        txt.pack(fill="both", expand=True)

    def show_parsed_json():
        win = tk.Toplevel(root)
        win.title("Parsed JSON")
        parsed = {"header": header, "items": items}
        txt = scrolledtext.ScrolledText(win, wrap="word", width=120, height=30)
        txt.insert("1.0", json.dumps(parsed, indent=2))
        txt.configure(state="normal")
        txt.pack(fill="both", expand=True)

    tk.Button(btn_frame, text="Show Raw Text", command=show_raw_text, bg="#4682b4", fg="white").pack(side="left", padx=4)
    tk.Button(btn_frame, text="Show Parsed JSON", command=show_parsed_json, bg="#6a5acd", fg="white").pack(side="left", padx=4)

    # ITEMS
    frame_outer = tk.Frame(root)
    frame_outer.pack(fill="both", expand=True, padx=8, pady=6)
    canvas = tk.Canvas(frame_outer)
    vsb = tk.Scrollbar(frame_outer, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)
    inner = tk.Frame(canvas)
    canvas.create_window((0, 0), window=inner, anchor="nw")

    item_cols = ["Item Code", "Description", "Start Date", "End Date", "Qty", "Amount (INR)"]

    for c, col in enumerate(item_cols):
        tk.Label(inner, text=col, bg="#d9d9d9", relief="raised", width=20).grid(row=0, column=c)

    item_entries = []
    for r, it in enumerate(items, start=1):
        row_widgets = []
        for c, col in enumerate(item_cols):
            e = tk.Entry(inner, width=25)
            e.insert(0, str(it.get(col, "")))
            e.grid(row=r, column=c, padx=1, pady=1)
            row_widgets.append(e)
        item_entries.append(row_widgets)

    def on_config(event):
        canvas.configure(scrollregion=canvas.bbox("all"))
    inner.bind("<Configure>", on_config)

    def on_save():
        hdr = {k: v.get() for k, v in header_vars.items()}
        rows = []
        for row_widgets in item_entries:
            item_row = {col: row_widgets[i].get() for i, col in enumerate(item_cols)}
            if not item_row["Item Code"] and not item_row["Description"]:
                continue
            row_dict = {**hdr, **item_row, "SourceFile": items[0].get("SourceFile", "")}
            rows.append(row_dict)

        if not rows:
            messagebox.showwarning("No rows", "No items to save.")
            return
        ok, msg = append_rows_to_excel(rows, excel_path)
        messagebox.showinfo("Saved", msg) if ok else messagebox.showerror("Error", msg)
        root.destroy()

    tk.Button(root, text="Save to Excel", bg="#2e8b57", fg="white", command=on_save).pack(pady=6)
    root.protocol("WM_DELETE_WINDOW", lambda: root.destroy())
    root.mainloop()


# -------------------- MAIN -------------------------------------------
def main():
    tk_root = tk.Tk()
    tk_root.withdraw()
    pdf_path = filedialog.askopenfilename(title="Select Invoice PDF", filetypes=[("PDF files", "*.pdf")])

    if not pdf_path:
        tk_root.destroy()
        return

    # Automatically generate a suggested Excel filename based on the PDF name
    pdf_dir, pdf_filename = os.path.split(pdf_path)
    excel_filename = os.path.splitext(pdf_filename)[0] + ".xlsx"

    excel_path = filedialog.asksaveasfilename(
        title="Select Excel File",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
        initialfile=excel_filename,
        initialdir=pdf_dir
    )

    if not excel_path:
        tk_root.destroy()
        return

    try:
        header, items, ocr_used, full_text = extract_invoice(pdf_path)
    except Exception as e:
        messagebox.showerror("Extraction Error", str(e))
        tk_root.destroy()
        return

    if not items:
        messagebox.showwarning("No Items Found", "No line items could be extracted.")
        tk_root.destroy()
        return

    preview_and_edit(header, items, excel_path, tk_root, full_text)


if __name__ == "__main__":
    main()
