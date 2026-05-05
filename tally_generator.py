import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from xml.etree.ElementTree import Element, SubElement, ElementTree
from datetime import datetime
import webbrowser

GITHUB_URL = "https://github.com/arjunbpar-lgtm"

def open_github(event=None):
    webbrowser.open(GITHUB_URL)

# ---------- XML GENERATION ----------
def create_xml(df, output_file):
    envelope = Element("ENVELOPE")

    header = SubElement(envelope, "HEADER")
    SubElement(header, "TALLYREQUEST").text = "Import Data"

    body = SubElement(envelope, "BODY")
    importdata = SubElement(body, "IMPORTDATA")
    requestdesc = SubElement(importdata, "REQUESTDESC")
    SubElement(requestdesc, "REPORTNAME").text = "Vouchers"

    requestdata = SubElement(importdata, "REQUESTDATA")

    for _, row in df.iterrows():
        tallymsg = SubElement(requestdata, "TALLYMESSAGE")
        tallymsg.set("xmlns:UDF", "TallyUDF")

        voucher = SubElement(tallymsg, "VOUCHER", VCHTYPE=str(row["VoucherType"]), ACTION="Create")

        # 1. DATE
        date_value = row["Date"]
        if pd.isna(date_value):
            raise Exception("Date is missing in Excel")

        if isinstance(date_value, pd.Timestamp):
            formatted_date = date_value.strftime("%Y%m%d")
        else:
            # Handle string or numeric safely
            date_str = str(date_value).strip()

            # Remove time if present
            if " " in date_str:
                date_str = date_str.split(" ")[0]

            # Convert YYYY-MM-DD → YYYYMMDD
            if "-" in date_str:
                parts = date_str.split("-")
                formatted_date = parts[0] + parts[1] + parts[2]
            else:
                formatted_date = date_str

        SubElement(voucher, "DATE").text = formatted_date

        # 2. REFERENCE
        ref_value = row["Reference"]
        reference = "" if pd.isna(ref_value) else str(ref_value)
        SubElement(voucher, "REFERENCE").text = reference

        # 3. VOUCHERTYPENAME
        SubElement(voucher, "VOUCHERTYPENAME").text = str(row["VoucherType"])

        # 4. NARRATION
        narration = "" if pd.isna(row["Narration"]) else str(row["Narration"])
        SubElement(voucher, "NARRATION").text = narration

        # 5. OTHER FIELDS
        SubElement(voucher, "OBJVIEW").text = "Accounting Voucher View"
        SubElement(voucher, "PERSISTEDVIEW").text = "Accounting Voucher View"
        SubElement(voucher, "ISINVOICE").text = "No"

        amount = float(row["Amount"])

        # Debit Entry
        debit_entry = SubElement(voucher, "LEDGERENTRIES.LIST")
        SubElement(debit_entry, "LEDGERNAME").text = str(row["DebitLedger"])
        SubElement(debit_entry, "ISDEEMEDPOSITIVE").text = "Yes"
        SubElement(debit_entry, "AMOUNT").text = str(-amount)

        # Credit Entry
        credit_entry = SubElement(voucher, "LEDGERENTRIES.LIST")
        SubElement(credit_entry, "LEDGERNAME").text = str(row["CreditLedger"])
        SubElement(credit_entry, "ISDEEMEDPOSITIVE").text = "No"
        SubElement(credit_entry, "AMOUNT").text = str(amount)

    tree = ElementTree(envelope)
    tree.write(output_file, encoding="utf-8", xml_declaration=True)


# ---------- TEMPLATE DOWNLOAD ----------
def download_template():
    file_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel Files", "*.xlsx")])
    if not file_path:
        return

    # Updated columns with Reference at the second position
    df = pd.DataFrame(columns=[
        "Date", "Reference", "VoucherType", "DebitLedger",
        "CreditLedger", "Amount", "Narration"
    ])

    df.to_excel(file_path, index=False)
    messagebox.showinfo("Success", "Template downloaded successfully.")


# ---------- PROCESS FILE ----------
def process_file():
    file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
    if not file_path:
        return

    try:
        df = pd.read_excel(file_path)

        # Strict validation of column order and existence
        required_cols = ["Date", "Reference", "VoucherType", "DebitLedger",
                         "CreditLedger", "Amount", "Narration"]

        for col in required_cols:
            if col not in df.columns:
                raise Exception(f"Missing column: {col}")

        output_file = filedialog.asksaveasfilename(defaultextension=".xml",
                                                   filetypes=[("XML Files", "*.xml")])

        if not output_file:
            return

        create_xml(df, output_file)

        messagebox.showinfo("Success", "XML generated successfully!")

    except Exception as e:
        messagebox.showerror("Error", str(e))


# ---------- HELP DIALOG ----------
def show_help():
    help_text = """
Tally XML Generator - How to Use

1. Download Excel Template
2. Fill the data:

Columns:
- Date (YYYYMMDD)
- Reference
- VoucherType (Journal)
- DebitLedger
- CreditLedger
- Amount
- Narration

3. Upload the Excel file
4. Click Generate XML
5. Import XML into Tally

Important:
- Ledger names must match Tally exactly
- Date must be YYYYMMDD
- Do not leave required fields empty

GitHub:
https://github.com/arjunbpar-lgtm
"""

    messagebox.showinfo("Help / Instructions", help_text)


# ---------- UI ----------
root = tk.Tk()
root.title("Tally XML Generator")
root.geometry("500x300")
root.resizable(False, False)

title = tk.Label(root, text="Tally XML Generator", font=("Arial", 16, "bold"))
title.pack(pady=10)

subtitle = tk.Label(root, text="Excel → Tally XML Converter", font=("Arial", 10))
subtitle.pack(pady=5)

tk.Button(root, text="Download Excel Template", command=download_template, width=35).pack(pady=5)
tk.Button(root, text="Upload Excel & Generate XML", command=process_file, width=35).pack(pady=5)
tk.Button(root, text="Help / How to Use", command=show_help, width=35).pack(pady=5)

footer_frame = tk.Frame(root)
footer_frame.pack(side="bottom", pady=10)

version_label = tk.Label(footer_frame, text="Version 1.0", font=("Arial", 8))
version_label.pack(side="left", padx=5)

github_label = tk.Label(
    footer_frame,
    text="GitHub Repo",
    fg="blue",
    cursor="hand2",
    font=("Arial", 8, "underline")
)
github_label.pack(side="left", padx=5)

github_label.bind("<Button-1>", open_github)

root.mainloop()
