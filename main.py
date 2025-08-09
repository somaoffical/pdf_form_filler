"""
PDF Form Filler Automation Tool
Author: Soma
Description: GUI-based tool to fill PDF forms using Excel data.
"""
import os
import sys
import time
import datetime
import argparse
import tkinter as tk
from tkinter import filedialog
from openpyxl import load_workbook
from pdfrw import PdfReader, PdfWriter, PageMerge
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

# === SECURITY CONFIGURATION ===
MAX_ATTEMPTS = 3
PASSWORD = "123*321"

def authenticate():
    for attempt in range(1, MAX_ATTEMPTS + 1):
        entered = input(f"🔐 Enter password (Attempt {attempt}/{MAX_ATTEMPTS}): ")
        if entered == PASSWORD:
            print("✅ Access granted.\n")
            return True
        else:
            print("❌ Incorrect password.")
    return False

def self_destruct():
    script_path = os.path.abspath(sys.argv[0])
    print("💥 Incorrect password 3 times. Program will delete in 5 seconds...")
    time.sleep(5)
    try:
        os.remove(script_path)
        print(f"🧨 Program deleted: {script_path}")
    except Exception as e:
        print(f"⚠️ Failed to delete script: {e}")
    sys.exit()

# === FIELD COORDINATES ===
FIELD_COORDS = {
    'Application Date': (139, 643),
    'First Name': (139, 617),
    'Middle Name': (345, 617),
    'Last Name': (490, 617),
    'Badge / Emp. Nos': (139, 590),
    'Nationality': (345, 590),
    'Contact No': (490, 590),
    'Designation / Title': (139, 564),
    'Discipline / Class': (345, 564),
    'Craft Code': (370, 595),
    'RLIC Pass Validity': (139, 538),
    'Qatar ID (QID)': (345, 538),
    'QID/ Validity': (490, 538),
    'Passport No': (139, 512),
    'Passport Validity': (345, 512),
    'Qatar Driving License Validity': (370, 495),
    'Date of Birth': (139, 486),
    'Age': (345, 486),
    'Gender': (490, 486),
    'Emergency Contact Person': (130, 420),
    'Contact Nos': (370, 420),
    'Local Address': (130, 395),
    'New and In-Experience Worker (NIW)': (200, 434)
}

# === FIELD MAPPING ===
FIELD_MAP = {
    'Application Date': lambda row: datetime.date.today().strftime('%d-%m-%Y'),
    'First Name': 'F.NAME',
    'Middle Name': 'M.NAME',
    'Last Name': 'L.NAME',
    'Badge / Emp. Nos': 'FTW EMP NO',
    'Nationality': 'NATIONALITY',
    'Contact No': 'MOBILE NO.',
    'Designation / Title': 'TROONOTE TRADE',
    'Discipline / Class': 'CADRE',
    'Craft Code': 'CRAFT CODE',
    'RLIC Pass Validity': lambda row: row.get('RLIC Validity').strftime('%d-%m-%Y') if isinstance(row.get('RLIC Validity'), datetime.date) else row.get('RLIC Validity', ''),
    'Qatar ID (QID)': 'QID/VISA NO.',
    'QID/ Validity': lambda row: row.get('QID/VISA EXP').strftime('%d-%m-%Y') if isinstance(row.get('QID/VISA EXP'), datetime.date) else row.get('QID/VISA EXP', ''),
    'Passport No': 'PASSPORT NO.',
    'Passport Validity': lambda row: row.get('PP EXPIRY DATE').strftime('%d-%m-%Y') if isinstance(row.get('PP EXPIRY DATE'), datetime.date) else row.get('PP EXPIRY DATE', ''),
    'Qatar Driving License Validity': lambda row: row.get('DRIVING LICENSE EXPIRY').strftime('%d-%m-%Y') if isinstance(row.get('DRIVING LICENSE EXPIRY'), datetime.date) else row.get('DRIVING LICENSE EXPIRY', ''),
    'Date of Birth': lambda row: row.get('DATE OF BIRTH').strftime('%d-%m-%Y') if isinstance(row.get('DATE OF BIRTH'), datetime.date) else row.get('DATE OF BIRTH', ''),
    'Age': 'AGE',
    'Gender': 'Gender:',
    'Emergency Contact Person': 'EMERGENCY CONTACT',
    'Contact Nos': 'EMERGENCY MOBILE',
    'Local Address': 'LOCAL ADDRESS',
    'New and In-Experience Worker (NIW)': 'New and In-Experience Worker (NIW):'
}

# === USER INPUT ===
def select_file(title, filetypes):
    root = tk.Tk()
    root.withdraw()
    return filedialog.askopenfilename(title=title, filetypes=filetypes)

def get_user_inputs():
    excel_path = select_file("Select Excel File", [("Excel Files", "*.xlsx")])
    pdf_template_path = select_file("Select PDF Template", [("PDF Files", "*.pdf")])
    output_folder = filedialog.askdirectory(title="Select Output Folder")

    if not excel_path or not pdf_template_path or not output_folder:
        print("❌ Missing input. Exiting.")
        sys.exit()

    return excel_path, pdf_template_path, output_folder

# === DATA PROCESSING ===
def read_excel_data(path):
    wb = load_workbook(path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    data_rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        data = dict(zip(headers, row))
        if data.get('FTW EMP NO'):
            data_rows.append(data)
    print(f"📄 Loaded {len(data_rows)} rows from Excel.")
    return data_rows

def create_overlay(data, overlay_path):
    c = canvas.Canvas(overlay_path, pagesize=A4)
    c.setFont("Helvetica", 10)

    for field, (x, y) in FIELD_COORDS.items():
        source = FIELD_MAP[field]
        value = source(data) if callable(source) else data.get(source, '')
        if value is None:
            value = ''
        c.drawString(x, y, str(value))

    c.showPage()
    c.save()

def merge_overlay(template_path, overlay_path, output_path):
    base_pdf = PdfReader(template_path)
    overlay_pdf = PdfReader(overlay_path)

    if len(base_pdf.pages) >= 1 and len(overlay_pdf.pages) >= 1:
        PageMerge(base_pdf.pages[0]).add(overlay_pdf.pages[0]).render()

    writer = PdfWriter()
    for page in base_pdf.pages:
        writer.addpage(page)
    writer.write(output_path)

# === MAIN EXECUTION ===
def main():
    args = argparse.ArgumentParser()
    args.add_argument("--secure", action="store_true", help="Enable password protection")
    parsed = args.parse_args()

    if parsed.secure and not authenticate():
        self_destruct()

    excel_path, pdf_template_path, output_folder = get_user_inputs()
    data_rows = read_excel_data(excel_path)

    for data in data_rows:
        emp_no = str(data.get('FTW EMP NO')).strip()
        if not emp_no:
            continue

        overlay_path = os.path.join(output_folder, f"{emp_no}_overlay.pdf")
        output_path = os.path.join(output_folder, f"{emp_no}.pdf")

        create_overlay(data, overlay_path)
        merge_overlay(pdf_template_path, overlay_path, output_path)

        os.remove(overlay_path)
        print(f"✅ Saved: {output_path}")

    print("\n🎯 All forms generated with aligned data.")

if __name__ == "__main__":
    main()