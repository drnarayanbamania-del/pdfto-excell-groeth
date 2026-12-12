#!/usr/bin/env python3
"""
PDF to Excel Updater - Standalone Single File Version
======================================================
All-in-one file: PDF parsing + Excel updating + GUI
No external dependencies beyond stdlib + pdfplumber + openpyxl

Usage:
    python pdf_to_excel_standalone.py [pdf_file] [excel_file] [output_file]
    python pdf_to_excel_standalone.py          # Launch GUI
"""

import sys
import os
import re
import threading
from pathlib import Path
from datetime import datetime

# Optional imports - handle gracefully
try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext
    TKINTER_AVAILABLE = True
except ImportError:
    TKINTER_AVAILABLE = False


# ============================================================
# CORE LOGIC: PDF Parsing
# ============================================================
def parse_pdf_growth_records(pdf_path):
    """Parse growth record PDF and return list of children with weight/height."""
    if not pdfplumber:
        raise RuntimeError("pdfplumber not installed. Run: pip install pdfplumber")

    children = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            for line in text.split('\n'):
                match = re.match(
                    r'^(\d+)\s+(.+?)\s+Children\([^)]+\)\s+(.+?)\s+(\d{2}/\d{2}/\d{4})\s+([MF])\s+(\S+)\s+([\d.]+)\s+([\d.]+)\s+\d{2}/\d{2}/\d{4}',
                    line
                )
                if match:
                    sno = int(match.group(1))
                    name = match.group(2).strip()
                    mother = match.group(3).strip()
                    dob = match.group(4)  # DD/MM/YYYY
                    gender = match.group(5)
                    category = match.group(6)
                    weight = float(match.group(7))
                    height = float(match.group(8))
                    d, m, y = dob.split('/')
                    dob_iso = f"{y}-{m}-{d}"
                    children.append({
                        'sno': sno, 'name': name, 'mother': mother,
                        'dob': dob, 'dob_iso': dob_iso, 'gender': gender,
                        'category': category, 'weight': weight, 'height': height
                    })
    return children


def normalize(text):
    if not text:
        return ''
    return text.lower().strip().replace('.', '').replace('  ', ' ')


# ============================================================
# CORE LOGIC: Excel Updating
# ============================================================
def update_excel_with_pdf_data(pdf_path, excel_path, output_path=None):
    """Main function to update Excel with PDF data."""
    pdf_children = parse_pdf_growth_records(pdf_path)
    pdf_by_dob = {}
    for c in pdf_children:
        pdf_by_dob.setdefault(c['dob_iso'], []).append(c)

    if not load_workbook:
        raise RuntimeError("openpyxl not installed. Run: pip install openpyxl")

    wb = load_workbook(excel_path)
    # Find data sheet
    sheet_name = None
    for name in wb.sheetnames:
        if 'student' in name.lower() or 'school' in name.lower():
            sheet_name = name
            break
    if not sheet_name:
        sheet_name = wb.sheetnames[0]
    ws = wb[sheet_name]

    # Find header row
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=5, values_only=False):
        for cell in row:
            if cell.value and str(cell.value).strip().upper() in ('SN', 'S.NO', 'SNO'):
                header_row = cell.row
                break
        if header_row:
            break
    if not header_row:
        header_row = 3

    # Find columns
    col_map = {}
    for cell in ws[header_row]:
        if cell.value:
            val = str(cell.value).strip().lower()
            if 'name' in val and 'child' in val:
                col_map['name'] = cell.column
            elif 'dob' in val or 'date of birth' in val:
                col_map['dob'] = cell.column
            elif 'mother' in val:
                col_map['mother'] = cell.column
            elif 'weight' in val:
                col_map['weight'] = cell.column
            elif 'height' in val or 'length' in val:
                col_map['height'] = cell.column

    col_map.setdefault('name', 3)
    col_map.setdefault('dob', 5)
    col_map.setdefault('mother', 22)
    col_map.setdefault('weight', 10)
    col_map.setdefault('height', 11)

    # Match and update
    matched = 0
    not_matched = []
    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=False):
        sn_cell = row[0]
        if sn_cell.value is None or not isinstance(sn_cell.value, (int, float)):
            continue
        row_idx = sn_cell.row
        excel_name = ws.cell(row=row_idx, column=col_map['name']).value
        excel_dob = ws.cell(row=row_idx, column=col_map['dob']).value
        excel_mother = ws.cell(row=row_idx, column=col_map['mother']).value

        dob_iso = excel_dob.strftime('%Y-%m-%d') if hasattr(excel_dob, 'strftime') else str(excel_dob or '')
        pdf_child = None
        candidates = pdf_by_dob.get(dob_iso, [])

        if len(candidates) == 1:
            pdf_child = candidates[0]
        elif len(candidates) > 1:
            for c in candidates:
                if normalize(excel_name) == normalize(c['name']):
                    pdf_child = c; break
            if not pdf_child and excel_mother:
                for c in candidates:
                    if normalize(excel_mother) == normalize(c['mother']):
                        pdf_child = c; break
            if not pdf_child:
                for c in candidates:
                    if normalize(excel_name) in normalize(c['name']) or normalize(c['name']) in normalize(excel_name):
                        pdf_child = c; break
                if not pdf_child and excel_mother:
                    for c in candidates:
                        if normalize(excel_mother) in normalize(c['mother']) or normalize(c['mother']) in normalize(excel_mother):
                            pdf_child = c; break

        if pdf_child:
            ws.cell(row=row_idx, column=col_map['weight'], value=pdf_child['weight'])
            ws.cell(row=row_idx, column=col_map['height'], value=pdf_child['height'])
            matched += 1
        else:
            not_matched.append({'row': row_idx, 'name': excel_name, 'dob': dob_iso, 'mother': excel_mother})

    if output_path is None:
        output_path = str(Path(excel_path).with_stem(Path(excel_path).stem + '_updated'))
    wb.save(output_path)
    return output_path, matched, not_matched


# ============================================================
# GUI
# ============================================================
def launch_gui():
    if not TKINTER_AVAILABLE:
        print("ERROR: tkinter not available. Install python3-tk or use command line.")
        sys.exit(1)

    root = tk.Tk()
    root.title("PDF to Excel Updater - Growth Records")
    root.geometry("780x620")
    root.minsize(740, 580)

    pdf_path = [None]
    excel_path = [None]
    output_path = [None]

    def log(msg):
        log_text.insert(tk.END, msg + "\n")
        log_text.see(tk.END)
        root.update_idletasks()

    def select_pdf():
        path = filedialog.askopenfilename(title="Select Growth Record PDF", filetypes=[("PDF", "*.pdf"), ("All", "*.*")])
        if path:
            pdf_path[0] = path
            pdf_label.config(text=os.path.basename(path), fg="black")

    def select_excel():
        path = filedialog.askopenfilename(title="Select Screening Excel", filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
        if path:
            excel_path[0] = path
            excel_label.config(text=os.path.basename(path), fg="black")

    def select_output():
        path = filedialog.asksaveasfilename(title="Save Updated Excel As", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        if path:
            output_path[0] = path
            out_label.config(text=os.path.basename(path), fg="black")

    def process():
        if not pdf_path[0] or not excel_path[0]:
            messagebox.showerror("Error", "Please select both PDF and Excel files!")
            return
        log_text.delete(1.0, tk.END)
        log("Starting...")

        def run():
            try:
                out, matched, not_matched = update_excel_with_pdf_data(pdf_path[0], excel_path[0], output_path[0])
                root.after(0, lambda: log(f"\n✅ Success! Matched: {matched}, Not matched: {len(not_matched)}"))
                root.after(0, lambda: log(f"Saved to: {out}"))
                root.after(0, lambda: messagebox.showinfo("Done", f"Updated Excel saved to:\n{out}\n\nMatched: {matched}\nNot matched: {len(not_matched)}"))
            except Exception as e:
                root.after(0, lambda: log(f"\n❌ Error: {e}"))
                root.after(0, lambda: messagebox.showerror("Error", str(e)))

        threading.Thread(target=run, daemon=True).start()

    # UI Layout
    tk.Label(root, text="📄 PDF Growth Records → 📊 Excel Screening Data", font=("Segoe UI", 14, "bold")).pack(pady=15)

    for title, var, cmd, color in [
        ("Step 1: Select Growth Record PDF", pdf_path, select_pdf, "#4CAF50"),
        ("Step 2: Select Screening Excel", excel_path, select_excel, "#2196F3"),
        ("Step 3: Output File (optional)", output_path, select_output, "#FF9800"),
    ]:
        f = tk.LabelFrame(root, text=title, padx=10, pady=10)
        f.pack(fill=tk.X, padx=20, pady=5)
        lbl = tk.Label(f, text="No file selected", fg="gray")
        lbl.pack(side=tk.LEFT, padx=5)
        tk.Button(f, text="Browse" if "Output" not in title else "Choose Output", command=cmd, bg=color, fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.RIGHT, padx=5)
        if "PDF" in title: pdf_label = lbl
        elif "Excel" in title: excel_label = lbl
        else: out_label = lbl

    tk.Button(root, text="🚀 Process & Update Excel", command=process, bg="#E91E63", fg="white", font=("Segoe UI", 12, "bold"), height=2).pack(fill=tk.X, padx=50, pady=15)

    def open_excel_tools():
        try:
            from excel_tools import launch_excel_tools
            launch_excel_tools(root)
        except Exception as e:
            messagebox.showerror("Excel Tools", str(e))

    tk.Button(root, text="📊 Open Excel Tools (Update / Merge / Convert)", command=open_excel_tools, bg="#673AB7", fg="white", font=("Segoe UI", 11, "bold"), height=2).pack(fill=tk.X, padx=50, pady=6)
    log_frame = tk.LabelFrame(root, text="Log", padx=10, pady=10)
    log_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
    global log_text
    log_text = scrolledtext.ScrolledText(log_frame, height=10, font=("Consolas", 9))
    log_text.pack(fill=tk.BOTH, expand=True)

    def open_excel_tools():
        try:
            from excel_tools import launch_excel_tools
            launch_excel_tools(root)
        except Exception as e:
            messagebox.showerror("Excel Tools", str(e))


    root.mainloop()


# ============================================================
# ENTRY POINT
# ============================================================
if __name__ == "__main__":
    if len(sys.argv) == 1:
        launch_gui()
    elif len(sys.argv) >= 3:
        pdf_file = sys.argv[1]
        excel_file = sys.argv[2]
        out_file = sys.argv[3] if len(sys.argv) > 3 else None
        try:
            out, matched, not_matched = update_excel_with_pdf_data(pdf_file, excel_file, out_file)
            print(f"\n✅ Done! Matched: {matched}, Not matched: {len(not_matched)}")
            print(f"Saved to: {out}")
            if not_matched:
                print("\nNot matched:")
                for nm in not_matched:
                    print(f"  Row {nm['row']}: {nm['name']} | DOB={nm['dob']} | Mother={nm['mother']}")
        except Exception as e:
            print(f"❌ Error: {e}")
            sys.exit(1)
    else:
        print(__doc__)