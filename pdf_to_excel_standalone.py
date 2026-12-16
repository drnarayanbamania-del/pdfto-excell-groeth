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
    """Parse supported PDF rows with child name, mother name and DOB identity fields."""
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
                        # The currently supported PDF row layout does not expose
                        # a verified Father Name field. Keep it blank so the
                        # strict three-name matcher safely rejects this record.
                        'sno': sno, 'name': name, 'mother': mother, 'father': '',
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
    """Update PDF measurements only on exact Child Name + Mother Name + DOB match."""
    pdf_children = parse_pdf_growth_records(pdf_path)
    return update_excel_with_growth_records(pdf_children, excel_path, output_path, identity_fields=("name", "mother"))



def _normalize_header(value):
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().lower())


def _parse_excel_date(value):
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    raw = str(value or "").strip()
    if not raw:
        return ""
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%m-%y"):
        try:
            return datetime.strptime(raw[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return raw


def parse_excel_growth_records(excel_path):
    """Read growth records from an Excel source, locating a real header row."""
    if not load_workbook:
        raise RuntimeError("openpyxl not installed. Run: pip install openpyxl")
    aliases = {
        "name": {"name", "childname", "studentname", "nameofchild", "beneficiaryname"},
        "mother": {"mother", "mothername", "mothersname", "nameofmother", "guardianname"},
        "father": {"father", "fathername", "nameofather", "parentname"},
        "dob": {"dob", "dateofbirth", "birthdate", "datebirth"},
        "weight": {"weight", "weightkg", "wt"},
        "height": {"height", "heightcm", "heightlengthcm", "length", "lengthcm"},
    }
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        header_row, headers = None, []
        for row_number, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True), start=1):
            values = list(row)
            found = {_field for header in values for _field, names in aliases.items()
                     if _normalize_header(header) in names}
            if {"name", "mother", "father", "dob", "weight", "height"}.issubset(found):
                header_row, headers = row_number, values
                break
        if header_row is None:
            raise ValueError("Could not find all required source columns: Child Name, Father Name, Mother Name, DOB, Weight and Height (searched the first 20 rows).")
        columns = {}
        for index, header in enumerate(headers):
            key = _normalize_header(header)
            for field, names in aliases.items():
                if key in names and field not in columns:
                    columns[field] = index
        missing = [field for field in ("name", "father", "mother", "dob", "weight", "height") if field not in columns]
        if missing:
            raise ValueError("Source Excel is missing required columns: " + ", ".join(missing))
        records = []
        invalid_rows = []
        for row_number, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1):
            values = list(row)
            if not any(v is not None for v in values):
                continue
            def get(field):
                idx = columns.get(field)
                return values[idx] if idx is not None and idx < len(values) else None
            dob = _parse_excel_date(get("dob"))
            name = str(get("name") or "").strip()
            mother = str(get("mother") or "").strip()
            father = str(get("father") or "").strip()
            try:
                weight = float(str(get("weight")).replace(",", "").strip())
                height = float(str(get("height")).replace(",", "").strip())
            except (TypeError, ValueError):
                invalid_rows.append(row_number)
                continue
            if not dob or not all(normalize(value) for value in (name, father, mother)):
                invalid_rows.append(row_number)
                continue
            records.append({"sno": len(records)+1, "name": name, "mother": mother, "father": father,
                            "dob_iso": dob, "weight": weight, "height": height})
        if not records:
            raise ValueError("No valid growth records found. Check identity, DOB, Weight and Height values.")
        return records
    finally:
        wb.close()

def update_excel_with_excel_data(source_excel_path, screening_excel_path, output_path=None):
    """Update screening workbook from an Excel growth-record source, like the PDF workflow."""
    records = parse_excel_growth_records(source_excel_path)
    return update_excel_with_growth_records(records, screening_excel_path, output_path)


def update_excel_with_growth_records(growth_records, excel_path, output_path=None, identity_fields=("name", "father", "mother")):
    """Update on DOB plus the selected exact identity fields; ambiguous matches fail closed."""
    if not load_workbook:
        raise RuntimeError("openpyxl not installed. Run: pip install openpyxl")
    wb = load_workbook(excel_path)
    sheet_name = next((name for name in wb.sheetnames if "student" in name.lower() or "school" in name.lower()), wb.sheetnames[0])
    ws = wb[sheet_name]
    aliases = {
        "name": {"name", "childname", "studentname", "nameofchild", "beneficiaryname"},
        "mother": {"mother", "mothername", "mothersname", "nameofmother", "guardianname"},
        "father": {"father", "fathername", "nameofather", "parentname"},
        "dob": {"dob", "dateofbirth", "birthdate", "datebirth"},
        "weight": {"weight", "weightkg", "wt"},
        "height": {"height", "heightcm", "heightlengthcm", "length", "lengthcm"},
    }
    header_row, col_map = None, {}
    for row_number in range(1, min(ws.max_row, 20) + 1):
        candidate = {}
        for cell in ws[row_number]:
            key = _normalize_header(cell.value)
            for field, names in aliases.items():
                if key in names and field not in candidate:
                    candidate[field] = cell.column
        required_headers = set(identity_fields) | {"dob", "weight", "height"}
        if required_headers.issubset(candidate):
            header_row, col_map = row_number, candidate
            break
    if header_row is None:
        wb.close()
        identity_labels = {"name": "Child Name", "father": "Father Name", "mother": "Mother Name"}
        required_label = ", ".join(identity_labels[field] for field in identity_fields)
        raise ValueError(f"Could not find required screening headers: {required_label}, DOB, Weight and Height in the first 20 rows. No data was changed.")
    by_dob = {}
    for child in growth_records:
        by_dob.setdefault(child.get("dob_iso", ""), []).append(child)
    matched, not_matched = 0, []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        target_identity = {
            field: ws.cell(row=row_idx, column=col_map[field]).value
            for field in identity_fields
        }
        excel_name = ws.cell(row=row_idx, column=col_map["name"]).value if "name" in col_map else None
        excel_mother = ws.cell(row=row_idx, column=col_map["mother"]).value if "mother" in col_map else None
        excel_father = ws.cell(row=row_idx, column=col_map["father"]).value if "father" in col_map else None
        dob_iso = _parse_excel_date(ws.cell(row=row_idx, column=col_map["dob"]).value)
        if not any((*target_identity.values(), dob_iso)):
            continue
        if not dob_iso or not all(normalize(target_identity[field]) for field in identity_fields):
            required_names = ", ".join({"name": "Child Name", "father": "Father Name", "mother": "Mother Name"}[field] for field in identity_fields)
            not_matched.append({"row": row_idx, "name": excel_name, "dob": dob_iso,
                                "mother": excel_mother, "father": excel_father,
                                "reason": f"Missing {required_names} or DOB"})
            continue
        candidates = by_dob.get(dob_iso, [])
        identity_matches = []
        for child in candidates:
            source_identity = {field: normalize(child.get(field)) for field in identity_fields}
            target_normalized = {field: normalize(target_identity[field]) for field in identity_fields}
            # Every identity field selected for this source type must exist and match.
            # PDF uses Child + Mother; Excel-source matching uses all three names.
            is_match = all(
                target_normalized[field] and source_identity[field]
                and target_normalized[field] == source_identity[field]
                for field in identity_fields
            )
            if is_match:
                identity_matches.append(child)
        if len(identity_matches) == 1:
            child = identity_matches[0]
            ws.cell(row=row_idx, column=col_map["weight"], value=child["weight"])
            ws.cell(row=row_idx, column=col_map["height"], value=child["height"])
            matched += 1
        else:
            not_matched.append({"row": row_idx, "name": excel_name, "dob": dob_iso,
                                "mother": excel_mother, "father": excel_father,
                                "reason": "No exact identity match" if not identity_matches else "Ambiguous identity match"})
    if output_path is None:
        output_path = str(Path(excel_path).with_stem(Path(excel_path).stem + "_updated"))
    output = Path(output_path)
    if output.resolve() == Path(excel_path).resolve():
        wb.close()
        raise ValueError("Output file must be different from the screening source workbook.")
    if output.suffix.lower() != ".xlsx":
        wb.close()
        raise ValueError("Output file must have the .xlsx extension.")
    wb.save(output_path)
    wb.close()
    return output_path, matched, not_matched




# ============================================================
# GUI
# ============================================================
def reset_selection_state(pdf_path, source_excel_path, source_type, excel_path, output_path):
    """Reset GUI selections only; never delete or modify any selected files."""
    pdf_path[0] = None
    source_excel_path[0] = None
    source_type[0] = "PDF"
    excel_path[0] = None
    output_path[0] = None


def resource_path(relative_path):
    """Resolve bundled resources in both source and PyInstaller one-file builds."""
    base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, relative_path)


def launch_gui():
    if not TKINTER_AVAILABLE:
        print("ERROR: tkinter not available. Install python3-tk or use command line.")
        sys.exit(1)

    root = tk.Tk()
    root.title("TECH BAMANIA | PDF to Excel Updater")
    try:
        root.iconbitmap(resource_path(os.path.join("assets", "tech_bamania.ico")))
    except Exception:
        pass
    root.geometry("780x660")
    root.minsize(740, 580)

    pdf_path = [None]
    source_excel_path = [None]
    source_type = ["PDF"]
    excel_path = [None]
    output_path = [None]

    def log(msg):
        log_text.insert(tk.END, msg + "\n")
        log_text.see(tk.END)
        root.update_idletasks()

    def select_pdf():
        path = filedialog.askopenfilename(title="Select Growth Record PDF", filetypes=[("PDF", "*.pdf")])
        if path:
            pdf_path[0] = path
            source_excel_path[0] = None
            source_type[0] = "PDF"
            source_label.config(text="PDF: " + os.path.basename(path), fg="black")

    def select_source_excel():
        path = filedialog.askopenfilename(title="Select Growth Record Excel", filetypes=[("Excel workbook", "*.xlsx")])
        if path:
            source_excel_path[0] = path
            pdf_path[0] = None
            source_type[0] = "Excel"
            source_label.config(text="Excel: " + os.path.basename(path), fg="black")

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
        # Snapshot selections so Clear Data cannot alter an in-progress operation.
        selected_source_type = source_type[0]
        selected_pdf_path = pdf_path[0]
        selected_source_excel_path = source_excel_path[0]
        selected_screening_path = excel_path[0]
        selected_output_path = output_path[0]
        if (selected_source_type == "PDF" and not selected_pdf_path) or (selected_source_type == "Excel" and not selected_source_excel_path) or not selected_screening_path:
            messagebox.showerror("Error", "Please select a PDF or source Excel file, and the screening Excel file!")
            return
        log_text.delete(1.0, tk.END)
        log("Starting...")

        def run():
            try:
                if selected_source_type == "PDF":
                    out, matched, not_matched = update_excel_with_pdf_data(selected_pdf_path, selected_screening_path, selected_output_path)
                else:
                    out, matched, not_matched = update_excel_with_excel_data(selected_source_excel_path, selected_screening_path, selected_output_path)
                root.after(0, lambda: log(f"\n✅ Success! Matched: {matched}, Not matched: {len(not_matched)}"))
                root.after(0, lambda: log(f"Saved to: {out}"))
                root.after(0, lambda: messagebox.showinfo("Done", f"Updated Excel saved to:\n{out}\n\nMatched: {matched}\nNot matched: {len(not_matched)}"))
            except Exception as e:
                root.after(0, lambda: log(f"\n❌ Error: {e}"))
                root.after(0, lambda: messagebox.showerror("Error", str(e)))

        threading.Thread(target=run, daemon=True).start()

    # UI Layout - TECH BAMANIA brand header
    brand_frame = tk.Frame(root, bg="#10233F", height=76)
    brand_frame.pack(fill=tk.X, padx=0, pady=(0, 12))
    brand_frame.pack_propagate(False)
    brand_mark = tk.Canvas(brand_frame, width=58, height=58, bg="#10233F", highlightthickness=0)
    brand_mark.pack(side=tk.LEFT, padx=(18, 10), pady=8)
    brand_mark.create_rectangle(3, 3, 55, 55, fill="#D5AD55", outline="#D5AD55")
    brand_mark.create_text(29, 29, text="TB", fill="#10233F", font=("Segoe UI", 19, "bold"))
    brand_text = tk.Frame(brand_frame, bg="#10233F")
    brand_text.pack(side=tk.LEFT, fill=tk.Y, pady=10)
    tk.Label(brand_text, text="TECH BAMANIA", bg="#10233F", fg="#F5D78E", font=("Segoe UI", 17, "bold")).pack(anchor="w")
    tk.Label(brand_text, text="PDF TO EXCEL UPDATER", bg="#10233F", fg="white", font=("Segoe UI", 9, "bold")).pack(anchor="w")
    tk.Label(root, text="📄 PDF / 📊 Excel Growth Records → Excel Screening Data", font=("Segoe UI", 14, "bold")).pack(pady=8)

    source_frame = tk.LabelFrame(root, text="Step 1: Select Growth Record Source (PDF or Excel)", padx=10, pady=8)
    source_frame.pack(fill=tk.X, padx=20, pady=5)
    source_label = tk.Label(source_frame, text="No source file selected", fg="gray", anchor="w")
    source_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
    tk.Button(source_frame, text="Select PDF", command=select_pdf, bg="#4CAF50", fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.RIGHT, padx=4)
    tk.Button(source_frame, text="Select Excel", command=select_source_excel, bg="#2176C7", fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.RIGHT, padx=4)

    for title, var, cmd, color in [
        ("Step 2: Select Screening Excel", excel_path, select_excel, "#2196F3"),
        ("Step 3: Output File (optional)", output_path, select_output, "#FF9800"),
    ]:
        f = tk.LabelFrame(root, text=title, padx=10, pady=8)
        f.pack(fill=tk.X, padx=20, pady=5)
        lbl = tk.Label(f, text="No file selected", fg="gray")
        lbl.pack(side=tk.LEFT, padx=5)
        tk.Button(f, text="Browse" if "Output" not in title else "Choose Output", command=cmd, bg=color, fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.RIGHT, padx=5)
        if "Screening" in title: excel_label = lbl
        else: out_label = lbl

    action_frame = tk.Frame(root)
    action_frame.pack(fill=tk.X, padx=50, pady=15)
    tk.Button(action_frame, text="🚀 Process & Update Excel", command=process, bg="#E91E63", fg="white", font=("Segoe UI", 12, "bold"), height=2).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

    def clear_data():
        if not messagebox.askyesno(
            "Clear Data",
            "Clear all selected file paths and the log from this window?\\n\\nOriginal PDF and Excel files will NOT be deleted or changed."
        ):
            return
        reset_selection_state(pdf_path, source_excel_path, source_type, excel_path, output_path)
        source_label.config(text="No source file selected", fg="gray")
        excel_label.config(text="No file selected", fg="gray")
        out_label.config(text="No file selected", fg="gray")
        log_text.delete(1.0, tk.END)

    tk.Button(action_frame, text="🧹 Clear Data", command=clear_data, bg="#607D8B", fg="white", font=("Segoe UI", 11, "bold"), height=2).pack(side=tk.RIGHT, padx=(6, 0))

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

    root.mainloop()


# ============================================================
# ENTRY POINT
# ============================================================
if __name__ == "__main__":
    if len(sys.argv) == 1:
        from pro_dashboard import launch_dashboard
        launch_dashboard()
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