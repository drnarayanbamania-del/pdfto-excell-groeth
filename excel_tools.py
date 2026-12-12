"""Excel utilities for PDF to Excel Updater Pro.

Supports .xlsx files only. Source workbooks are always treated as read-only;
all operations write to a separate output workbook.
"""
from __future__ import annotations

import os
import re
from collections import defaultdict
from pathlib import Path
from tkinter import Toplevel, StringVar, END, filedialog, messagebox
from tkinter import ttk

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


def normalize_header(value):
    """Normalize a header for matching without changing the displayed label."""
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().lower())


def _validate_xlsx(path):
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() != ".xlsx":
        raise ValueError(f"Only .xlsx files are supported: {path.name}")
    if not path.is_file():
        raise FileNotFoundError(f"File not found: {path}")
    return path


def _validate_output(output_path, input_paths):
    output = Path(output_path).expanduser().resolve()
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Output file must have the .xlsx extension.")
    if output in [Path(p).resolve() for p in input_paths]:
        raise ValueError("Output must be a new file, not one of the source files.")
    output.parent.mkdir(parents=True, exist_ok=True)
    return output


def _read_sheet(ws):
    """Read a sheet using its first non-empty row as headers."""
    header_row = None
    for row_number, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if any(value is not None and str(value).strip() for value in row):
            header_row = row_number
            raw_headers = list(row)
            break
    if header_row is None:
        return [], []

    headers = []
    used = set()
    for index, value in enumerate(raw_headers, start=1):
        label = str(value).strip() if value is not None and str(value).strip() else f"Column_{index}"
        base = label
        suffix = 2
        while normalize_header(label) in used:
            label = f"{base}_{suffix}"
            suffix += 1
        used.add(normalize_header(label))
        headers.append(label)

    records = []
    for row_number, row in enumerate(
        ws.iter_rows(min_row=header_row + 1, max_col=len(headers), values_only=True),
        start=header_row + 1,
    ):
        values = list(row)
        if not any(value is not None for value in values):
            continue
        values += [None] * (len(headers) - len(values))
        records.append((row_number, dict(zip(headers, values))))
    return headers, records


def _unique_sheet_title(title, used):
    clean = re.sub(r"[\\/*?:\[\]]", "_", str(title or "Merged")).strip() or "Merged"
    clean = clean[:31]
    candidate = clean
    number = 2
    while candidate.lower() in used:
        suffix = f"_{number}"
        candidate = clean[: 31 - len(suffix)] + suffix
        number += 1
    used.add(candidate.lower())
    return candidate


def merge_workbooks(input_files, output_path, sheet_mode="first"):
    """Merge .xlsx data by normalized header names; retain duplicates and report them.

    sheet_mode='first' merges the first non-empty worksheet from each file.
    sheet_mode='all' groups worksheets by their sheet title and merges like-named sheets.
    """
    if len(input_files) < 2:
        raise ValueError("Select at least two Excel files to merge.")
    paths = [_validate_xlsx(p) for p in input_files]
    output = _validate_output(output_path, paths)
    if sheet_mode not in ("first", "all"):
        raise ValueError("sheet_mode must be 'first' or 'all'.")

    groups = defaultdict(list)
    source_count = 0
    for path in paths:
        wb = load_workbook(path, read_only=True, data_only=False)
        selected = [wb[wb.sheetnames[0]]] if sheet_mode == "first" else [wb[name] for name in wb.sheetnames]
        for ws in selected:
            headers, records = _read_sheet(ws)
            if not headers:
                continue
            group_key = "Merged" if sheet_mode == "first" else ws.title
            groups[group_key].append((path.name, ws.title, headers, records))
            source_count += len(records)
        wb.close()

    if not groups:
        raise ValueError("No usable header/data rows were found in the selected workbooks.")

    out_wb = Workbook()
    out_wb.remove(out_wb.active)
    used_titles = set()
    duplicate_report = []
    total_rows = 0

    for group_key, sources in groups.items():
        union_headers = []
        header_keys = set()
        for _, _, headers, _ in sources:
            for header in headers:
                key = normalize_header(header)
                if key not in header_keys:
                    union_headers.append(header)
                    header_keys.add(key)

        out_ws = out_wb.create_sheet(_unique_sheet_title(group_key, used_titles))
        out_ws.append(union_headers)
        seen_rows = []
        for file_name, source_sheet, headers, records in sources:
            source_map = {normalize_header(h): h for h in headers}
            current_keys = set(source_map)
            for source_row, record in records:
                values = [record.get(source_map.get(normalize_header(h))) for h in union_headers]
                normalized_record = {
                    normalize_header(header): (
                        str(record.get(header)).strip().casefold()
                        if record.get(header) is not None else ""
                    )
                    for header in headers
                }
                duplicate_of = None
                for prior_keys, prior_record, prior_location in seen_rows:
                    shared_keys = current_keys.intersection(prior_keys)
                    if shared_keys and all(
                        normalized_record.get(key, "") == prior_record.get(key, "")
                        for key in shared_keys
                    ):
                        duplicate_of = prior_location
                        break
                if duplicate_of:
                    duplicate_report.append([
                        file_name, source_sheet, source_row,
                        duplicate_of[0], duplicate_of[1], duplicate_of[2],
                        "Matching values in shared columns; retained in merged data",
                    ])
                else:
                    seen_rows.append((current_keys, normalized_record, (file_name, source_sheet, source_row)))
                out_ws.append(values)
                total_rows += 1

        out_ws.freeze_panes = "A2"
        out_ws.auto_filter.ref = out_ws.dimensions
        for col_idx, header in enumerate(union_headers, start=1):
            out_ws.column_dimensions[get_column_letter(col_idx)].width = min(max(len(str(header)) + 3, 14), 32)

    report = out_wb.create_sheet("Merge Report")
    report.append(["Source File", "Source Sheet", "Source Row", "First File", "First Sheet", "First Row", "Finding"])
    for item in duplicate_report:
        report.append(item)
    if not duplicate_report:
        report.append(["", "", "", "", "", "", "No exact duplicate rows detected."])
    report.freeze_panes = "A2"
    report.auto_filter.ref = report.dimensions

    out_wb.save(output)
    return {
        "output": str(output),
        "files": len(paths),
        "rows": total_rows,
        "duplicates": len(duplicate_report),
        "source_rows_read": source_count,
    }


def update_workbook(source_file, target_file, output_path, key_header):
    """Update matching target rows from source and append new source records.

    Duplicate keys in either workbook are reported and not used for ambiguous updates.
    """
    source_path = _validate_xlsx(source_file)
    target_path = _validate_xlsx(target_file)
    output = _validate_output(output_path, [source_path, target_path])
    if source_path == target_path:
        raise ValueError("Source and target workbooks must be different files.")

    source_wb = load_workbook(source_path, read_only=True, data_only=False)
    target_wb = load_workbook(target_path)
    source_ws = source_wb[source_wb.sheetnames[0]]
    target_ws = target_wb[target_wb.sheetnames[0]]
    source_headers, source_records = _read_sheet(source_ws)
    target_headers, _ = _read_sheet(target_ws)
    source_wb.close()

    key = normalize_header(key_header)
    source_key = next((h for h in source_headers if normalize_header(h) == key), None)
    target_key = next((h for h in target_headers if normalize_header(h) == key), None)
    if not key or not source_key or not target_key:
        raise ValueError(f"Key column '{key_header}' must exist in both first worksheets.")

    # Locate the target header row, then add source-only columns.
    header_row = next(
        (r for r in range(1, min(target_ws.max_row, 10) + 1)
         if any(normalize_header(c.value) == normalize_header(target_key) for c in target_ws[r])),
        None,
    )
    if header_row is None:
        raise ValueError("Could not locate the target header row.")
    target_header_cells = {normalize_header(c.value): c.column for c in target_ws[header_row] if c.value is not None}
    for header in source_headers:
        normalized = normalize_header(header)
        if normalized not in target_header_cells:
            col = target_ws.max_column + 1
            target_ws.cell(row=header_row, column=col, value=header)
            target_header_cells[normalized] = col
    target_headers = [str(target_ws.cell(header_row, col).value) for col in range(1, target_ws.max_column + 1)]
    target_key_col = target_header_cells[key]
    source_key_index = source_headers.index(source_key)

    target_rows = {}
    target_key_counts = defaultdict(int)
    for row_num in range(header_row + 1, target_ws.max_row + 1):
        key_value = target_ws.cell(row_num, target_key_col).value
        if key_value is not None and str(key_value).strip():
            token = str(key_value).strip().casefold()
            target_key_counts[token] += 1
            target_rows.setdefault(token, []).append(row_num)

    source_key_counts = defaultdict(int)
    for _, record in source_records:
        value = record.get(source_key)
        if value is not None and str(value).strip():
            source_key_counts[str(value).strip().casefold()] += 1

    report_rows = []
    updated = 0
    appended = 0
    skipped = 0
    for source_row, record in source_records:
        key_value = record.get(source_key)
        token = str(key_value).strip().casefold() if key_value is not None else ""
        if not token:
            report_rows.append([source_row, key_value, "Skipped", "Blank key"])
            skipped += 1
            continue
        if source_key_counts[token] > 1 or target_key_counts[token] > 1:
            report_rows.append([source_row, key_value, "Skipped", "Duplicate key; ambiguous match"])
            skipped += 1
            continue

        if token in target_rows:
            row_num = target_rows[token][0]
            for header, value in record.items():
                if value is not None:
                    col = target_header_cells[normalize_header(header)]
                    target_ws.cell(row_num, col, value)
            report_rows.append([source_row, key_value, "Updated", f"Target row {row_num}"])
            updated += 1
        else:
            row_num = target_ws.max_row + 1
            for header, value in record.items():
                col = target_header_cells[normalize_header(header)]
                target_ws.cell(row_num, col, value)
            target_rows[token] = [row_num]
            report_rows.append([source_row, key_value, "Appended", f"Target row {row_num}"])
            appended += 1

    report = target_wb["Update Report"] if "Update Report" in target_wb.sheetnames else target_wb.create_sheet("Update Report")
    report.delete_rows(1, report.max_row)
    report.append(["Source Row", key_header, "Action", "Details"])
    for item in report_rows:
        report.append(item)
    report.freeze_panes = "A2"
    report.auto_filter.ref = report.dimensions

    target_wb.save(output)
    target_wb.close()
    return {"output": str(output), "updated": updated, "appended": appended, "skipped": skipped}


def convert_workbook(source_file, template_file, output_path, mapping=None):
    """Copy source data into a template using target_header -> source_header mapping.

    If mapping is omitted, headers are matched automatically by normalized names.
    Template formatting is retained; existing template cell values below the header
    row are cleared in the output only.
    """
    source_path = _validate_xlsx(source_file)
    template_path = _validate_xlsx(template_file)
    output = _validate_output(output_path, [source_path, template_path])
    if source_path == template_path:
        raise ValueError("Source and template workbooks must be different files.")

    source_wb = load_workbook(source_path, read_only=True, data_only=False)
    template_wb = load_workbook(template_path)
    source_ws = source_wb[source_wb.sheetnames[0]]
    target_ws = template_wb[template_wb.sheetnames[0]]
    source_headers, source_records = _read_sheet(source_ws)
    target_headers, _ = _read_sheet(target_ws)
    source_wb.close()
    if not source_headers or not target_headers:
        raise ValueError("Both source and template need a header row.")

    supplied = mapping or {}
    source_lookup = {normalize_header(h): h for h in source_headers}
    resolved = {}
    missing = []
    for target_header in target_headers:
        requested_source = supplied.get(target_header)
        source_header = requested_source or source_lookup.get(normalize_header(target_header))
        if source_header and source_header not in source_headers:
            raise ValueError(f"Mapped source column '{source_header}' does not exist.")
        if source_header:
            resolved[target_header] = source_header
        else:
            missing.append(target_header)
    if not resolved:
        raise ValueError("No columns could be mapped. Add mappings as Target Header = Source Header.")

    # Determine actual header row in template and preserve all its styles.
    header_row = next(
        (r for r in range(1, min(target_ws.max_row, 10) + 1)
         if any(normalize_header(c.value) == normalize_header(target_headers[0]) for c in target_ws[r])),
        1,
    )
    # Clear old values below the template header without touching the input file.
    for row in target_ws.iter_rows(min_row=header_row + 1, max_row=target_ws.max_row):
        for cell in row:
            cell.value = None

    target_col_map = {
        normalize_header(target_ws.cell(header_row, col).value): col
        for col in range(1, target_ws.max_column + 1)
        if target_ws.cell(header_row, col).value is not None
    }
    written = 0
    for record in source_records:
        values = record[1]
        out_row = header_row + 1 + written
        for target_header, source_header in resolved.items():
            target_col = target_col_map.get(normalize_header(target_header))
            if target_col:
                target_ws.cell(out_row, target_col, values.get(source_header))
        written += 1

    report = template_wb["Conversion Report"] if "Conversion Report" in template_wb.sheetnames else template_wb.create_sheet("Conversion Report")
    report.delete_rows(1, report.max_row)
    report.append(["Metric", "Value"])
    report.append(["Rows converted", written])
    report.append(["Mapped columns", len(resolved)])
    report.append(["Unmapped template columns", ", ".join(missing) if missing else "None"])
    template_wb.save(output)
    template_wb.close()
    return {"output": str(output), "rows": written, "mapped_columns": len(resolved), "unmapped_columns": missing}


def launch_excel_tools(parent):
    """Open the Excel Update, Merge and Convert tools in a separate window."""
    window = Toplevel(parent)
    window.title("Excel Tools - PDF to Excel Updater Pro")
    window.geometry("780x620")
    window.minsize(700, 540)

    notebook = ttk.Notebook(window)
    notebook.pack(fill="both", expand=True, padx=12, pady=12)

    def file_row(frame, label, variable, command, multiple=False):
        row = ttk.Frame(frame)
        row.pack(fill="x", padx=12, pady=7)
        ttk.Label(row, text=label, width=18).pack(side="left")
        ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row, text="Browse", command=command).pack(side="right")

    def pick_one(var, title):
        path = filedialog.askopenfilename(parent=window, title=title, filetypes=[("Excel workbook", "*.xlsx")])
        if path:
            var.set(path)

    def pick_output(var, title):
        path = filedialog.asksaveasfilename(parent=window, title=title, defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")])
        if path:
            var.set(path)

    # Merge tab
    merge_tab = ttk.Frame(notebook)
    notebook.add(merge_tab, text="Excel Merge")
    merge_files = []
    merge_list = ttk.Treeview(merge_tab, columns=("file",), show="headings", height=9)
    merge_list.heading("file", text="Selected Excel files")
    merge_list.column("file", width=620)
    merge_list.pack(fill="both", expand=True, padx=12, pady=10)

    def add_merge_files():
        selected = filedialog.askopenfilenames(parent=window, title="Select Excel files", filetypes=[("Excel workbook", "*.xlsx")])
        for item in selected:
            if item not in merge_files:
                merge_files.append(item)
                merge_list.insert("", END, values=(item,))

    def remove_merge_file():
        selection = merge_list.selection()
        for item in selection:
            value = merge_list.item(item, "values")[0]
            if value in merge_files:
                merge_files.remove(value)
            merge_list.delete(item)

    merge_output = StringVar()
    merge_mode = StringVar(value="first")
    controls = ttk.Frame(merge_tab)
    controls.pack(fill="x", padx=12)
    ttk.Button(controls, text="Add Excel Files", command=add_merge_files).pack(side="left", padx=3)
    ttk.Button(controls, text="Remove Selected", command=remove_merge_file).pack(side="left", padx=3)
    ttk.Label(controls, text="Sheets:").pack(side="left", padx=(14, 3))
    ttk.Combobox(controls, textvariable=merge_mode, values=("first", "all"), state="readonly", width=9).pack(side="left")
    file_row(merge_tab, "Output file", merge_output, lambda: pick_output(merge_output, "Save merged workbook"))

    def run_merge():
        try:
            result = merge_workbooks(merge_files, merge_output.get(), merge_mode.get())
            messagebox.showinfo("Merge complete", f"Saved: {result['output']}\nFiles: {result['files']}\nRows: {result['rows']}\nDuplicates reported: {result['duplicates']}\nOriginal files were not changed.", parent=window)
        except Exception as exc:
            messagebox.showerror("Merge failed", str(exc), parent=window)
    ttk.Button(merge_tab, text="Merge Excel Files", command=run_merge).pack(pady=12)

    # Update tab
    update_tab = ttk.Frame(notebook)
    notebook.add(update_tab, text="Excel Update")
    update_source, update_target, update_output = StringVar(), StringVar(), StringVar()
    update_key = StringVar(value="Student ID")
    file_row(update_tab, "Source Excel", update_source, lambda: pick_one(update_source, "Select source workbook"))
    file_row(update_tab, "Target Excel", update_target, lambda: pick_one(update_target, "Select target workbook"))
    file_row(update_tab, "Output file", update_output, lambda: pick_output(update_output, "Save updated workbook"))
    key_row = ttk.Frame(update_tab)
    key_row.pack(fill="x", padx=12, pady=10)
    ttk.Label(key_row, text="Matching key column", width=18).pack(side="left")
    ttk.Entry(key_row, textvariable=update_key).pack(side="left", fill="x", expand=True, padx=6)
    ttk.Label(update_tab, text="Matching rows are updated; new source rows are appended. Duplicate keys are skipped and reported.", wraplength=680).pack(padx=12, pady=10)

    def run_update():
        try:
            result = update_workbook(update_source.get(), update_target.get(), update_output.get(), update_key.get())
            messagebox.showinfo("Update complete", f"Saved: {result['output']}\nUpdated: {result['updated']}\nAppended: {result['appended']}\nSkipped/reported: {result['skipped']}\nOriginal files were not changed.", parent=window)
        except Exception as exc:
            messagebox.showerror("Update failed", str(exc), parent=window)
    ttk.Button(update_tab, text="Update Excel", command=run_update).pack(pady=12)

    # Convert tab
    convert_tab = ttk.Frame(notebook)
    notebook.add(convert_tab, text="Excel Convert")
    convert_source, convert_template, convert_output = StringVar(), StringVar(), StringVar()
    file_row(convert_tab, "Source Excel", convert_source, lambda: pick_one(convert_source, "Select source workbook"))
    file_row(convert_tab, "Target template", convert_template, lambda: pick_one(convert_template, "Select target template"))
    file_row(convert_tab, "Output file", convert_output, lambda: pick_output(convert_output, "Save converted workbook"))
    ttk.Label(convert_tab, text="Optional column mapping: one per line, Target Header = Source Header. Leave blank to match identical column names automatically.", wraplength=680).pack(anchor="w", padx=12, pady=(12, 4))
    mapping_text = ttk.Frame(convert_tab)
    mapping_text.pack(fill="both", expand=True, padx=12, pady=6)
    mapping_box = __import__("tkinter").Text(mapping_text, height=8, wrap="none")
    mapping_box.pack(fill="both", expand=True)

    def run_convert():
        try:
            mapping = {}
            for line in mapping_box.get("1.0", "end").splitlines():
                if not line.strip():
                    continue
                if "=" not in line:
                    raise ValueError(f"Invalid mapping line: {line}")
                target_header, source_header = [part.strip() for part in line.split("=", 1)]
                if not target_header or not source_header:
                    raise ValueError(f"Invalid mapping line: {line}")
                mapping[target_header] = source_header
            result = convert_workbook(convert_source.get(), convert_template.get(), convert_output.get(), mapping or None)
            messagebox.showinfo("Conversion complete", f"Saved: {result['output']}\nRows: {result['rows']}\nMapped columns: {result['mapped_columns']}\nUnmapped target columns: {', '.join(result['unmapped_columns']) or 'None'}\nOriginal files were not changed.", parent=window)
        except Exception as exc:
            messagebox.showerror("Conversion failed", str(exc), parent=window)
    ttk.Button(convert_tab, text="Convert to Template", command=run_convert).pack(pady=12)

    return window
