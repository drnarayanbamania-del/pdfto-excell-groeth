"""TECH BAMANIA Pro dashboard (Phase 1).

The existing PDF/Excel matching engine and Excel Tools are retained and reused.
"""
from __future__ import annotations

import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

from safety_tools import preview_update, apply_update


NAVY = "#10233F"
NAVY_LIGHT = "#19385E"
GOLD = "#D5AD55"
PALE_GOLD = "#F5D78E"
BG = "#F3F6FA"
TEXT = "#17263C"
MUTED = "#68788D"
GREEN = "#21845A"
RED = "#B64242"


def launch_dashboard():
    root = tk.Tk()
    root.title("TECH BAMANIA | PDF to Excel Updater Pro")
    root.geometry("1080x780")
    root.minsize(900, 680)
    root.configure(bg=BG)

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("TFrame", background=BG)
    style.configure("TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 10))
    style.configure("Muted.TLabel", background=BG, foreground=MUTED, font=("Segoe UI", 9))
    style.configure("Section.TLabelframe", background="white", bordercolor="#DCE3EC")
    style.configure("Section.TLabelframe.Label", background="white", foreground=NAVY,
                    font=("Segoe UI", 10, "bold"))
    style.configure("Gold.TButton", font=("Segoe UI", 10, "bold"), background=GOLD,
                    foreground=NAVY, padding=(14, 9))
    style.map("Gold.TButton", background=[("active", PALE_GOLD)])
    style.configure("Dark.TButton", font=("Segoe UI", 10, "bold"), background=NAVY_LIGHT,
                    foreground="white", padding=(12, 9))
    style.map("Dark.TButton", background=[("active", NAVY)])
    style.configure("Treeview", font=("Segoe UI", 9), rowheight=28,
                    background="white", fieldbackground="white")
    style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"),
                    background="#E8EEF5", foreground=NAVY)
    style.configure("Horizontal.TProgressbar", troughcolor="#E4EAF1",
                    background=GOLD, thickness=8)

    source_type = tk.StringVar(value="PDF")
    source_path = tk.StringVar()
    screening_path = tk.StringVar()
    output_path = tk.StringVar()
    status = tk.StringVar(value="Ready — select source and screening workbook.")
    latest_preview = {"data": None}

    header = tk.Frame(root, bg=NAVY, height=94)
    header.pack(fill="x")
    header.pack_propagate(False)
    mark = tk.Canvas(header, width=62, height=62, bg=NAVY, highlightthickness=0)
    mark.pack(side="left", padx=(24, 14), pady=15)
    mark.create_rounded_rectangle = None
    mark.create_rectangle(3, 3, 59, 59, fill=GOLD, outline=GOLD)
    mark.create_text(31, 31, text="TB", fill=NAVY, font=("Segoe UI", 20, "bold"))
    brand = tk.Frame(header, bg=NAVY)
    brand.pack(side="left", pady=16)
    tk.Label(brand, text="TECH BAMANIA", bg=NAVY, fg=PALE_GOLD,
             font=("Segoe UI", 19, "bold")).pack(anchor="w")
    tk.Label(brand, text="PDF TO EXCEL UPDATER  /  PRO WORKSPACE",
             bg=NAVY, fg="white", font=("Segoe UI", 9, "bold")).pack(anchor="w")
    tk.Label(header, text="PHASE 1  •  SAFE UPDATE", bg=NAVY, fg=PALE_GOLD,
             font=("Segoe UI", 9, "bold")).pack(side="right", padx=28)

    body = ttk.Frame(root, padding=(22, 18, 22, 10))
    body.pack(fill="both", expand=True)

    intro = ttk.Frame(body)
    intro.pack(fill="x", pady=(0, 12))
    ttk.Label(intro, text="Growth Data Workspace",
              font=("Segoe UI", 17, "bold"), foreground=NAVY).pack(anchor="w")
    ttk.Label(intro, text="Preview every proposed change before creating a separate output workbook.",
              style="Muted.TLabel").pack(anchor="w", pady=(3, 0))

    files = ttk.LabelFrame(body, text="  01  •  SELECT FILES  ", style="Section.TLabelframe", padding=14)
    files.pack(fill="x", pady=(0, 12))

    source_row = ttk.Frame(files)
    source_row.pack(fill="x", pady=5)
    ttk.Label(source_row, text="Growth source", width=17).pack(side="left")
    ttk.Radiobutton(source_row, text="PDF report", variable=source_type, value="PDF").pack(side="left", padx=(0, 12))
    ttk.Radiobutton(source_row, text="Excel workbook", variable=source_type, value="Excel").pack(side="left")
    source_entry = ttk.Entry(source_row, textvariable=source_path)
    source_entry.pack(side="left", fill="x", expand=True, padx=10)
    def choose_source():
        if source_type.get() == "PDF":
            chosen = filedialog.askopenfilename(title="Select growth PDF", filetypes=[("PDF files", "*.pdf")])
        else:
            chosen = filedialog.askopenfilename(title="Select growth Excel", filetypes=[("Excel workbooks", "*.xlsx")])
        if chosen:
            source_path.set(chosen)
            latest_preview["data"] = None
            clear_preview()
    ttk.Button(source_row, text="Browse", command=choose_source, style="Dark.TButton").pack(side="right")

    screen_row = ttk.Frame(files)
    screen_row.pack(fill="x", pady=5)
    ttk.Label(screen_row, text="Screening workbook", width=17).pack(side="left")
    ttk.Entry(screen_row, textvariable=screening_path).pack(side="left", fill="x", expand=True, padx=10)
    def choose_screening():
        chosen = filedialog.askopenfilename(title="Select screening workbook", filetypes=[("Excel workbooks", "*.xlsx")])
        if chosen:
            screening_path.set(chosen)
            latest_preview["data"] = None
            clear_preview()
    ttk.Button(screen_row, text="Browse", command=choose_screening, style="Dark.TButton").pack(side="right")

    out_row = ttk.Frame(files)
    out_row.pack(fill="x", pady=5)
    ttk.Label(out_row, text="Output workbook", width=17).pack(side="left")
    ttk.Entry(out_row, textvariable=output_path).pack(side="left", fill="x", expand=True, padx=10)
    def choose_output():
        chosen = filedialog.asksaveasfilename(title="Save updated workbook as",
            defaultextension=".xlsx", filetypes=[("Excel workbooks", "*.xlsx")],
            initialfile="Screening_Updated.xlsx")
        if chosen:
            output_path.set(chosen)
    ttk.Button(out_row, text="Choose output", command=choose_output, style="Dark.TButton").pack(side="right")

    stats = ttk.Frame(body)
    stats.pack(fill="x", pady=(0, 12))
    stat_vars = [tk.StringVar(value="—") for _ in range(3)]
    stat_labels = ["MATCHED RECORDS", "SKIPPED RECORDS", "PROPOSED CHANGES"]
    for idx, (label, var) in enumerate(zip(stat_labels, stat_vars)):
        card = tk.Frame(stats, bg="white", highlightbackground="#DCE3EC", highlightthickness=1)
        card.pack(side="left", fill="x", expand=True, padx=(0 if idx == 0 else 8, 0))
        tk.Label(card, text=label, bg="white", fg=MUTED,
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(10, 2))
        tk.Label(card, textvariable=var, bg="white", fg=NAVY,
                 font=("Segoe UI", 21, "bold")).pack(anchor="w", padx=14, pady=(0, 10))

    preview_box = ttk.LabelFrame(body, text="  02  •  REVIEW BEFORE APPLYING  ", style="Section.TLabelframe", padding=10)
    preview_box.pack(fill="both", expand=True, pady=(0, 10))
    columns = ("row", "name", "old_weight", "new_weight", "old_height", "new_height")
    tree = ttk.Treeview(preview_box, columns=columns, show="headings", height=7)
    headings = {"row":"Excel Row", "name":"Child Name", "old_weight":"Old Weight",
                "new_weight":"New Weight", "old_height":"Old Height", "new_height":"New Height"}
    widths = {"row":75, "name":220, "old_weight":110, "new_weight":110, "old_height":110, "new_height":110}
    for col in columns:
        tree.heading(col, text=headings[col])
        tree.column(col, width=widths[col], anchor="center" if col != "name" else "w")
    tree.pack(fill="both", expand=True)
    report_text = tk.Text(preview_box, height=4, wrap="word", font=("Consolas", 9),
                          bg="#F8FAFC", fg=TEXT, relief="flat", padx=8, pady=6)
    report_text.pack(fill="x", pady=(8, 0))
    report_text.insert("1.0", "No preview yet. Click “Analyze & Preview” to inspect proposed changes.")
    report_text.configure(state="disabled")

    def clear_preview():
        for item in tree.get_children():
            tree.delete(item)
        for var in stat_vars:
            var.set("—")
        report_text.configure(state="normal")
        report_text.delete("1.0", "end")
        report_text.insert("1.0", "No preview yet. Click “Analyze & Preview” to inspect proposed changes.")
        report_text.configure(state="disabled")

    def set_report(text):
        report_text.configure(state="normal")
        report_text.delete("1.0", "end")
        report_text.insert("1.0", text)
        report_text.configure(state="disabled")

    def busy(flag, message):
        status.set(message)
        progress.start(10) if flag else progress.stop()
        preview_button.configure(state="disabled" if flag else "normal")
        apply_button.configure(state="disabled" if flag else "normal")

    def run_preview():
        if not source_path.get() or not screening_path.get():
            messagebox.showwarning("Files required", "Select both the growth source and screening workbook.")
            return
        busy(True, "Analyzing files safely — original workbook is not modified…")
        def worker():
            try:
                result = preview_update(source_type.get(), source_path.get(), screening_path.get())
                def done():
                    latest_preview["data"] = result
                    for item in tree.get_children():
                        tree.delete(item)
                    for change in result["changes"]:
                        tree.insert("", "end", values=(
                            change["row"], change["name"], change["old_weight"], change["new_weight"],
                            change["old_height"], change["new_height"]))
                    stat_vars[0].set(str(result["matched"]))
                    stat_vars[1].set(str(result["skipped"]))
                    stat_vars[2].set(str(len(result["changes"])))
                    details = [f"Source records: {result['source_records']}",
                               f"Matched: {result['matched']}  |  Skipped: {result['skipped']}",
                               "Matching rules are unchanged: PDF = Child + Mother + DOB; Excel = Child + Father + Mother + DOB."]
                    if result["not_matched"]:
                        details.append("\nSkipped record details:")
                        for rec in result["not_matched"][:30]:
                            details.append(f"Row {rec.get('row')}: {rec.get('name','')} — {rec.get('reason','Not matched')}")
                        if len(result["not_matched"]) > 30:
                            details.append(f"…and {len(result['not_matched']) - 30} more.")
                    set_report("\n".join(details))
                    busy(False, "Preview ready. Review all proposed changes before applying.")
                root.after(0, done)
            except Exception as exc:
                root.after(0, lambda: (busy(False, "Preview failed — no output was saved."),
                    messagebox.showerror("Preview failed", str(exc))))
        threading.Thread(target=worker, daemon=True).start()

    def run_apply():
        result = latest_preview["data"]
        if not result:
            messagebox.showwarning("Preview required", "Run Analyze & Preview before applying changes.")
            return
        if not result["changes"]:
            messagebox.showinfo("Nothing to update", "No matched measurement changes are available to apply.")
            return
        if not output_path.get():
            choose_output()
            if not output_path.get():
                return
        if not messagebox.askyesno("Confirm safe update",
            f"Apply {len(result['changes'])} proposed row changes?\n\n"
            "A timestamped backup of the screening workbook will be created.\n"
            "The selected source and screening files will not be overwritten."):
            return
        busy(True, "Applying update and creating backup…")
        def worker():
            try:
                applied = apply_update(source_type.get(), source_path.get(), screening_path.get(), output_path.get())
                def done():
                    busy(False, "Update completed. Review the output and report.")
                    messagebox.showinfo("Update complete",
                        f"Output: {applied['output']}\nBackup: {applied['backup']}\n"
                        f"Matched: {applied['matched']}\nSkipped: {applied['skipped']}")
                    status.set(f"Saved successfully: {Path(applied['output']).name}")
                    latest_preview["data"] = None
                root.after(0, done)
            except Exception as exc:
                root.after(0, lambda: (busy(False, "Update failed — inspect the error."),
                    messagebox.showerror("Update failed", str(exc))))
        threading.Thread(target=worker, daemon=True).start()


    # Create action buttons after their callback functions are defined.
    # Pack them before the stats row so they stay visible below file selection.
    actions = ttk.Frame(body)
    actions.pack(fill="x", pady=(0, 12), before=stats)
    preview_button = ttk.Button(actions, text="Get Result  •  Analyze & Preview",
                                 command=run_preview, style="Dark.TButton")
    preview_button.pack(side="left")
    apply_button = ttk.Button(actions, text="Confirm & Apply Update",
                              command=run_apply, style="Gold.TButton")
    apply_button.pack(side="left", padx=8)

    def open_excel_tools():
        try:
            from excel_tools import launch_excel_tools
            launch_excel_tools(root)
        except Exception as exc:
            messagebox.showerror("Excel Tools", str(exc))

    ttk.Button(actions, text="Excel Tools  •  Merge / Update / Convert",
               command=open_excel_tools).pack(side="right")
    ttk.Button(actions, text="Clear Selection", command=lambda: (
        source_path.set(""), screening_path.set(""), output_path.set(""),
        latest_preview.update({"data": None}), clear_preview(),
        status.set("Ready — select source and screening workbook.")
    )).pack(side="right", padx=8)

    footer = tk.Frame(root, bg=NAVY, height=38)
    footer.pack(fill="x", side="bottom")
    footer.pack_propagate(False)
    tk.Label(footer, textvariable=status, bg=NAVY, fg="white",
             font=("Segoe UI", 9)).pack(side="left", padx=20, pady=9)
    progress = ttk.Progressbar(footer, mode="indeterminate", length=170)
    progress.pack(side="right", padx=18, pady=10)

    root.mainloop()
