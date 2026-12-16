"""Preview, backup and safe-apply helpers for the TECH BAMANIA updater.

These helpers deliberately delegate identity matching to the existing core logic.
They do not introduce fuzzy matching or change the established PDF/Excel rules.
"""
from __future__ import annotations

import shutil
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

import pdf_to_excel_standalone as core


def _load_growth_records(source_type: str, source_path: str):
    kind = source_type.strip().lower()
    if kind == "pdf":
        return core.parse_pdf_growth_records(source_path), ("name", "mother")
    if kind == "excel":
        return core.parse_excel_growth_records(source_path), ("name", "father", "mother")
    raise ValueError("Source type must be PDF or Excel.")


def _find_header_columns(ws):
    aliases = {
        "name": {"name", "childname", "studentname", "nameofchild", "beneficiaryname"},
        "weight": {"weight", "weightkg", "wt"},
        "height": {"height", "heightcm", "heightlengthcm", "length", "lengthcm"},
    }
    for row_number in range(1, min(ws.max_row, 20) + 1):
        found = {}
        for cell in ws[row_number]:
            key = core._normalize_header(cell.value)
            for field, values in aliases.items():
                if key in values and field not in found:
                    found[field] = cell.column
        if {"weight", "height"}.issubset(found):
            return row_number, found
    raise ValueError("Could not locate Weight and Height columns in the screening workbook.")


def preview_update(source_type: str, source_path: str, screening_path: str):
    """Run the existing updater against a temporary copy and return a no-write preview."""
    source = Path(source_path).expanduser().resolve()
    screening = Path(screening_path).expanduser().resolve()
    if not source.is_file() or not screening.is_file():
        raise FileNotFoundError("Select an existing source file and screening workbook.")
    if source == screening:
        raise ValueError("Source and screening files must be different.")

    records, identity_fields = _load_growth_records(source_type, str(source))
    if not records:
        raise ValueError("No readable growth records were found in the selected source.")

    with tempfile.TemporaryDirectory(prefix="tb_preview_") as temp_dir:
        temp_screening = Path(temp_dir) / screening.name
        temp_output = Path(temp_dir) / "preview_result.xlsx"
        shutil.copy2(screening, temp_screening)
        _, matched, not_matched = core.update_excel_with_growth_records(
            records, str(temp_screening), str(temp_output), identity_fields=identity_fields
        )

        before_wb = load_workbook(screening, data_only=True, read_only=True)
        after_wb = load_workbook(temp_output, data_only=True, read_only=True)
        try:
            sheet_name = next(
                (name for name in before_wb.sheetnames
                 if "student" in name.lower() or "school" in name.lower()),
                before_wb.sheetnames[0],
            )
            before_ws = before_wb[sheet_name]
            after_ws = after_wb[sheet_name]
            header_row, columns = _find_header_columns(before_ws)
            changes = []
            for row_number in range(header_row + 1, min(before_ws.max_row, after_ws.max_row) + 1):
                old_weight = before_ws.cell(row_number, columns["weight"]).value
                new_weight = after_ws.cell(row_number, columns["weight"]).value
                old_height = before_ws.cell(row_number, columns["height"]).value
                new_height = after_ws.cell(row_number, columns["height"]).value
                if old_weight != new_weight or old_height != new_height:
                    name_col = columns.get("name")
                    name = before_ws.cell(row_number, name_col).value if name_col else ""
                    changes.append({
                        "row": row_number, "name": str(name or ""),
                        "old_weight": old_weight, "new_weight": new_weight,
                        "old_height": old_height, "new_height": new_height,
                    })
        finally:
            before_wb.close()
            after_wb.close()

    return {
        "source_type": source_type.upper(),
        "source_records": len(records),
        "matched": matched,
        "skipped": len(not_matched),
        "changes": changes,
        "not_matched": not_matched,
    }


def apply_update(source_type: str, source_path: str, screening_path: str,
                 output_path: str, create_backup: bool = True):
    """Apply the existing update logic after creating a timestamped backup.

    Existing output files are refused; callers must choose a new filename.
    """
    source = Path(source_path).expanduser().resolve()
    screening = Path(screening_path).expanduser().resolve()
    output = Path(output_path).expanduser().resolve()
    if source == screening or output in (source, screening):
        raise ValueError("Source, screening and output files must be three different files.")
    if output.exists():
        raise FileExistsError("Output already exists. Choose a new filename to avoid accidental overwrite.")
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Output file must have the .xlsx extension.")
    if not source.is_file() or not screening.is_file():
        raise FileNotFoundError("Source or screening workbook was not found.")

    backup_path = None
    if create_backup:
        backup_dir = screening.parent / "TECH_BAMANIA_Backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = backup_dir / f"{screening.stem}_backup_{stamp}{screening.suffix}"
        shutil.copy2(screening, backup_path)

    records, identity_fields = _load_growth_records(source_type, str(source))
    saved, matched, not_matched = core.update_excel_with_growth_records(
        records, str(screening), str(output), identity_fields=identity_fields
    )
    return {
        "output": saved, "backup": str(backup_path) if backup_path else None,
        "matched": matched, "skipped": len(not_matched), "not_matched": not_matched,
    }
