"""Schema-driven Excel (.xlsx) balance workbook generator, reader, and CLI.

Zero external Python dependencies: uses the bundled pure-stdlib OOXML module
(xlsx_io.py). Godot remains the sole owner of reading and saving .tres
Resources via addons/excel_balance/cli/excel_balance_cli.tscn.
"""
from __future__ import annotations

import argparse
import copy
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Any
import uuid

# Allow running either as a script (`python addons/excel_balance/python/workbook.py`)
# or imported as a module (`addons.excel_balance.python.workbook`).
_THIS_DIR = Path(__file__).resolve().parent
if str(_THIS_DIR) not in sys.path:
    sys.path.insert(0, str(_THIS_DIR))

from xlsx_io import (  # noqa: E402
    XlsxConditionalFormat,
    XlsxError,
    XlsxValidation,
    XlsxWriterWorkbook,
    cell_ref,
    col_index_to_letter,
    read_xlsx,
)

DEFAULT_PROJECT_ROOT = Path(__file__).resolve().parents[3]
MAX_ROWS = 10_000
DEFAULT_INT_LIMIT = 1_000_000
MAX_CELL_CHARS = 30_000

BOOL_TRUE_LABELS = {"yes", "true", "y", "1"}
BOOL_FALSE_LABELS = {"no", "false", "n", "0"}


class WorkbookError(ValueError):
    """Raised on invalid schema, malformed workbook, validation error, or CLI failure."""


def _sheet_name_ref(title: str) -> str:
    escaped = title.replace("'", "''")
    return f"'{escaped}'"


def _safe_defined_name(raw: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_]", "_", raw)
    if not cleaned or not (cleaned[0].isalpha() or cleaned[0] == "_"):
        cleaned = f"n_{cleaned}"
    return cleaned


def _format_display_value(value: Any, col: dict[str, Any]) -> Any:
    ctype = col["type"]
    if ctype == "bool":
        return "Yes" if bool(value) else "No"
    if ctype == "enum":
        enum_map = col.get("enum_map")
        if isinstance(enum_map, dict) and enum_map:
            reverse = {v: k for k, v in enum_map.items()}
            if value in reverse:
                return reverse[value]
        return "" if value is None else str(value)
    if ctype == "string_list":
        if isinstance(value, list):
            return ", ".join(str(v) for v in value)
        return "" if value is None else str(value)
    if ctype in ("string", "id", "ref"):
        return "" if value is None else str(value)
    return value


def _column_style(col: dict[str, Any]) -> str:
    ctype = col["type"]
    read_only = bool(col.get("read_only", False)) or ctype in ("id", "formula")
    if read_only:
        if ctype == "formula":
            num_fmt = str(col.get("number_format", ""))
            if "#" in num_fmt or num_fmt == "0":
                return "readonly_int"
            if "." in num_fmt:
                return "readonly_float"
            return "readonly_wrap"
        if ctype == "int":
            return "readonly_int"
        if ctype == "float":
            return "readonly_float"
        if ctype == "string":
            return "readonly_wrap"
        return "readonly"
    if ctype == "int":
        return "edit_int"
    if ctype == "float":
        return "edit_float"
    if ctype == "bool":
        return "edit_center"
    if ctype in ("enum", "ref"):
        return "edit_id"
    return "edit_text"


def _default_col_width(col: dict[str, Any]) -> float:
    if "width" in col and col["width"]:
        return float(col["width"])
    ctype = col["type"]
    if ctype in ("id", "ref", "string_list"):
        return 26.0
    if ctype in ("string", "formula"):
        return 22.0
    return 15.0


def _collect_label_field(sheet_def: dict[str, Any]) -> str:
    for col in sheet_def.get("columns", []):
        if col.get("field") in ("display_name", "name", "title"):
            return str(col["field"])
    return str(sheet_def.get("id_field", "id"))


def write_workbook(document: dict[str, Any], destination: Path, *, overwrite: bool = False) -> None:
    """Build a formatted, validated .xlsx balance workbook from a Godot export document."""
    if destination.exists() and not overwrite:
        raise WorkbookError(
            f"File already exists: {destination}. Existing edits were preserved; "
            "pick a new destination or pass --overwrite."
        )
    if document.get("format") != 1:
        raise WorkbookError("Unsupported document format version (expected format = 1).")
    schema = document.get("schema")
    data = document.get("data")
    if not isinstance(schema, dict) or not isinstance(data, dict):
        raise WorkbookError("Export document is missing 'schema' or 'data'.")
    sheets_cfg: list[dict[str, Any]] = schema.get("sheets", [])
    matrices_cfg: list[dict[str, Any]] = schema.get("matrices", [])
    if not sheets_cfg:
        raise WorkbookError("Schema defines no sheets to export.")

    book = XlsxWriterWorkbook()
    workbook_id = str(uuid.uuid4())
    title_text = str(schema.get("title") or "Godot Excel Balance Workbook")

    # 1. Guide sheet
    guide = book.add_sheet("Guide", show_gridlines=True, freeze_row=2, freeze_col=2)
    guide.set_col_width(1, 28)
    guide.set_col_width(2, 96)
    guide.set_row_height(1, 34)
    guide.set_cell(1, 1, title_text, style="title")
    guide.set_cell(1, 2, "Quick Reference & Editing Rules", style="title")

    guide_rows: list[tuple[str, str]] = [
        ("1. Edit yellow cells", "Yellow columns are editable balance values. Gray columns are IDs, read-only fields, or calculated formulas and are not imported."),
        ("2. Save in Excel / Calc", "Save the .xlsx file directly (no CSV export needed). Use the Godot 'Excel Balance' dock or CLI to validate and apply."),
        ("3. Atomic validation", "All sheets and rules must pass before any .tres Resource is modified. Errors report the exact sheet, row, and column."),
        ("4. 3-way conflict safety", "This workbook embeds its export baseline. Untouched cells never overwrite changes made in Godot; conflicting edits block the batch."),
        ("5. Adding / removing rows", "Do not add, delete, or rename ID rows in master sheets. Create or remove .tres Resources in Godot, then export a fresh workbook."),
        ("6. Formulas", "Never enter formulas (=...) into yellow editable cells. Formula columns are read-only previews for designers."),
    ]
    for sdef in sheets_cfg:
        desc = str(sdef.get("description") or f"Resources from {sdef.get('folder', '')}")
        guide_rows.append((f"Sheet: {sdef['title']}", desc))
    for mdef in matrices_cfg:
        desc = str(mdef.get("description") or f"2D matrix for {mdef['row_sheet']}.{mdef['dict_field']}")
        guide_rows.append((f"Matrix: {mdef['title']}", desc))
    guide_rows.append(("Sheet: References", "Read-only catalog of all IDs and display names across sheets for quick lookup."))

    for idx, (label, detail) in enumerate(guide_rows, 2):
        guide.set_cell(idx, 1, label, style="guide_key")
        guide.set_cell(idx, 2, detail, style="guide_val")
        guide.set_row_height(idx, 30)

    # Pre-plan choices lists for dropdown validations
    choice_columns: list[tuple[str, list[str]]] = []
    choice_name_by_sheet: dict[str, str] = {}
    for sdef in sheets_cfg:
        sid = str(sdef["id"])
        records = data.get(sid, {})
        def_name = _safe_defined_name(f"choice_{sid}")
        choice_name_by_sheet[sid] = def_name
        choice_columns.append((def_name, sorted(records.keys())))

    # 2. Data sheets
    for sdef in sheets_cfg:
        sid = str(sdef["id"])
        stitle = str(sdef["title"])
        columns: list[dict[str, Any]] = sdef.get("columns", [])
        records: dict[str, dict[str, Any]] = data.get(sid, {})

        sheet = book.add_sheet(
            stitle,
            show_gridlines=False,
            freeze_row=2,
            freeze_col=2,
            use_table=True,
            table_name=f"Tbl_{sid}",
        )
        sheet.set_row_height(1, 34)
        for col_idx, col in enumerate(columns, 1):
            sheet.set_cell(1, col_idx, str(col["label"]), style="header")
            sheet.set_col_width(col_idx, _default_col_width(col))

        for row_idx, rec_id in enumerate(sorted(records.keys()), 2):
            rec = records[rec_id]
            sheet.set_row_height(row_idx, 24)
            for col_idx, col in enumerate(columns, 1):
                ctype = col["type"]
                style = _column_style(col)
                if ctype == "formula":
                    formula_tpl = str(col.get("formula", ""))
                    expr = formula_tpl.replace("{row}", str(row_idx))
                    if expr.startswith("="):
                        expr = expr[1:]
                    sheet.set_cell(row_idx, col_idx, None, style=style, formula=expr)
                elif ctype == "id":
                    sheet.set_cell(row_idx, col_idx, rec_id, style=style)
                else:
                    raw_val = rec.get(col["field"])
                    sheet.set_cell(row_idx, col_idx, _format_display_value(raw_val, col), style=style)

        # Data validations for editable columns
        max_validation_row = max(MAX_ROWS, len(records) + 10)
        for col_idx, col in enumerate(columns, 1):
            ctype = col["type"]
            if ctype in ("id", "formula") or col.get("read_only", False):
                continue
            letter = col_index_to_letter(col_idx)
            sqref = f"{letter}2:{letter}{max_validation_row}"
            if ctype == "bool":
                sheet.validations.append(
                    XlsxValidation(
                        val_type="list",
                        sqref=sqref,
                        formula1='"Yes,No"',
                        allow_blank=False,
                        error_title="Invalid Boolean",
                        error_message="Please select Yes or No.",
                    )
                )
            elif ctype == "enum":
                options = _enum_labels(col)
                inline = ",".join(options)
                if len(inline) <= 200 and '"' not in inline:
                    formula1 = f'"{inline}"'
                else:
                    def_name = _safe_defined_name(f"choice_enum_{sid}_{col['field']}")
                    choice_columns.append((def_name, options))
                    formula1 = def_name
                sheet.validations.append(
                    XlsxValidation(
                        val_type="list",
                        sqref=sqref,
                        formula1=formula1,
                        allow_blank=bool(col.get("allow_empty", False)),
                        error_title="Invalid Choice",
                        error_message=f"Allowed values: {', '.join(options[:8])}",
                    )
                )
            elif ctype == "ref":
                ref_sheet = str(col.get("ref_sheet", ""))
                if ref_sheet in choice_name_by_sheet:
                    sheet.validations.append(
                        XlsxValidation(
                            val_type="list",
                            sqref=sqref,
                            formula1=choice_name_by_sheet[ref_sheet],
                            allow_blank=bool(col.get("allow_empty", True)),
                            error_title="Unknown Reference ID",
                            error_message=f"Pick a valid ID from the '{ref_sheet}' sheet.",
                        )
                    )
            elif ctype == "int":
                lo = int(col.get("min", -DEFAULT_INT_LIMIT))
                hi = int(col.get("max", DEFAULT_INT_LIMIT))
                sheet.validations.append(
                    XlsxValidation(
                        val_type="whole",
                        operator="between",
                        sqref=sqref,
                        formula1=str(lo),
                        formula2=str(hi),
                        allow_blank=False,
                        error_title="Invalid Integer",
                        error_message=f"Enter a whole number between {lo} and {hi}.",
                    )
                )
            elif ctype == "float":
                lo = float(col.get("min", -DEFAULT_INT_LIMIT))
                hi = float(col.get("max", DEFAULT_INT_LIMIT))
                sheet.validations.append(
                    XlsxValidation(
                        val_type="decimal",
                        operator="between",
                        sqref=sqref,
                        formula1=f"{lo:g}",
                        formula2=f"{hi:g}",
                        allow_blank=False,
                        error_title="Invalid Decimal",
                        error_message=f"Enter a number between {lo:g} and {hi:g}.",
                    )
                )

    # 3. Optional 2D Matrix sheets
    for m_idx, mdef in enumerate(matrices_cfg):
        _write_matrix_sheet(book, mdef, data, m_idx)

    # 4. References sheet
    ref_sheet = book.add_sheet(
        "References",
        show_gridlines=False,
        freeze_row=2,
        freeze_col=2,
        use_table=True,
        table_name="Tbl_References",
    )
    ref_sheet.set_row_height(1, 32)
    ref_sheet.set_col_width(1, 18)
    ref_sheet.set_col_width(2, 28)
    ref_sheet.set_col_width(3, 34)
    ref_sheet.set_cell(1, 1, "Sheet", style="header")
    ref_sheet.set_cell(1, 2, "ID", style="header")
    ref_sheet.set_cell(1, 3, "Display Name", style="header")
    ref_row = 2
    for sdef in sheets_cfg:
        sid = str(sdef["id"])
        label_field = _collect_label_field(sdef)
        for rec_id, rec in sorted(data.get(sid, {}).items()):
            ref_sheet.set_row_height(ref_row, 22)
            ref_sheet.set_cell(ref_row, 1, sid, style="readonly")
            ref_sheet.set_cell(ref_row, 2, rec_id, style="readonly")
            ref_sheet.set_cell(ref_row, 3, str(rec.get(label_field, rec_id)), style="readonly_wrap")
            ref_row += 1

    # 5. Hidden _choices sheet + definedNames
    choices_sheet = book.add_sheet("_choices", state="veryHidden")
    for col_idx, (def_name, values) in enumerate(choice_columns, 1):
        items = values if values else [""]
        for row_idx, val in enumerate(items, 1):
            choices_sheet.set_cell(row_idx, col_idx, val)
        letter = col_index_to_letter(col_idx)
        book.add_defined_name(def_name, f"'_choices'!${letter}$1:${letter}${len(items)}")

    # 6. Hidden _baseline sheet
    baseline_sheet = book.add_sheet("_baseline", state="veryHidden")
    baseline_sheet.append_row(["format", 1])
    baseline_sheet.append_row(["workbook_id", workbook_id])

    schema_encoded = json.dumps(schema, ensure_ascii=False, separators=(",", ":"))
    for chunk_idx in range(0, max(1, len(schema_encoded)), MAX_CELL_CHARS):
        chunk = schema_encoded[chunk_idx : chunk_idx + MAX_CELL_CHARS]
        baseline_sheet.append_row(["schema_chunk", chunk_idx // MAX_CELL_CHARS, chunk])

    for sdef in sheets_cfg:
        sid = str(sdef["id"])
        for rec_id, rec in sorted(data.get(sid, {}).items()):
            encoded = json.dumps(rec, ensure_ascii=False, separators=(",", ":"))
            if len(encoded) > 32_000:
                raise WorkbookError(f"Record '{sid}/{rec_id}' exceeds Excel cell size limit (32,000 chars).")
            baseline_sheet.append_row(["record", sid, rec_id, encoded])

    book.save(destination)


def _write_matrix_sheet(
    book: XlsxWriterWorkbook,
    mdef: dict[str, Any],
    data: dict[str, dict[str, Any]],
    m_idx: int,
) -> None:
    title = str(mdef["title"])
    row_sheet_id = str(mdef["row_sheet"])
    col_sheet_id = str(mdef["col_sheet"])
    row_label_field = str(mdef.get("row_label_field", "display_name"))
    col_label_field = str(mdef.get("col_label_field", "display_name"))
    dict_field = str(mdef["dict_field"])
    disabled_label = str(mdef.get("disabled_label", "Disabled")).replace('"', "'")
    lo = int(mdef.get("min", -DEFAULT_INT_LIMIT))
    hi = int(mdef.get("max", DEFAULT_INT_LIMIT))

    style_name = f"matrix_cell_{m_idx}"
    book.register_style(
        style_name,
        font_id=0,
        fill_id=4,
        border_id=1,
        num_fmt=f'#,##0;"{disabled_label}";"{disabled_label}"',
        horizontal="center",
        vertical="center",
    )

    # Plain matrix with 2 reference header rows (never an Excel Table).
    sheet = book.add_sheet(title, show_gridlines=False, freeze_row=3, freeze_col=3, use_table=False)
    col_ids = sorted(data.get(col_sheet_id, {}).keys())
    row_ids = sorted(data.get(row_sheet_id, {}).keys())

    row_id_header = f"{row_sheet_id} ID"
    row_name_header = f"{row_sheet_id} Name (Ref)"
    col_name_header = f"{col_sheet_id} Name (Ref)"

    sheet.set_row_height(1, 36)
    sheet.set_row_height(2, 28)
    sheet.set_col_width(1, 24)
    sheet.set_col_width(2, 24)

    sheet.set_cell(1, 1, row_id_header, style="header")
    sheet.set_cell(1, 2, row_name_header, style="header")
    sheet.set_cell(2, 1, col_name_header, style="readonly_bold")
    sheet.set_cell(2, 2, "", style="readonly_bold")

    for c_offset, cid in enumerate(col_ids, 3):
        col_rec = data[col_sheet_id][cid]
        sheet.set_cell(1, c_offset, cid, style="header_center")
        sheet.set_cell(2, c_offset, str(col_rec.get(col_label_field, cid)), style="readonly_bold")
        sheet.set_col_width(c_offset, min(28.0, max(15.0, float(len(cid) + 4))))

    for r_offset, rid in enumerate(row_ids, 3):
        row_rec = data[row_sheet_id][rid]
        mapping = row_rec.get(dict_field) or {}
        sheet.set_row_height(r_offset, 26)
        sheet.set_cell(r_offset, 1, rid, style="readonly")
        sheet.set_cell(r_offset, 2, str(row_rec.get(row_label_field, rid)), style="readonly_wrap")
        for c_offset, cid in enumerate(col_ids, 3):
            val = int(mapping.get(cid, 0))
            sheet.set_cell(r_offset, c_offset, val, style=style_name)

    if col_ids and row_ids:
        region = f"C3:{cell_ref(len(row_ids) + 2, len(col_ids) + 2)}"
        sheet.conditional_formats.append(
            XlsxConditionalFormat(sqref=region, operator="lessThanOrEqual", formula="0", dxf_id=0)
        )
        sheet.validations.append(
            XlsxValidation(
                val_type="whole",
                operator="between",
                sqref=region,
                formula1=str(lo),
                formula2=str(hi),
                allow_blank=False,
                error_title="Invalid Matrix Value",
                error_message=f"Enter an integer between {lo} and {hi} (<= 0 means {disabled_label}).",
            )
        )


def _enum_labels(col: dict[str, Any]) -> list[str]:
    enum_map = col.get("enum_map")
    if isinstance(enum_map, dict) and enum_map:
        return [str(k) for k in enum_map.keys()]
    return [str(v) for v in col.get("values", [])]


def _convert_cell(value: Any, col: dict[str, Any], where: str, valid_refs: dict[str, set[str]]) -> Any:
    if isinstance(value, str) and value.startswith("="):
        raise WorkbookError(f"{where}: editable cells must contain literal values, not formulas ('{value}').")
    ctype = col["type"]

    if ctype == "id":
        text = "" if value is None else str(value)
        if not text.strip():
            raise WorkbookError(f"{where}: ID cannot be empty.")
        if text != text.strip():
            raise WorkbookError(f"{where}: ID cannot have leading or trailing spaces.")
        return text

    if ctype == "int":
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise WorkbookError(f"{where}: expected an integer, got {value!r}.")
        if int(value) != value:
            raise WorkbookError(f"{where}: expected a whole integer, got {value!r}.")
        iv = int(value)
        lo = int(col.get("min", -DEFAULT_INT_LIMIT))
        hi = int(col.get("max", DEFAULT_INT_LIMIT))
        if not (lo <= iv <= hi):
            raise WorkbookError(f"{where}: value {iv} is outside allowed range [{lo}, {hi}].")
        return iv

    if ctype == "float":
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise WorkbookError(f"{where}: expected a number, got {value!r}.")
        fv = float(value)
        lo = float(col.get("min", -DEFAULT_INT_LIMIT))
        hi = float(col.get("max", DEFAULT_INT_LIMIT))
        if not (lo <= fv <= hi):
            raise WorkbookError(f"{where}: value {fv} is outside allowed range [{lo:g}, {hi:g}].")
        decimals = col.get("decimals")
        if decimals is not None:
            factor = 10 ** int(decimals)
            if abs(fv * factor - round(fv * factor)) > 1e-6:
                raise WorkbookError(f"{where}: at most {int(decimals)} decimal place(s) allowed (got {fv}).")
            fv = round(fv, int(decimals))
        return fv

    if ctype == "bool":
        if isinstance(value, bool):
            return value
        if isinstance(value, str):
            norm = value.strip().lower()
            if norm in BOOL_TRUE_LABELS:
                return True
            if norm in BOOL_FALSE_LABELS:
                return False
        raise WorkbookError(f"{where}: expected 'Yes' or 'No', got {value!r}.")

    if ctype == "enum":
        text = "" if value is None else str(value).strip()
        if not text and col.get("allow_empty", False):
            return ""
        enum_map = col.get("enum_map")
        if isinstance(enum_map, dict) and enum_map:
            if text not in enum_map:
                raise WorkbookError(
                    f"{where}: invalid value {text!r}. Allowed: {', '.join(enum_map.keys())}."
                )
            return enum_map[text]
        allowed = [str(v) for v in col.get("values", [])]
        if text not in allowed:
            raise WorkbookError(f"{where}: invalid value {text!r}. Allowed: {', '.join(allowed)}.")
        return text

    if ctype == "ref":
        text = "" if value is None else str(value)
        if text != text.strip():
            raise WorkbookError(f"{where}: reference ID cannot have leading or trailing spaces.")
        if not text:
            if col.get("allow_empty", True):
                return ""
            raise WorkbookError(f"{where}: reference ID is required.")
        ref_sheet = str(col.get("ref_sheet", ""))
        if ref_sheet and text not in valid_refs.get(ref_sheet, set()):
            raise WorkbookError(f"{where}: unknown reference ID '{text}' (not found in '{ref_sheet}').")
        return text

    if ctype == "string_list":
        text = "" if value is None else str(value)
        entries = [part.strip() for part in text.split(",") if part.strip()]
        if len(entries) != len(set(entries)):
            raise WorkbookError(f"{where}: list contains duplicate entries.")
        ref_sheet = str(col.get("ref_sheet", ""))
        if ref_sheet:
            known = valid_refs.get(ref_sheet, set())
            for entry in entries:
                if entry not in known:
                    raise WorkbookError(f"{where}: unknown reference ID '{entry}' in list (not found in '{ref_sheet}').")
        return entries

    # Default: string
    text = "" if value is None else str(value)
    if col.get("required", False) and not text.strip():
        raise WorkbookError(f"{where}: text cannot be blank.")
    return text


def _read_matrix_sheet(
    book: Any,
    mdef: dict[str, Any],
    data: dict[str, dict[str, Any]],
) -> dict[str, dict[str, int]]:
    title = str(mdef["title"])
    row_sheet_id = str(mdef["row_sheet"])
    col_sheet_id = str(mdef["col_sheet"])
    lo = int(mdef.get("min", -DEFAULT_INT_LIMIT))
    hi = int(mdef.get("max", DEFAULT_INT_LIMIT))

    if title not in book:
        raise WorkbookError(f"Missing matrix sheet '{title}'.")
    sheet = book[title]
    if sheet.max_row > MAX_ROWS:
        raise WorkbookError(f"Sheet '{title}': exceeds maximum supported rows ({MAX_ROWS}).")

    header = sheet.row_values(1)
    expected_prefix = [f"{row_sheet_id} ID", f"{row_sheet_id} Name (Ref)"]
    if header[:2] != expected_prefix:
        raise WorkbookError(
            f"Sheet '{title}': header columns A1:B1 were modified (expected {expected_prefix})."
        )
    while len(header) > 2 and header[-1] is None:
        header.pop()

    col_ids: list[str] = []
    for col_idx, raw_cid in enumerate(header[2:], 3):
        cid = _convert_cell(raw_cid, {"type": "id"}, f"{title} row 1 col {col_idx} ID", {})
        col_ids.append(cid)

    expected_cols = set(data.get(col_sheet_id, {}).keys())
    if len(col_ids) != len(set(col_ids)) or set(col_ids) != expected_cols:
        raise WorkbookError(
            f"Sheet '{title}' row 1: column IDs must match all '{col_sheet_id}' IDs with no duplicates or omissions."
        )

    expected_rows = set(data.get(row_sheet_id, {}).keys())
    result: dict[str, dict[str, int]] = {rid: {} for rid in expected_rows}
    seen_rows: set[str] = set()
    int_col_spec = {"type": "int", "min": lo, "max": hi}

    for row_idx, values in sheet.iter_rows(min_row=3, max_col=len(header)):
        if all(v is None for v in values):
            continue
        rid = _convert_cell(values[0], {"type": "id"}, f"{title} row {row_idx} ID", {})
        if rid not in expected_rows or rid in seen_rows:
            raise WorkbookError(f"{title} row {row_idx}: unknown or duplicate row ID '{rid}'.")
        seen_rows.add(rid)
        for col_offset, (cid, raw_val) in enumerate(zip(col_ids, values[2:]), 3):
            where = f"{title} row {row_idx} col {col_offset} ({rid} / {cid})"
            val = _convert_cell(raw_val, int_col_spec, where, {})
            if val > 0:
                result[rid][cid] = val

    missing = sorted(expected_rows - seen_rows)
    if missing:
        raise WorkbookError(f"Sheet '{title}': rows cannot be deleted; missing {', '.join(missing)}.")
    return result


def read_workbook(source: Path) -> dict[str, Any]:
    """Read and validate an .xlsx balance workbook back into a Godot payload dict."""
    try:
        book = read_xlsx(source)
    except XlsxError as exc:
        raise WorkbookError(str(exc)) from exc

    if "_baseline" not in book:
        raise WorkbookError("Missing hidden '_baseline' sheet. Please use a workbook exported by Excel Balance.")
    base_sheet = book["_baseline"]
    if base_sheet.cell_value(1, 1) != "format" or base_sheet.cell_value(1, 2) != 1:
        raise WorkbookError("Unsupported or missing workbook format version in '_baseline'.")
    workbook_id = str(base_sheet.cell_value(2, 2) or "")
    try:
        uuid.UUID(workbook_id)
    except ValueError as exc:
        raise WorkbookError(f"Invalid workbook UUID in '_baseline': {workbook_id!r}.") from exc

    schema_chunks: dict[int, str] = {}
    raw_records: list[tuple[str, str, str]] = []
    for row_idx, row_vals in base_sheet.iter_rows(min_row=3, max_col=4):
        kind = row_vals[0]
        if kind is None:
            continue
        if kind == "schema_chunk":
            chunk_idx = int(row_vals[1])
            schema_chunks[chunk_idx] = str(row_vals[2] or "")
        elif kind == "record":
            raw_records.append((str(row_vals[1]), str(row_vals[2]), str(row_vals[3] or "{}")))
        else:
            raise WorkbookError(f"Corrupt '_baseline' metadata at row {row_idx}: unknown entry {kind!r}.")

    if not schema_chunks:
        raise WorkbookError("Missing schema metadata in '_baseline'. Please export a fresh workbook.")
    try:
        schema = json.loads("".join(schema_chunks[i] for i in sorted(schema_chunks)))
    except json.JSONDecodeError as exc:
        raise WorkbookError(f"Corrupt schema JSON in '_baseline': {exc}") from exc

    sheets_cfg: list[dict[str, Any]] = schema.get("sheets", [])
    matrices_cfg: list[dict[str, Any]] = schema.get("matrices", [])
    baseline: dict[str, dict[str, dict[str, Any]]] = {str(s["id"]): {} for s in sheets_cfg}

    for sid, rec_id, encoded in raw_records:
        if sid not in baseline or rec_id in baseline[sid]:
            raise WorkbookError(f"Corrupt or duplicate baseline record '{sid}/{rec_id}'.")
        baseline[sid][rec_id] = json.loads(encoded)

    valid_refs = {sid: set(records.keys()) for sid, records in baseline.items()}
    data = copy.deepcopy(baseline)

    for sdef in sheets_cfg:
        sid = str(sdef["id"])
        stitle = str(sdef["title"])
        columns: list[dict[str, Any]] = sdef.get("columns", [])
        if stitle not in book:
            raise WorkbookError(f"Missing required sheet '{stitle}'.")
        sheet = book[stitle]
        if sheet.max_row > MAX_ROWS:
            raise WorkbookError(f"Sheet '{stitle}': exceeds maximum supported rows ({MAX_ROWS}).")

        expected_headers = [str(col["label"]) for col in columns]
        actual_headers = sheet.row_values(1, max_col=len(columns))
        if actual_headers != expected_headers:
            raise WorkbookError(
                f"Sheet '{stitle}': column headers or order were changed.\n"
                f"  Expected: {expected_headers}\n"
                f"  Found:    {actual_headers}"
            )

        id_col_idx = next((i for i, c in enumerate(columns) if c["type"] == "id"), 0)
        seen_ids: set[str] = set()

        for row_idx, cells in sheet.iter_rows(min_row=2, max_col=len(columns)):
            if all(v is None for v in cells):
                continue
            rec_id = _convert_cell(
                cells[id_col_idx],
                columns[id_col_idx],
                f"{stitle} row {row_idx} '{columns[id_col_idx]['label']}'",
                valid_refs,
            )
            if rec_id not in baseline[sid] or rec_id in seen_ids:
                raise WorkbookError(
                    f"{stitle} row {row_idx}: unknown or duplicate ID '{rec_id}'. "
                    "Master sheet rows cannot be added, removed, or renamed in Excel."
                )
            seen_ids.add(rec_id)
            parsed: dict[str, Any] = {}
            for col, raw_val in zip(columns, cells):
                if col["type"] in ("id", "formula"):
                    continue
                where = f"{stitle} row {row_idx} '{col['label']}'"
                parsed[col["field"]] = _convert_cell(raw_val, col, where, valid_refs)
            data[sid][rec_id].update(parsed)

        missing_ids = sorted(set(baseline[sid].keys()) - seen_ids)
        if missing_ids:
            raise WorkbookError(
                f"Sheet '{stitle}': rows cannot be deleted; missing IDs: {', '.join(missing_ids)}."
            )

    for mdef in matrices_cfg:
        row_sheet_id = str(mdef["row_sheet"])
        dict_field = str(mdef["dict_field"])
        matrix_values = _read_matrix_sheet(book, mdef, data)
        for rid, mapping in matrix_values.items():
            data[row_sheet_id][rid][dict_field] = mapping

    return {
        "format": 1,
        "workbook_id": workbook_id,
        "baseline": baseline,
        "data": data,
    }


def resolve_godot(explicit: str | None) -> str:
    """Resolve the Godot 4 executable via --godot, GODOT_BIN env var, or PATH."""
    configured = explicit or os.getenv("GODOT_BIN")
    if configured:
        resolved = configured if Path(configured).is_file() else shutil.which(configured)
        if not resolved:
            raise WorkbookError(f"Configured Godot executable does not exist: {configured}")
        return resolved
    for name in ("godot", "godot4", "godot_console"):
        found = shutil.which(name)
        if found:
            return found
    raise WorkbookError(
        "Godot executable not found. Pass --godot <path>, set the GODOT_BIN environment variable, "
        "or add 'godot' to your PATH."
    )


def run_godot_cli(
    action: str,
    *,
    request: Path | None,
    output: Path,
    godot: str | None,
    project: Path,
    schema: str | None,
    timeout_sec: int = 30,
) -> dict[str, Any]:
    """Invoke the Godot headless CLI bridge scene with --quit-after safety fuse."""
    command = [
        resolve_godot(godot),
        "--headless",
        "--path",
        str(project),
        "--quit-after",
        "600",
        "res://addons/excel_balance/cli/excel_balance_cli.tscn",
        "--",
        f"--action={action}",
        f"--out={output}",
    ]
    if request is not None:
        command.append(f"--input={request}")
    if schema:
        command.append(f"--schema={schema}")
    try:
        proc = subprocess.run(
            command,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_sec,
        )
    except subprocess.TimeoutExpired as exc:
        raise WorkbookError(
            f"Godot CLI timed out after {timeout_sec}s and was terminated."
        ) from exc

    log = proc.stdout + proc.stderr
    response = json.loads(output.read_text(encoding="utf-8")) if output.exists() else {}
    if response.get("errors"):
        raise WorkbookError("\n".join(str(err) for err in response["errors"]))
    error_markers = ("SCRIPT ERROR", "USER ERROR", "Parse Error")
    if proc.returncode != 0 or any(m in log for m in error_markers) or not output.exists():
        raise WorkbookError("Godot CLI failed:\n" + log[-6000:])
    return response


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(
        description="Godot Excel Balance CLI — export, validate, and apply .xlsx balance workbooks."
    )
    parser.add_argument("action", choices=["build", "read", "export", "check", "apply"])
    parser.add_argument("--input", type=Path, help="Input JSON (build) or XLSX (read)")
    parser.add_argument("--out", type=Path, help="Output XLSX (build) or JSON (read)")
    parser.add_argument("--status", type=Path, help="Optional UTF-8 JSON status file for Editor subprocesses")
    parser.add_argument(
        "--workbook",
        type=Path,
        default=DEFAULT_PROJECT_ROOT / "demo" / "balance_workbook.xlsx",
        help="Path to the .xlsx balance workbook (default: demo/balance_workbook.xlsx)",
    )
    parser.add_argument("--schema", help="Schema config path (res://... or filesystem path; optional)")
    parser.add_argument("--godot", help="Path to the Godot 4 executable (or set GODOT_BIN)")
    parser.add_argument(
        "--project",
        type=Path,
        default=DEFAULT_PROJECT_ROOT,
        help="Path to the Godot project root containing project.godot",
    )
    parser.add_argument("--overwrite", action="store_true", help="Allow overwriting an existing .xlsx on export/build")

    args = parser.parse_args(argv)
    if args.action in ("build", "read") and (args.input is None or args.out is None):
        parser.error("Actions 'build' and 'read' require both --input and --out.")

    try:
        if args.action == "build":
            document = json.loads(args.input.read_text(encoding="utf-8"))
            write_workbook(document, args.out, overwrite=args.overwrite)
        elif args.action == "read":
            payload = read_workbook(args.input)
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        else:
            with tempfile.TemporaryDirectory(prefix="excel_balance_") as tmp_dir:
                folder = Path(tmp_dir)
                if args.action == "export":
                    document = run_godot_cli(
                        "export",
                        request=None,
                        output=folder / "result.json",
                        godot=args.godot,
                        project=args.project,
                        schema=args.schema,
                    )
                    write_workbook(document, args.workbook, overwrite=args.overwrite)
                    print(f"Exported workbook: {args.workbook}")
                else:
                    payload = read_workbook(args.workbook)
                    request_path = folder / "request.json"
                    request_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
                    response = run_godot_cli(
                        args.action,
                        request=request_path,
                        output=folder / "result.json",
                        godot=args.godot,
                        project=args.project,
                        schema=args.schema,
                    )
                    steps = response.get("steps", [])
                    if args.action == "check":
                        print(f"Validation passed ({len(steps)} field change(s), no files written).")
                    else:
                        print(f"Applied {len(steps)} field change(s) to .tres resources.")
                    for step in steps:
                        print(
                            f"  - {step['sheet']}/{step['id']}.{step['field']}: "
                            f"{json.dumps(step['before'])} -> {json.dumps(step['after'])}"
                        )
        if args.status:
            args.status.parent.mkdir(parents=True, exist_ok=True)
            args.status.write_text(json.dumps({"error": ""}, ensure_ascii=False), encoding="utf-8")
        return 0
    except (WorkbookError, XlsxError, OSError, ValueError, KeyError) as exc:
        if args.status:
            args.status.parent.mkdir(parents=True, exist_ok=True)
            args.status.write_text(json.dumps({"error": str(exc)}, ensure_ascii=False), encoding="utf-8")
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
