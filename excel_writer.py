"""
excel_writer.py
---------------
Write the extraction result to a formatted Excel workbook.
"""

import os
from typing import Any, Dict, List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NAVY = "1F3864"
WHITE = "FFFFFF"
LIGHT_BLUE = "D9E1F2"
LIGHT_GRAY = "F5F7FA"
YELLOW_RISK = "FFF2CC"
RED_ALERT = "FFDCE1"
MID_GRAY = "D6D6D6"

HIGH_RISK_CATEGORIES = {"Termination", "Liability", "Prohibited Acts", "Indemnity"}


def _border(color=MID_GRAY, style="thin"):
    # Shared border style used across all sheets.
    side = Side(style=style, color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def _hdr(cell, text, bg=NAVY, fg=WHITE, size=10, bold=True):
    # Write a styled header cell so each sheet uses the same look.
    cell.value = text
    cell.font = Font(name="Arial", bold=bold, color=fg, size=size)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = _border(NAVY)


def _cell(cell, value, bg=WHITE, bold=False, wrap=True, align="left", size=9, color="000000"):
    # Write one normal data cell with consistent formatting.
    cell.value = value
    cell.font = Font(name="Arial", bold=bold, color=color, size=size)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical="top", wrap_text=wrap)
    cell.border = _border()


def _list_str(items: Any, bullet: str = "- ") -> str:
    # Excel cells need strings, so join list values into a readable multi-line block.
    if not items:
        return ""
    if isinstance(items, list):
        return "\n".join(f"{bullet}{item}" for item in items if item)
    return str(items)


def _write_attributes(ws, attributes: Dict[str, Any], contract_type: str, source: str):
    # The attributes sheet is a simple key/value view of the extracted contract facts.
    ws.title = "Attributes"
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 68

    _hdr(ws["A1"], "Attribute", size=11)
    _hdr(ws["B1"], "Value", size=11)
    ws.row_dimensions[1].height = 28

    built_in = [("contract_type", contract_type), ("source_file", source)]
    all_rows = built_in + [(k, v) for k, v in attributes.items() if k != "contract_type"]

    for idx, (key, value) in enumerate(all_rows, 2):
        bg = LIGHT_BLUE if idx == 2 else (LIGHT_GRAY if idx % 2 == 0 else WHITE)
        label = key.replace("_", " ").title()
        value_str = str(value) if value is not None else ""
        _cell(ws[f"A{idx}"], label, bg=bg, bold=(idx == 2))
        _cell(ws[f"B{idx}"], value_str, bg=bg)
        ws.row_dimensions[idx].height = max(18, min(90, 15 * (value_str.count("\n") + 1)))

    ws.auto_filter.ref = f"A1:B{len(all_rows) + 1}"


CLAUSE_COLS = [
    ("Clause #", 10),
    ("Heading", 28),
    ("Category", 20),
    ("Summary", 44),
    ("Key Obligations", 40),
    ("Risk Flags", 36),
    ("Source Text", 70),
]


def _write_clauses(ws, clauses: List[Dict[str, Any]]):
    # The clauses sheet keeps the model output next to the original clause text for review.
    ws.title = "Clauses"
    ws.freeze_panes = "A2"

    for idx, (header_text, width) in enumerate(CLAUSE_COLS, 1):
        col = get_column_letter(idx)
        ws.column_dimensions[col].width = width
        _hdr(ws.cell(row=1, column=idx), header_text, size=10)
    ws.row_dimensions[1].height = 28

    for row_idx, clause in enumerate(clauses, 2):
        has_risk = bool(clause.get("risk_flags"))
        high_risk = clause.get("category", "") in HIGH_RISK_CATEGORIES and has_risk
        bg = RED_ALERT if high_risk else (YELLOW_RISK if has_risk else (LIGHT_GRAY if row_idx % 2 == 0 else WHITE))

        values = [
            str(clause.get("clause_number", "")),
            str(clause.get("heading", "")),
            str(clause.get("category", "")),
            str(clause.get("summary", "")),
            _list_str(clause.get("key_obligations", [])),
            _list_str(clause.get("risk_flags", []), bullet="! "),
            str(clause.get("source_text", "")),
        ]

        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            is_risk_col = col_idx == 6 and has_risk
            _cell(
                cell,
                value,
                bg=bg,
                bold=(col_idx in (1, 2)),
                color="CC0000" if is_risk_col else "000000",
            )

        line_count = max(1, max(value.count("\n") + 1 for value in values if isinstance(value, str)))
        ws.row_dimensions[row_idx].height = max(28, min(180, 16 * line_count))

    ws.auto_filter.ref = f"A1:{get_column_letter(len(CLAUSE_COLS))}1"


def _write_summary(ws, data: Dict[str, Any], source: str):
    # The summary sheet gives a quick top-level view of what was extracted.
    ws.title = "Summary"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 52

    clauses = data.get("clauses", [])
    risk_count = sum(1 for clause in clauses if clause.get("risk_flags"))
    categories: Dict[str, int] = {}
    for clause in clauses:
        category = clause.get("category", "Other")
        categories[category] = categories.get(category, 0) + 1

    rows = [
        ("Contract Type", data.get("contract_type", "Unknown")),
        ("Source File", source),
        ("Total Clauses", len(clauses)),
        ("Clauses with Risk Flags", risk_count),
        ("Attributes Extracted", len(data.get("attributes", {}))),
        ("", ""),
        ("Clause Type Breakdown", ""),
    ] + [(f"  {name}", count) for name, count in sorted(categories.items())]

    _hdr(ws["A1"], "Metric", size=11)
    _hdr(ws["B1"], "Value", size=11)
    ws.row_dimensions[1].height = 26

    for idx, (key, value) in enumerate(rows, 2):
        is_section = key == "Clause Type Breakdown"
        bg = LIGHT_BLUE if is_section else (LIGHT_GRAY if idx % 2 == 0 else WHITE)
        _cell(ws[f"A{idx}"], key, bg=bg, bold=is_section or idx <= 3)
        _cell(ws[f"B{idx}"], str(value), bg=bg)
        ws.row_dimensions[idx].height = 20


def write_excel(data: Dict[str, Any], output_path: str, source_filename: str = "") -> str:
    # Create the workbook, populate all sheets, and save the final Excel output.
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    wb = Workbook()
    ws_summary = wb.active
    ws_attrs = wb.create_sheet()
    ws_clauses = wb.create_sheet()

    _write_summary(ws_summary, data, source_filename)
    _write_attributes(ws_attrs, data.get("attributes", {}), data.get("contract_type", ""), source_filename)
    _write_clauses(ws_clauses, data.get("clauses", []))

    ws_summary.sheet_view.tabSelected = True
    ws_attrs.sheet_view.tabSelected = False
    ws_clauses.sheet_view.tabSelected = False
    wb.active = ws_summary

    wb.save(output_path)
    return output_path
