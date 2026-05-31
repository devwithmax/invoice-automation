"""
Export extracted invoice data to Excel (.xlsx).
One row per invoice in a summary sheet + one detail sheet per invoice.
"""

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Font, PatternFill, Border, Side
)


# ── Style constants ───────────────────────────────────────────────────────────

HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")
WARN_FILL     = PatternFill("solid", fgColor="FFD700")
OK_FILL       = PatternFill("solid", fgColor="C6EFCE")
ERROR_FILL    = PatternFill("solid", fgColor="FFC7CE")
ALT_FILL      = PatternFill("solid", fgColor="EEF4FB")

HEADER_FONT   = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT    = Font(bold=True, size=13)
WARN_FONT     = Font(bold=True, color="7B6000")
THIN_BORDER   = Border(
    left   = Side(style="thin"),
    right  = Side(style="thin"),
    top    = Side(style="thin"),
    bottom = Side(style="thin"),
)

SUMMARY_COLUMNS = [
    ("File",            18),
    ("Status",          10),
    ("Invoice #",       16),
    ("Date",            14),
    ("Due Date",        14),
    ("From",            22),
    ("To",              22),
    ("VAT From",        18),
    ("Currency",        10),
    ("Subtotal",        14),
    ("VAT %",            8),
    ("VAT Amount",      14),
    ("Total",           14),
    ("IBAN",            26),
    ("Payment Terms",   16),
    ("Warnings",        40),
]


def _style_header_row(ws, row: int, col_count: int):
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill   = HEADER_FILL
        cell.font   = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def _style_data_cell(cell, alt: bool = False, warning: bool = False):
    if warning:
        cell.fill = WARN_FILL
        cell.font = WARN_FONT
    elif alt:
        cell.fill = ALT_FILL
    cell.border    = THIN_BORDER
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def _money(value) -> str:
    if value is None:
        return ""
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return str(value)


# ── Summary sheet ─────────────────────────────────────────────────────────────

def _build_summary(ws, results: list[dict]):
    ws.title = "Summary"
    ws.row_dimensions[1].height = 14
    ws.row_dimensions[2].height = 22

    # Title
    ws.merge_cells("A1:P1")
    title_cell = ws["A1"]
    title_cell.value     = f"Invoice Processing Report — {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    title_cell.font      = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    title_cell.fill      = PatternFill("solid", fgColor="D6E4F0")

    # Header row
    for col_idx, (label, width) in enumerate(SUMMARY_COLUMNS, start=1):
        cell       = ws.cell(row=2, column=col_idx, value=label)
        ws.column_dimensions[cell.column_letter].width = width
    _style_header_row(ws, 2, len(SUMMARY_COLUMNS))

    # Data rows
    for row_idx, result in enumerate(results, start=3):
        alt  = (row_idx % 2 == 0)
        d    = result.get("extracted", {})
        warn = result.get("warnings", [])
        is_warn = bool(warn)

        values = [
            result.get("file", ""),
            result.get("status", ""),
            d.get("invoice_number", ""),
            d.get("invoice_date", ""),
            d.get("due_date", ""),
            d.get("company_from", ""),
            d.get("company_to", ""),
            d.get("vat_number_from", ""),
            d.get("currency", ""),
            _money(d.get("subtotal")),
            d.get("vat_rate", ""),
            _money(d.get("vat_amount")),
            _money(d.get("total_amount")),
            d.get("iban", ""),
            d.get("payment_terms", ""),
            " | ".join(warn) if warn else "",
        ]

        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            _style_data_cell(cell, alt=alt, warning=(is_warn and col_idx == len(values)))

        # Colour status cell
        status_cell = ws.cell(row=row_idx, column=2)
        if result.get("status") == "OK":
            status_cell.fill = OK_FILL
            status_cell.font = Font(bold=True, color="276221")
        elif result.get("status") == "WARNING":
            status_cell.fill = WARN_FILL
            status_cell.font = Font(bold=True, color="7B6000")
        else:
            status_cell.fill = ERROR_FILL

        ws.row_dimensions[row_idx].height = 18

    ws.freeze_panes = "A3"


# ── Per-invoice detail sheet ──────────────────────────────────────────────────

def _build_detail(ws, result: dict):
    d    = result.get("extracted", {})
    warn = result.get("warnings", [])

    # Trim sheet name to 31 chars (Excel limit)
    ws.title = result.get("file", "Invoice")[:31]
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 36

    rows = [
        ("File",           result.get("file", "")),
        ("Status",         result.get("status", "")),
        ("", ""),
        ("--- PARTIES ---", ""),
        ("Seller",         d.get("company_from", "")),
        ("VAT (Seller)",   d.get("vat_number_from", "")),
        ("Buyer",          d.get("company_to", "")),
        ("VAT (Buyer)",    d.get("vat_number_to", "")),
        ("", ""),
        ("--- INVOICE ---", ""),
        ("Invoice Number", d.get("invoice_number", "")),
        ("Invoice Date",   d.get("invoice_date", "")),
        ("Due Date",       d.get("due_date", "")),
        ("Payment Terms",  d.get("payment_terms", "")),
        ("", ""),
        ("--- FINANCIALS ---", ""),
        ("Currency",       d.get("currency", "")),
        ("Subtotal",       _money(d.get("subtotal"))),
        ("VAT Rate",       f"{d.get('vat_rate', '')}%" if d.get("vat_rate") else ""),
        ("VAT Amount",     _money(d.get("vat_amount"))),
        ("TOTAL",          _money(d.get("total_amount"))),
        ("IBAN",           d.get("iban", "")),
    ]

    for row_idx, (label, value) in enumerate(rows, start=1):
        if label.startswith("---"):
            cell = ws.cell(row=row_idx, column=1, value=label.replace("-", "").strip())
            cell.font  = Font(bold=True, color="1F4E79")
            cell.fill  = PatternFill("solid", fgColor="D6E4F0")
            ws.merge_cells(f"A{row_idx}:B{row_idx}")
        else:
            label_cell = ws.cell(row=row_idx, column=1, value=label)
            value_cell = ws.cell(row=row_idx, column=2, value=value)
            label_cell.font = Font(bold=True)
            if label == "TOTAL":
                value_cell.font = Font(bold=True, size=12, color="1F4E79")

    # Line items
    if d.get("line_items"):
        start = len(rows) + 2
        ws.cell(row=start, column=1, value="LINE ITEMS").font = Font(bold=True, color="1F4E79")

        headers = ["Description", "Qty", "Unit Price", "Total"]
        for col, h in enumerate(headers, start=1):
            cell = ws.cell(row=start + 1, column=col, value=h)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.border = THIN_BORDER

        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 14

        for item_idx, item in enumerate(d["line_items"], start=start + 2):
            values = [
                item.get("description", ""),
                item.get("quantity", ""),
                _money(item.get("unit_price")),
                _money(item.get("total")),
            ]
            alt = (item_idx % 2 == 0)
            for col, val in enumerate(values, start=1):
                cell = ws.cell(row=item_idx, column=col, value=val)
                _style_data_cell(cell, alt=alt)

    # Warnings
    if warn:
        warn_row = ws.max_row + 2
        ws.cell(row=warn_row, column=1, value="WARNINGS").font = Font(bold=True, color="C00000")
        for i, w in enumerate(warn, start=warn_row + 1):
            cell = ws.cell(row=i, column=1, value=f"• {w}")
            cell.font = Font(color="C00000")
            ws.merge_cells(f"A{i}:B{i}")


# ── Public export function ────────────────────────────────────────────────────

def export_to_excel(results: list[dict], output_dir: Path) -> Path:
    """
    Write all results to a timestamped .xlsx file.
    Returns the path to the created file.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path  = output_dir / f"invoices_{timestamp}.xlsx"

    wb = Workbook()
    ws_summary = wb.active
    _build_summary(ws_summary, results)

    for result in results:
        ws = wb.create_sheet()
        _build_detail(ws, result)

    wb.save(out_path)
    return out_path
