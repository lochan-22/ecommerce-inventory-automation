"""Styled multi-tab Excel reconciliation report generator."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.auditor import AuditFinding, IntegrityReport
from src.io_handler import WorkbookMetadata
from src.matcher import ReconciliationRecord

_HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="595959")
_BOLD_FONT = Font(name="Calibri", size=11, bold=True)
_BODY_FONT = Font(name="Calibri", size=11)

_MATCHED_FILL = PatternFill("solid", fgColor="E2EFDA")
_AMBIGUOUS_FILL = PatternFill("solid", fgColor="FFF2CC")
_UNMATCHED_FILL = PatternFill("solid", fgColor="FCE4D6")
_PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
_FAIL_FILL = PatternFill("solid", fgColor="FFC7CE")
_WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
_INFO_FILL = PatternFill("solid", fgColor="D9E1F2")

_THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def _style_header_row(ws: openpyxl.worksheet.worksheet.Worksheet, row: int, col_count: int) -> None:
    ws.row_dimensions[row].height = 24
    for c in range(1, col_count + 1):
        cell = ws.cell(row, c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER


def _auto_fit_columns(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    min_width: int = 12,
    max_width: int = 48,
) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        best = min_width
        for cell in col_cells:
            if cell.value is None:
                continue
            lines = str(cell.value).splitlines() or [""]
            longest = max(len(line) for line in lines)
            best = max(best, min(longest + 4, max_width))
        ws.column_dimensions[col_letter].width = best


def _write_table(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: list[str],
    rows: list[list[Any]],
    start_row: int = 1,
    row_fills: list[PatternFill | None] | None = None,
) -> None:
    for c, h in enumerate(headers, start=1):
        ws.cell(start_row, c, value=h)
    _style_header_row(ws, start_row, len(headers))

    for idx, row_vals in enumerate(rows):
        r = start_row + 1 + idx
        fill = row_fills[idx] if row_fills and idx < len(row_fills) else None
        for c, val in enumerate(row_vals, start=1):
            cell = ws.cell(r, c, value=val)
            cell.font = _BODY_FONT
            cell.border = _THIN_BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if fill is not None:
                cell.fill = fill

    ws.freeze_panes = ws.cell(start_row + 1, 1)
    _auto_fit_columns(ws)


def generate_reconciliation_report(
    output_path: Path,
    records: list[ReconciliationRecord],
    findings: list[AuditFinding],
    integrity: IntegrityReport | None,
    product_meta: WorkbookMetadata,
    farmer_meta: WorkbookMetadata,
    stock_mode: str,
    dry_run: bool,
) -> None:
    """Create a styled multi-tab Excel reconciliation report."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    matched = [r for r in records if r.status == "MATCHED"]
    ambiguous = [r for r in records if r.status == "AMBIGUOUS"]
    unmatched = [r for r in records if r.status == "UNMATCHED"]

    # ------------------------------------------------------------------
    # Tab 1: Executive Summary
    # ------------------------------------------------------------------
    ws_sum = wb.active
    ws_sum.title = "Executive Summary"
    ws_sum.cell(1, 1, value="Product Catalogue & Farmer Extract Reconciliation Report").font = _TITLE_FONT
    ws_sum.cell(
        2,
        1,
        value=(
            f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | "
            f"Stock Mode: {stock_mode} | Dry Run: {dry_run}"
        ),
    ).font = _SUBTITLE_FONT

    integrity_status = (
        "SKIPPED (DRY RUN)"
        if integrity is None
        else ("PASS" if integrity.passed else "FAIL")
    )
    summary_rows: list[list[Any]] = [
        ["Farmer Extract File", farmer_meta.path.name, f"Format={farmer_meta.detected_format.upper()} (ext={farmer_meta.extension})"],
        ["Product Catalogue File", product_meta.path.name, f"Format={product_meta.detected_format.upper()} (ext={product_meta.extension})"],
        ["Total Farmer Line Items", len(records), "Non-blank rows processed"],
        ["Matched & Updated", len(matched), "Unique active SKU + pack-size match; updated in-place"],
        ["Ambiguous (Manual Review)", len(ambiguous), "Name matched active SKU(s) but pack size missing/tied; NOT overwritten"],
        ["Unmatched (Onboarding Queue)", len(unmatched), "No compatible active SKU in catalogue"],
        ["Catalogue Total Data Rows", product_meta.non_blank_rows, f"Trailing blank rows preserved: {len(product_meta.trailing_blank_rows)}"],
        ["Stock Update Mode", stock_mode, "pack_count adds Count of Pack (Delivered / Pack Size)"],
        [
            "Cell-by-Cell Integrity Check",
            integrity_status,
            (
                f"Checked {integrity.total_cells_checked} cells; "
                f"{integrity.authorized_cells_modified} authorized cells modified; "
                f"{len(integrity.unauthorized_mutations)} unauthorized mutations"
                if integrity
                else "No output workbook written in dry-run mode"
            ),
        ],
    ]
    sum_fills = [
        None,
        None,
        None,
        _MATCHED_FILL,
        _AMBIGUOUS_FILL if ambiguous else None,
        _UNMATCHED_FILL if unmatched else None,
        None,
        None,
        _PASS_FILL if (integrity and integrity.passed) else (_FAIL_FILL if integrity else _WARN_FILL),
    ]
    _write_table(
        ws_sum,
        ["Metric", "Value", "Notes"],
        summary_rows,
        start_row=4,
        row_fills=sum_fills,
    )

    # ------------------------------------------------------------------
    # Tab 2: Matched & Updated
    # ------------------------------------------------------------------
    ws_match = wb.create_sheet("Matched & Updated")
    match_headers = [
        "Farmer Row",
        "Farmer Product",
        "Farmer Category",
        "Farmer Pack",
        "Delivered Qty",
        "Count of Pack",
        "Matched Row",
        "Product ID",
        "Catalogue Parent Name",
        "Catalogue Child Name",
        "Catalogue Pack",
        "Match Score",
        "Old Price",
        "New Price",
        "Old MRP",
        "New MRP",
        "Old Stock",
        "Stock Added",
        "New Stock",
        "Match Reason",
        "Warnings",
    ]
    match_rows: list[list[Any]] = []
    for rec in matched:
        p = rec.matched_product
        assert p is not None
        match_rows.append(
            [
                rec.farmer.excel_row,
                rec.farmer.product_name,
                rec.farmer.product_category,
                rec.farmer_pack_display,
                rec.farmer.delivered_qnty,
                rec.farmer.count_of_pack,
                p.excel_row,
                str(p.product_id),
                p.parent_product_name,
                p.child_product_name or "",
                f"{p.quantity} {p.unit}",
                round(rec.match_score, 3),
                rec.old_price,
                rec.new_price,
                rec.old_mrp,
                rec.new_mrp,
                rec.old_stock,
                rec.stock_delta,
                rec.new_stock,
                rec.match_reason,
                "; ".join(rec.warnings) if rec.warnings else "None",
            ]
        )
    _write_table(
        ws_match,
        match_headers,
        match_rows,
        start_row=1,
        row_fills=[_MATCHED_FILL] * len(match_rows),
    )

    # ------------------------------------------------------------------
    # Tab 3: Ambiguous (Review)
    # ------------------------------------------------------------------
    ws_amb = wb.create_sheet("Ambiguous (Review)")
    amb_headers = [
        "Farmer Row",
        "Farmer Product",
        "Farmer Category",
        "Farmer Pack",
        "Delivered Qty",
        "Count of Pack",
        "Farmer Sale Price",
        "Farmer MRP",
        "Candidate SKUs",
        "Conflict / Mismatch Reason",
        "Recommended Action",
    ]
    amb_rows: list[list[Any]] = []
    for rec in ambiguous:
        cands_text = "\n".join(
            f"Row {c.product.excel_row} | pid={c.product.product_id} | "
            f"{c.product.parent_product_name} [{c.product_pack_display}] | "
            f"Price={c.product.price}, MRP={c.product.mrp_price}, Stock={c.product.stock} "
            f"(name={c.name_score:.2f}, pack={c.pack_match_type})"
            for c in rec.candidates
        )
        amb_rows.append(
            [
                rec.farmer.excel_row,
                rec.farmer.product_name,
                rec.farmer.product_category,
                rec.farmer_pack_display,
                rec.farmer.delivered_qnty,
                rec.farmer.count_of_pack,
                rec.farmer.sale_price,
                rec.farmer.mrp,
                cands_text,
                rec.match_reason,
                rec.recommended_action,
            ]
        )
    _write_table(
        ws_amb,
        amb_headers,
        amb_rows,
        start_row=1,
        row_fills=[_AMBIGUOUS_FILL] * len(amb_rows),
    )

    # ------------------------------------------------------------------
    # Tab 4: Unmatched (Onboarding)
    # ------------------------------------------------------------------
    ws_unm = wb.create_sheet("Unmatched (Onboarding)")
    unm_headers = [
        "Farmer Row",
        "Farmer Product",
        "Farmer Category",
        "Farmer Pack",
        "Delivered Qty",
        "Count of Pack",
        "Cost Price",
        "Sale Price",
        "MRP",
        "Reason / Guardrail Notes",
        "Recommended Action",
    ]
    unm_rows: list[list[Any]] = []
    for rec in unmatched:
        unm_rows.append(
            [
                rec.farmer.excel_row,
                rec.farmer.product_name,
                rec.farmer.product_category,
                rec.farmer_pack_display,
                rec.farmer.delivered_qnty,
                rec.farmer.count_of_pack,
                rec.farmer.cost_price,
                rec.farmer.sale_price,
                rec.farmer.mrp,
                rec.match_reason,
                rec.recommended_action,
            ]
        )
    _write_table(
        ws_unm,
        unm_headers,
        unm_rows,
        start_row=1,
        row_fills=[_UNMATCHED_FILL] * len(unm_rows),
    )

    # ------------------------------------------------------------------
    # Tab 5: Data Quality Audit
    # ------------------------------------------------------------------
    ws_audit = wb.create_sheet("Data Quality Audit")
    audit_headers = ["Severity", "Source File", "Category", "Affected Count", "Details"]
    audit_rows: list[list[Any]] = [
        [f.severity, f.source, f.category, f.affected_count, f.description] for f in findings
    ]
    audit_fills = [
        _FAIL_FILL if f.severity == "ERROR" else (_WARN_FILL if f.severity == "WARNING" else _INFO_FILL)
        for f in findings
    ]
    _write_table(ws_audit, audit_headers, audit_rows, start_row=1, row_fills=audit_fills)

    wb.save(output_path)
