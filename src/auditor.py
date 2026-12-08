"""Data quality auditing and strict cell-by-cell workbook integrity verification."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from src.io_handler import (
    FarmerRow,
    ProductRow,
    WorkbookMetadata,
    _clean_number,
    load_openpyxl_from_bytes,
)
from src.matcher import ReconciliationRecord
from src.normalizer import DomainRules, is_unit_embedded_anomaly


@dataclass(frozen=True)
class AuditFinding:
    """Single data quality or structural audit finding."""

    severity: str  # INFO | WARNING | ERROR
    source: str
    category: str
    description: str
    affected_count: int = 0


@dataclass(frozen=True)
class IntegrityReport:
    """Result of cell-by-cell comparison between original and updated product workbooks."""

    passed: bool
    sheet_names_preserved: bool
    dimensions_preserved: bool
    total_cells_checked: int
    authorized_cells_modified: int
    unauthorized_mutations: list[str] = field(default_factory=list)


def run_data_quality_audit(
    product_rows: list[ProductRow],
    product_meta: WorkbookMetadata,
    farmer_rows: list[FarmerRow],
    farmer_meta: WorkbookMetadata,
    records: list[ReconciliationRecord],
    rules: DomainRules,
) -> list[AuditFinding]:
    """Inspect input workbooks and reconciliation outcomes for data quality issues."""
    findings: list[AuditFinding] = []

    # 1. File format vs extension checks
    for label, meta in [("Product Details", product_meta), ("Farmer Extract", farmer_meta)]:
        if meta.format_mismatch:
            findings.append(
                AuditFinding(
                    severity="WARNING",
                    source=meta.path.name,
                    category="File Format Mismatch",
                    description=(
                        f"{label} uses '{meta.extension}' extension but binary magic bytes are "
                        f"{meta.detected_format.upper()} (ZIP/OOXML). Handled via magic-byte reader."
                    ),
                    affected_count=1,
                )
            )
        if meta.trailing_blank_rows:
            findings.append(
                AuditFinding(
                    severity="INFO",
                    source=meta.path.name,
                    category="Trailing Blank Rows",
                    description=(
                        f"Detected {len(meta.trailing_blank_rows)} trailing blank rows "
                        f"({meta.trailing_blank_rows}); skipped during matching and preserved in output."
                    ),
                    affected_count=len(meta.trailing_blank_rows),
                )
            )

    # 2. Formula checks in Farmer Extract
    if farmer_meta.formula_cells > 0:
        findings.append(
            AuditFinding(
                severity="INFO",
                source=farmer_meta.path.name,
                category="Excel Formulas",
                description=(
                    f"{farmer_meta.formula_cells} 'Count of Pack' formula cells detected; "
                    f"{farmer_meta.formula_fallbacks_used} required fallback evaluation."
                ),
                affected_count=farmer_meta.formula_cells,
            )
        )
    for note in farmer_meta.formula_mismatches:
        findings.append(
            AuditFinding(
                severity="WARNING",
                source=farmer_meta.path.name,
                category="Formula Value Discrepancy",
                description=note,
                affected_count=1,
            )
        )

    # 3. Catalogue schema & mixed ID / null / unit / status anomalies
    pid_types = Counter(type(p.product_id).__name__ for p in product_rows)
    if len(pid_types) > 1:
        findings.append(
            AuditFinding(
                severity="INFO",
                source=product_meta.path.name,
                category="Mixed product_id Types",
                description=(
                    f"product_id contains mixed data types {dict(pid_types)} "
                    f"(e.g., integers, base64 strings, hex-like IDs); preserved identically."
                ),
                affected_count=len(product_rows),
            )
        )

    null_children = sum(1 for p in product_rows if p.child_product_name is None)
    if null_children:
        findings.append(
            AuditFinding(
                severity="INFO",
                source=product_meta.path.name,
                category="Null Values",
                description=f"{null_children} rows have NULL child_product_name; preserved untouched.",
                affected_count=null_children,
            )
        )

    inactive_count = sum(
        1
        for p in product_rows
        if p.category.strip().lower() in rules.inactive_categories
        or p.status.strip().lower() in rules.inactive_statuses
    )
    if inactive_count:
        findings.append(
            AuditFinding(
                severity="INFO",
                source=product_meta.path.name,
                category="Inactive ('Not Used') SKUs",
                description=(
                    f"{inactive_count} of {len(product_rows)} SKUs belong to 'Not Used' "
                    f"category and were excluded from matching."
                ),
                affected_count=inactive_count,
            )
        )

    unit_anomalies = [
        f"Row {p.excel_row} (pid={p.product_id}, unit={p.unit!r})"
        for p in product_rows
        if is_unit_embedded_anomaly(p.unit)
    ]
    if unit_anomalies:
        findings.append(
            AuditFinding(
                severity="WARNING",
                source=product_meta.path.name,
                category="Non-Standard Unit Format",
                description=(
                    f"Embedded quantity inside unit column: {', '.join(unit_anomalies[:5])}. "
                    f"Normalized automatically."
                ),
                affected_count=len(unit_anomalies),
            )
        )

    # 4. Reconciliation warnings (e.g., large price delta, ambiguous, unmatched)
    for rec in records:
        for w in rec.warnings:
            findings.append(
                AuditFinding(
                    severity="WARNING",
                    source=farmer_meta.path.name,
                    category="Update Sanity Check",
                    description=f"Row {rec.farmer.excel_row} ({rec.farmer.product_name}): {w}",
                    affected_count=1,
                )
            )

    return findings


def verify_output_integrity(
    original_path: Path,
    updated_path: Path,
    expected_updates: dict[int, dict[str, float | int]],
) -> IntegrityReport:
    """Verify cell-by-cell that ONLY expected (price, mrp_price, stock) cells changed."""
    wb_orig = load_openpyxl_from_bytes(original_path, data_only=False)
    wb_new = load_openpyxl_from_bytes(updated_path, data_only=False)

    sheets_ok = wb_orig.sheetnames == wb_new.sheetnames
    if not sheets_ok:
        return IntegrityReport(
            passed=False,
            sheet_names_preserved=False,
            dimensions_preserved=False,
            total_cells_checked=0,
            authorized_cells_modified=0,
            unauthorized_mutations=[
                f"Sheet names differ: {wb_orig.sheetnames} vs {wb_new.sheetnames}"
            ],
        )

    target_sheet = "Products" if "Products" in wb_orig.sheetnames else wb_orig.sheetnames[0]
    ws_o = wb_orig[target_sheet]
    ws_n = wb_new[target_sheet]

    dims_ok = (ws_o.max_row == ws_n.max_row) and (ws_o.max_column == ws_n.max_column)
    headers = [ws_o.cell(1, c).value for c in range(1, ws_o.max_column + 1)]
    col_names = {c: str(h).strip() if h is not None else "" for c, h in enumerate(headers, start=1)}

    total_checked = 0
    authorized_modified = 0
    mutations: list[str] = []

    if not dims_ok:
        mutations.append(
            f"Sheet dimensions changed: ({ws_o.max_row}x{ws_o.max_column}) vs "
            f"({ws_n.max_row}x{ws_n.max_column})"
        )

    for sname in wb_orig.sheetnames:
        so = wb_orig[sname]
        sn = wb_new[sname]
        max_r = max(so.max_row, sn.max_row)
        max_c = max(so.max_column, sn.max_column)

        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                total_checked += 1
                co = so.cell(r, c)
                cn = sn.cell(r, c)
                col_name = col_names.get(c, "") if sname == target_sheet else ""

                is_authorized = (
                    sname == target_sheet
                    and r in expected_updates
                    and col_name in expected_updates[r]
                )

                if is_authorized:
                    expected_val = _clean_number(expected_updates[r][col_name])
                    if cn.value != expected_val or type(cn.value) is not type(expected_val):
                        mutations.append(
                            f"{sname}!R{r}C{c} ({col_name}): expected {expected_val!r} "
                            f"({type(expected_val).__name__}), got {cn.value!r} "
                            f"({type(cn.value).__name__})"
                        )
                    else:
                        authorized_modified += 1
                else:
                    if co.value != cn.value:
                        mutations.append(
                            f"Unauthorized value change at {sname}!R{r}C{c}: "
                            f"{co.value!r} -> {cn.value!r}"
                        )
                    elif co.value is not None and type(co.value) is not type(cn.value):
                        # Allow int vs float equality only if original wasn't altered, else flag
                        mutations.append(
                            f"Unauthorized type change at {sname}!R{r}C{c}: "
                            f"{type(co.value).__name__} -> {type(cn.value).__name__}"
                        )
                    if co.number_format != cn.number_format:
                        mutations.append(
                            f"Number format changed at {sname}!R{r}C{c}: "
                            f"{co.number_format!r} -> {cn.number_format!r}"
                        )

    passed = sheets_ok and dims_ok and len(mutations) == 0
    return IntegrityReport(
        passed=passed,
        sheet_names_preserved=sheets_ok,
        dimensions_preserved=dims_ok,
        total_cells_checked=total_checked,
        authorized_cells_modified=authorized_modified,
        unauthorized_mutations=mutations,
    )
