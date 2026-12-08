"""Magic-byte Excel reader, formula evaluator, and strict in-place updater."""

from __future__ import annotations

import io
import logging
import warnings
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

import openpyxl
import xlrd

logger = logging.getLogger(__name__)

OOXML_MAGICS = (b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")
BIFF_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

PRODUCT_REQUIRED_COLS = {
    "product_id",
    "parent_product_name",
    "child_product_name",
    "price",
    "mrp_price",
    "stock",
    "quantity",
    "unit",
    "Category",
    "Sub-category",
    "Status",
}

FARMER_REQUIRED_COLS = {
    "Product name",
    "Product Category",
    "Ordered Quantity",
    "Delivered Qnty",
    "Unit",
    "Cost Price",
    "Pack Size",
    "Count of Pack",
    "Sale Price",
    "MRP",
}


@dataclass(frozen=True)
class ProductRow:
    """Represents one non-blank row from the Product Details catalogue."""

    excel_row: int
    product_id: Any
    parent_product_name: str
    child_product_name: str | None
    item_code: Any
    price: float | int
    mrp_price: float | int
    stock: float | int
    quantity: float | int
    unit: str
    product_type: str
    category: str
    sub_category: str
    brand: str | None
    status: str


@dataclass(frozen=True)
class FarmerRow:
    """Represents one non-blank row from the Farmer Extract sheet."""

    excel_row: int
    product_name: str
    product_category: str
    ordered_quantity: float
    delivered_qnty: float
    unit: str
    cost_price: float
    pack_size: float
    count_of_pack: float
    count_of_pack_formula: str | None
    count_of_pack_source: str
    sale_price: float
    mrp: float


@dataclass(frozen=True)
class WorkbookMetadata:
    """Structural and format metadata captured while reading a workbook."""

    path: Path
    extension: str
    detected_format: Literal["ooxml", "biff"]
    format_mismatch: bool
    sheet_names: list[str]
    active_sheet: str
    total_rows: int
    non_blank_rows: int
    trailing_blank_rows: list[int]
    formula_cells: int = 0
    formula_fallbacks_used: int = 0
    formula_mismatches: list[str] = ()  # type: ignore[assignment]


def detect_excel_format(path: Path) -> tuple[Literal["ooxml", "biff"], bool]:
    """Detect actual Excel binary format using magic bytes, independent of extension."""
    if not path.exists():
        raise FileNotFoundError(f"Excel file not found: {path}")

    header = path.read_bytes()[:16]
    ext = path.suffix.lower()

    if any(header.startswith(sig) for sig in OOXML_MAGICS):
        fmt: Literal["ooxml", "biff"] = "ooxml"
        mismatch = ext != ".xlsx" and ext != ".xlsm"
        return fmt, mismatch

    if header.startswith(BIFF_MAGIC):
        fmt = "biff"
        mismatch = ext != ".xls"
        return fmt, mismatch

    raise ValueError(
        f"Unsupported or corrupted Excel file {path.name}: magic bytes={header[:8].hex()}"
    )


def load_openpyxl_from_bytes(path: Path, data_only: bool) -> openpyxl.Workbook:
    """Load an OOXML workbook via BytesIO so .xls extensions are accepted cleanly."""
    raw = path.read_bytes()
    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            message="Unknown extension is not supported and will be removed",
            category=UserWarning,
        )
        return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only)


def _is_row_blank(values: list[Any]) -> bool:
    return all(v is None or (isinstance(v, str) and v.strip() == "") for v in values)


def _to_float(value: Any, field_name: str, row_num: int) -> float:
    if value is None or (isinstance(value, str) and value.strip() == ""):
        raise ValueError(f"Missing numeric value for {field_name!r} at row {row_num}")
    return float(value)


def _clean_number(val: float | int) -> float | int:
    """Return int when a numeric value has zero fractional part, else rounded float."""
    if isinstance(val, int) and not isinstance(val, bool):
        return val
    fval = float(val)
    if abs(fval - round(fval)) < 1e-9:
        return int(round(fval))
    return round(fval, 4)


def _extract_trailing_blanks(blank_rows: list[int], max_row: int) -> list[int]:
    if not blank_rows:
        return []
    trailing: list[int] = []
    expected = max_row
    for r in reversed(blank_rows):
        if r == expected:
            trailing.append(r)
            expected -= 1
        else:
            break
    return sorted(trailing)


def _validate_headers(headers: list[Any], required: set[str], label: str) -> dict[str, int]:
    header_map: dict[str, int] = {}
    for idx, h in enumerate(headers):
        if h is not None:
            header_map[str(h).strip()] = idx
    missing = sorted(required - set(header_map.keys()))
    if missing:
        raise ValueError(f"{label} is missing required columns: {missing}")
    return header_map


def read_product_catalogue(path: Path) -> tuple[list[ProductRow], WorkbookMetadata]:
    """Read the Product Details workbook (OOXML or legacy BIFF) into ProductRow records."""
    fmt, mismatch = detect_excel_format(path)
    if mismatch:
        logger.warning(
            "Format mismatch detected for %s: extension=%s, magic_bytes=%s",
            path.name,
            path.suffix,
            fmt,
        )

    rows: list[ProductRow] = []
    blank_rows: list[int] = []

    if fmt == "ooxml":
        wb = load_openpyxl_from_bytes(path, data_only=True)
        sheet_names = list(wb.sheetnames)
        sheet_name = "Products" if "Products" in sheet_names else sheet_names[0]
        ws = wb[sheet_name]
        max_row = ws.max_row
        max_col = ws.max_column
        headers = [ws.cell(1, c).value for c in range(1, max_col + 1)]
        col_idx = _validate_headers(headers, PRODUCT_REQUIRED_COLS, path.name)

        for r in range(2, max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
            if _is_row_blank(vals):
                blank_rows.append(r)
                continue
            rows.append(_build_product_row(r, vals, col_idx))
    else:
        book = xlrd.open_workbook(str(path))
        sheet_names = list(book.sheet_names())
        sheet_name = "Products" if "Products" in sheet_names else sheet_names[0]
        sheet = book.sheet_by_name(sheet_name)
        max_row = sheet.nrows
        headers = [sheet.cell_value(0, c) for c in range(sheet.ncols)]
        col_idx = _validate_headers(headers, PRODUCT_REQUIRED_COLS, path.name)

        for r0 in range(1, max_row):
            vals = [sheet.cell_value(r0, c) for c in range(sheet.ncols)]
            vals = [None if (isinstance(v, str) and v == "") else v for v in vals]
            if _is_row_blank(vals):
                blank_rows.append(r0 + 1)
                continue
            rows.append(_build_product_row(r0 + 1, vals, col_idx))

    trailing_blanks = _extract_trailing_blanks(blank_rows, max_row)
    meta = WorkbookMetadata(
        path=path,
        extension=path.suffix,
        detected_format=fmt,
        format_mismatch=mismatch,
        sheet_names=sheet_names,
        active_sheet=sheet_name,
        total_rows=max_row,
        non_blank_rows=len(rows),
        trailing_blank_rows=trailing_blanks,
    )
    return rows, meta


def _build_product_row(excel_row: int, vals: list[Any], col_idx: dict[str, int]) -> ProductRow:
    def get(name: str) -> Any:
        idx = col_idx.get(name)
        return vals[idx] if idx is not None else None

    child_raw = get("child_product_name")
    brand_raw = get("Brand")
    return ProductRow(
        excel_row=excel_row,
        product_id=get("product_id"),
        parent_product_name=str(get("parent_product_name") or ""),
        child_product_name=None if child_raw is None else str(child_raw),
        item_code=get("item_code"),
        price=get("price") if get("price") is not None else 0,
        mrp_price=get("mrp_price") if get("mrp_price") is not None else 0,
        stock=get("stock") if get("stock") is not None else 0,
        quantity=get("quantity") if get("quantity") is not None else 0,
        unit=str(get("unit") or "").strip(),
        product_type=str(get("type") or "").strip(),
        category=str(get("Category") or "").strip(),
        sub_category=str(get("Sub-category") or "").strip(),
        brand=None if brand_raw is None else str(brand_raw),
        status=str(get("Status") or "").strip(),
    )


def read_farmer_extract(path: Path) -> tuple[list[FarmerRow], WorkbookMetadata]:
    """Read the Farmer Extract workbook with formula fallback for Count of Pack."""
    fmt, mismatch = detect_excel_format(path)
    if mismatch:
        logger.warning(
            "Format mismatch detected for %s: extension=%s, magic_bytes=%s",
            path.name,
            path.suffix,
            fmt,
        )

    rows: list[FarmerRow] = []
    blank_rows: list[int] = []
    formula_cells = 0
    fallbacks_used = 0
    formula_mismatches: list[str] = []

    if fmt == "ooxml":
        wb_formula = load_openpyxl_from_bytes(path, data_only=False)
        wb_values = load_openpyxl_from_bytes(path, data_only=True)
        sheet_names = list(wb_formula.sheetnames)
        sheet_name = "Product Orders" if "Product Orders" in sheet_names else sheet_names[0]
        ws_f = wb_formula[sheet_name]
        ws_v = wb_values[sheet_name]
        max_row = ws_f.max_row
        max_col = ws_f.max_column
        headers = [ws_f.cell(1, c).value for c in range(1, max_col + 1)]
        col_idx = _validate_headers(headers, FARMER_REQUIRED_COLS, path.name)

        for r in range(2, max_row + 1):
            vals_f = [ws_f.cell(r, c).value for c in range(1, max_col + 1)]
            vals_v = [ws_v.cell(r, c).value for c in range(1, max_col + 1)]
            if _is_row_blank(vals_f):
                blank_rows.append(r)
                continue
            row_obj, is_formula, used_fallback, mismatch_note = _build_farmer_row(
                r, vals_f, vals_v, col_idx
            )
            rows.append(row_obj)
            if is_formula:
                formula_cells += 1
            if used_fallback:
                fallbacks_used += 1
            if mismatch_note:
                formula_mismatches.append(mismatch_note)
    else:
        book = xlrd.open_workbook(str(path))
        sheet_names = list(book.sheet_names())
        sheet_name = "Product Orders" if "Product Orders" in sheet_names else sheet_names[0]
        sheet = book.sheet_by_name(sheet_name)
        max_row = sheet.nrows
        headers = [sheet.cell_value(0, c) for c in range(sheet.ncols)]
        col_idx = _validate_headers(headers, FARMER_REQUIRED_COLS, path.name)

        for r0 in range(1, max_row):
            vals = [sheet.cell_value(r0, c) for c in range(sheet.ncols)]
            vals = [None if (isinstance(v, str) and v == "") else v for v in vals]
            if _is_row_blank(vals):
                blank_rows.append(r0 + 1)
                continue
            row_obj, is_formula, used_fallback, mismatch_note = _build_farmer_row(
                r0 + 1, vals, vals, col_idx
            )
            rows.append(row_obj)
            if is_formula:
                formula_cells += 1
            if used_fallback:
                fallbacks_used += 1
            if mismatch_note:
                formula_mismatches.append(mismatch_note)

    trailing_blanks = _extract_trailing_blanks(blank_rows, max_row)
    meta = WorkbookMetadata(
        path=path,
        extension=path.suffix,
        detected_format=fmt,
        format_mismatch=mismatch,
        sheet_names=sheet_names,
        active_sheet=sheet_name,
        total_rows=max_row,
        non_blank_rows=len(rows),
        trailing_blank_rows=trailing_blanks,
        formula_cells=formula_cells,
        formula_fallbacks_used=fallbacks_used,
        formula_mismatches=formula_mismatches,
    )
    return rows, meta


def _build_farmer_row(
    excel_row: int,
    vals_formula: list[Any],
    vals_cached: list[Any],
    col_idx: dict[str, int],
) -> tuple[FarmerRow, bool, bool, str | None]:
    def get_v(name: str) -> Any:
        return vals_cached[col_idx[name]]

    def get_f(name: str) -> Any:
        return vals_formula[col_idx[name]]

    delivered = _to_float(get_v("Delivered Qnty"), "Delivered Qnty", excel_row)
    pack_size = _to_float(get_v("Pack Size"), "Pack Size", excel_row)
    if pack_size <= 0:
        raise ValueError(f"Pack Size must be > 0 at Farmer row {excel_row}, got {pack_size}")

    computed_pack_count = delivered / pack_size
    raw_formula = get_f("Count of Pack")
    cached_pack = get_v("Count of Pack")

    is_formula = isinstance(raw_formula, str) and raw_formula.strip().startswith("=")
    used_fallback = False
    mismatch_note: str | None = None

    if cached_pack is not None and not (isinstance(cached_pack, str) and cached_pack.strip().startswith("=")):
        count_of_pack = float(cached_pack)
        source = "cached" if is_formula else "literal"
        if abs(count_of_pack - computed_pack_count) > 1e-4:
            mismatch_note = (
                f"Row {excel_row}: Count of Pack ({count_of_pack}) differs from "
                f"Delivered/PackSize ({computed_pack_count:.4f})"
            )
    else:
        count_of_pack = computed_pack_count
        source = "computed_fallback"
        used_fallback = True
        logger.info(
            "Evaluated fallback Count of Pack at row %d: %.4f / %.4f = %.4f",
            excel_row,
            delivered,
            pack_size,
            count_of_pack,
        )

    row_obj = FarmerRow(
        excel_row=excel_row,
        product_name=str(get_v("Product name") or "").strip(),
        product_category=str(get_v("Product Category") or "").strip(),
        ordered_quantity=_to_float(get_v("Ordered Quantity"), "Ordered Quantity", excel_row),
        delivered_qnty=delivered,
        unit=str(get_v("Unit") or "").strip(),
        cost_price=_to_float(get_v("Cost Price"), "Cost Price", excel_row),
        pack_size=pack_size,
        count_of_pack=count_of_pack,
        count_of_pack_formula=str(raw_formula) if is_formula else None,
        count_of_pack_source=source,
        sale_price=_to_float(get_v("Sale Price"), "Sale Price", excel_row),
        mrp=_to_float(get_v("MRP"), "MRP", excel_row),
    )
    return row_obj, is_formula, used_fallback, mismatch_note


def update_product_workbook_inplace(
    source_path: Path,
    output_path: Path,
    updates: dict[int, dict[str, float | int]],
) -> None:
    """Update only price, mrp_price, and stock cells for matched rows, preserving everything else."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fmt, _ = detect_excel_format(source_path)

    if fmt == "ooxml":
        wb = load_openpyxl_from_bytes(source_path, data_only=False)
        sheet_name = "Products" if "Products" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        col_map = {str(h).strip(): c + 1 for c, h in enumerate(headers) if h is not None}

        for target_col in ("price", "mrp_price", "stock"):
            if target_col not in col_map:
                raise ValueError(f"Column {target_col!r} not found in {source_path.name}")

        for excel_row, cell_updates in updates.items():
            for col_name in ("price", "mrp_price", "stock"):
                if col_name in cell_updates:
                    cell = ws.cell(excel_row, col_map[col_name])
                    cell.value = _clean_number(cell_updates[col_name])

        wb.save(output_path)
    else:
        # Legacy BIFF .xls fallback: convert sheets cleanly to .xlsx while applying updates
        book = xlrd.open_workbook(str(source_path))
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        for sname in book.sheet_names():
            src_ws = book.sheet_by_name(sname)
            dst_ws = wb.create_sheet(title=sname)
            headers = [src_ws.cell_value(0, c) for c in range(src_ws.ncols)]
            col_map = {str(h).strip(): c for c, h in enumerate(headers) if h is not None}

            for r0 in range(src_ws.nrows):
                excel_row = r0 + 1
                row_updates = updates.get(excel_row) if sname == ("Products" if "Products" in book.sheet_names() else book.sheet_names()[0]) else None
                for c0 in range(src_ws.ncols):
                    val = src_ws.cell_value(r0, c0)
                    if val == "":
                        val = None
                    if row_updates and r0 > 0:
                        for col_name in ("price", "mrp_price", "stock"):
                            if col_map.get(col_name) == c0 and col_name in row_updates:
                                val = _clean_number(row_updates[col_name])
                    dst_ws.cell(excel_row, c0 + 1, value=val)

        wb.save(output_path)
