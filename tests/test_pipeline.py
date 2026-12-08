"""Automated test suite covering IO, normalization, matching guardrails, and E2E integrity."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from main import run_pipeline
from src.auditor import verify_output_integrity
from src.io_handler import (
    FarmerRow,
    ProductRow,
    detect_excel_format,
    load_openpyxl_from_bytes,
    read_farmer_extract,
    read_product_catalogue,
)
from src.matcher import reconcile_catalogue
from src.normalizer import DomainRules, normalize_product_name, parse_pack_spec

WORKSPACE_ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = WORKSPACE_ROOT / "config" / "domain_rules.json"
PRODUCT_FILE = WORKSPACE_ROOT / "Product Details XL.xls"
FARMER_FILE = WORKSPACE_ROOT / "Farmer Extract XL.xls"


@pytest.fixture(scope="module")
def rules() -> DomainRules:
    return DomainRules(CONFIG_PATH)


def _make_product(
    excel_row: int,
    pid: object,
    parent: str,
    child: str | None = "-",
    qty: float | int = 1,
    unit: str = "kg",
    category: str = "Veggies & Fruits",
    sub_category: str = "Vegetables",
    status: str = "Enabled",
    price: float = 100,
    mrp: float = 110,
    stock: int = 5,
) -> ProductRow:
    return ProductRow(
        excel_row=excel_row,
        product_id=pid,
        parent_product_name=parent,
        child_product_name=child,
        item_code=f"CODE{excel_row}",
        price=price,
        mrp_price=mrp,
        stock=stock,
        quantity=qty,
        unit=unit,
        product_type="child_product",
        category=category,
        sub_category=sub_category,
        brand="Sudh Desi",
        status=status,
    )


def _make_farmer(
    excel_row: int,
    name: str,
    category: str = "Vegetables",
    delivered: float = 4.0,
    unit: str = "kg",
    pack_size: float = 1.0,
    sale_price: float = 50.0,
    mrp: float = 55.0,
) -> FarmerRow:
    return FarmerRow(
        excel_row=excel_row,
        product_name=name,
        product_category=category,
        ordered_quantity=delivered,
        delivered_qnty=delivered,
        unit=unit,
        cost_price=30.0,
        pack_size=pack_size,
        count_of_pack=delivered / pack_size,
        count_of_pack_formula=f"=D{excel_row}/G{excel_row}",
        count_of_pack_source="cached",
        sale_price=sale_price,
        mrp=mrp,
    )


def test_magic_byte_detection_handles_disguised_ooxml() -> None:
    fmt_p, mismatch_p = detect_excel_format(PRODUCT_FILE)
    fmt_f, mismatch_f = detect_excel_format(FARMER_FILE)
    assert fmt_p == "ooxml"
    assert mismatch_p is True
    assert fmt_f == "ooxml"
    assert mismatch_f is True


def test_formula_fallback_when_cached_value_missing(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Product Orders"
    ws.append(
        [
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
        ]
    )
    ws.append(["Yellow Capsicum", "Vegetables", 2, 2, "kg", 150, 0.25, "=D2/G2", 55, 55])

    fpath = tmp_path / "uncached_farmer.xls"
    wb.save(fpath)

    rows, meta = read_farmer_extract(fpath)
    assert len(rows) == 1
    assert rows[0].count_of_pack == pytest.approx(8.0)
    assert rows[0].count_of_pack_source == "computed_fallback"
    assert meta.formula_fallbacks_used == 1


def test_normalization_aliases_and_synonyms(rules: DomainRules) -> None:
    n_palak = normalize_product_name("Palak / Spinach - Natural", rules)
    assert ["spinach"] in n_palak.aliases

    n_gobhi = normalize_product_name("Gobhi, 1 pc", rules)
    assert ["cauliflower"] in n_gobhi.aliases
    assert n_gobhi.inline_pack is not None
    assert n_gobhi.inline_pack.value == 1.0
    assert n_gobhi.inline_pack.unit == "piece"

    n_pudina = normalize_product_name("Pudina", rules)
    assert ["mint"] in n_pudina.aliases

    n_chukandar = normalize_product_name("Chukandar (Organic)", rules)
    assert ["beetroot"] in n_chukandar.aliases


def test_hindi_pack_descriptors_and_non_standard_units(rules: DomainRules) -> None:
    p_nonstd, _ = parse_pack_spec(250, "250gm", " ", rules)
    assert p_nonstd is not None
    assert p_nonstd.value == pytest.approx(250.0)
    assert p_nonstd.unit == "gm"

    p_hindi, _ = parse_pack_spec(None, None, "ढाई सौ ग्राम", rules)
    assert p_hindi is not None
    assert p_hindi.value == pytest.approx(250.0)
    assert p_hindi.unit == "gm"

    p_range_prim, p_range_emb = parse_pack_spec(1, "Piece", "950 - 1050 gm", rules)
    assert p_range_prim is not None and p_range_prim.unit == "piece"
    assert p_range_emb is not None
    assert p_range_emb.min_value == pytest.approx(950.0)
    assert p_range_emb.max_value == pytest.approx(1050.0)


def test_word_order_and_typo_resilience(rules: DomainRules) -> None:
    catalogue = [
        _make_product(2, "L1", "Green Lettuce - Natural", qty=1, unit="Bundle", sub_category="Salads"),
        _make_product(3, "CF", "Cauliflower - Natural", qty=1, unit="Piece", sub_category="Vegetables"),
    ]
    farmer = [
        _make_farmer(2, "Lettuce Green", category="Salads", delivered=3, unit="Bundle", pack_size=1),
        _make_farmer(3, "Cauliflwer, 1 pc", category="Vegetables", delivered=4, unit="Piece", pack_size=1),
    ]
    records, updates = reconcile_catalogue(farmer, catalogue, rules)
    assert records[0].status == "MATCHED"
    assert records[1].status == "MATCHED"
    assert 2 in updates and 3 in updates


def test_tied_active_skus_flagged_ambiguous(rules: DomainRules) -> None:
    catalogue = [
        _make_product(2, "P1", "Palak / Spinach - Natural", qty=1, unit="Bundle", sub_category="Leafy Vegetables"),
        _make_product(3, "P2", "Palak - Fresh", qty=1, unit="Bundle", sub_category="Leafy Vegetables"),
    ]
    farmer = [
        _make_farmer(2, "Palak", category="Leafy Vegetables", delivered=5, unit="Bundle", pack_size=1),
    ]
    records, updates = reconcile_catalogue(farmer, catalogue, rules)
    assert records[0].status == "AMBIGUOUS"
    assert updates == {}


def test_modifier_conflict_and_category_guardrails(rules: DomainRules) -> None:
    catalogue = [
        _make_product(2, "RC", "Red Capsicum - Natural", qty=250, unit="gm", sub_category="Salads"),
        _make_product(3, "MS", "Malbar Spinach - Natural", qty=1, unit="Bundle", sub_category="Leafy Vegetables"),
        _make_product(4, "BS", "Baby Spinach (Tue-Fri)", qty=1, unit="Bundle", category="Not Used", sub_category="Not Used"),
        _make_product(5, "WA", "Water Apple - Natural", qty=500, unit="gm", sub_category="Fruits"),
        _make_product(6, "KJ", "Kanji Traditional Drink (Beetroot)", qty=250, unit="ml", category="Ready to Eat", sub_category="Drinks"),
    ]
    farmer = [
        _make_farmer(2, "Yellow Capsicum", category="Vegetables", delivered=2, unit="kg", pack_size=0.25),
        _make_farmer(3, "Palak", category="Leafy Vegetables", delivered=5, unit="Bundle", pack_size=1),
        _make_farmer(4, "Rose Apple", category="Fruits", delivered=2, unit="kg", pack_size=0.5),
        _make_farmer(5, "Beetroot Ooty", category="Vegetables", delivered=1.5, unit="kg", pack_size=0.5),
    ]
    records, updates = reconcile_catalogue(farmer, catalogue, rules)
    assert all(r.status == "UNMATCHED" for r in records)
    assert updates == {}


def test_pack_disambiguation_and_ambiguous_flagging(rules: DomainRules) -> None:
    catalogue = [
        _make_product(10, "Y250", "Yellow Capsicum - Natural", qty=250, unit="gm", sub_category="Salads", stock=0),
        _make_product(11, "Y500", "Yellow Capsicum - Natural", qty=500, unit="gm", sub_category="Salads", stock=2),
        _make_product(20, "RA500", "Rose Apple/Panneer - Natural", qty=500, unit="gm", sub_category="Fruits", stock=0),
        _make_product(21, "RA1K", "Rose Apple/Panneer - Natural", qty=1, unit="kg", sub_category="Fruits", stock=10),
    ]
    farmer = [
        _make_farmer(2, "Yellow Capsicum", category="Vegetables", delivered=2, unit="kg", pack_size=0.25, sale_price=55, mrp=55),
        _make_farmer(3, "Rose Apple", category="Fruits", delivered=2, unit="kg", pack_size=0.25, sale_price=45, mrp=50),
    ]

    records_pack, updates_pack = reconcile_catalogue(farmer, catalogue, rules, stock_mode="pack_count")
    assert records_pack[0].status == "MATCHED"
    assert records_pack[0].matched_product is not None
    assert records_pack[0].matched_product.excel_row == 10
    assert updates_pack[10]["stock"] == 8

    assert records_pack[1].status == "AMBIGUOUS"
    assert 20 not in updates_pack and 21 not in updates_pack

    # Verify delivered_qty CLI mode
    _, updates_deliv = reconcile_catalogue(farmer, catalogue, rules, stock_mode="delivered_qty")
    assert updates_deliv[10]["stock"] == 2


def test_end_to_end_pipeline_and_cell_integrity(tmp_path: Path) -> None:
    out_prod = tmp_path / "Updated_Product_Details.xlsx"
    out_rep = tmp_path / "Reconciliation_Report.xlsx"

    matched, ambiguous, unmatched, integrity = run_pipeline(
        product_file=PRODUCT_FILE,
        farmer_file=FARMER_FILE,
        output_product=out_prod,
        output_report=out_rep,
        config_path=CONFIG_PATH,
        stock_mode="pack_count",
        dry_run=False,
    )

    assert (matched, ambiguous, unmatched) == (4, 1, 4)
    assert integrity is not None
    assert integrity.passed is True
    assert integrity.total_cells_checked == 818 * 14
    assert integrity.authorized_cells_modified == 12
    assert integrity.unauthorized_mutations == []

    # Verify exact updated values on matched rows & preservation of tricky rows
    wb_upd = load_openpyxl_from_bytes(out_prod, data_only=False)
    ws = wb_upd["Products"]
    # Row 89: Palak (pid=5, int preserved)
    assert ws.cell(89, 1).value == 5 and type(ws.cell(89, 1).value) is int
    assert ws.cell(89, 5).value == 29
    assert ws.cell(89, 6).value == 30
    assert ws.cell(89, 7).value == 990 + 45

    # Row 517: Yellow Capsicum (pid='0x4r', str preserved, stock=0+8=8)
    assert ws.cell(517, 1).value == "0x4r"
    assert ws.cell(517, 5).value == 55
    assert ws.cell(517, 6).value == 55
    assert ws.cell(517, 7).value == 8

    # Row 518: Yellow Capsicum 500gm untouched
    assert ws.cell(518, 5).value == 125
    assert ws.cell(518, 7).value == 2

    # Row 522: Papaya (1 Piece, 950-1050 gm, stock=3+5=8)
    assert ws.cell(522, 5).value == 55
    assert ws.cell(522, 7).value == 8

    # Row 527: Raw Banana (stock=1+4=5, price=21, mrp=25)
    assert ws.cell(527, 5).value == 21
    assert ws.cell(527, 6).value == 25
    assert ws.cell(527, 7).value == 5

    # Row 68 & 69: Rose Apple (AMBIGUOUS -> completely untouched)
    assert ws.cell(68, 5).value == 145 and ws.cell(68, 7).value == 0
    assert ws.cell(69, 5).value == 279 and ws.cell(69, 7).value == 10

    # Trailing blank rows 816..818 preserved
    for r in (816, 817, 818):
        assert all(ws.cell(r, c).value is None for c in range(1, 15))

    # Verify multi-tab report structure
    wb_rep = openpyxl.load_workbook(out_rep)
    assert wb_rep.sheetnames == [
        "Executive Summary",
        "Matched & Updated",
        "Ambiguous (Review)",
        "Unmatched (Onboarding)",
        "Data Quality Audit",
    ]
    assert wb_rep["Matched & Updated"].max_row == 5  # 1 header + 4 rows
    assert wb_rep["Ambiguous (Review)"].max_row == 2  # 1 header + 1 row
    assert wb_rep["Unmatched (Onboarding)"].max_row == 5  # 1 header + 4 rows
