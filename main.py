"""CLI entrypoint for Farmer-to-Catalogue inventory and pricing reconciliation."""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import Literal

from src.auditor import IntegrityReport, run_data_quality_audit, verify_output_integrity
from src.io_handler import (
    read_farmer_extract,
    read_product_catalogue,
    update_product_workbook_inplace,
)
from src.matcher import reconcile_catalogue
from src.normalizer import DomainRules
from src.reporter import generate_reconciliation_report

logger = logging.getLogger("reconcile")


def configure_logging(verbose: bool = False) -> None:
    """Configure UTF-8 console streams and structured logging."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):
                pass
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def build_parser() -> argparse.ArgumentParser:
    """Create CLI argument parser."""
    parser = argparse.ArgumentParser(
        description=(
            "Reconcile Farmer Extract deliveries against Product Details catalogue, "
            "updating price, mrp_price, and stock in-place and generating an audit report."
        )
    )
    parser.add_argument(
        "--product-file",
        type=Path,
        default=Path("Product Details XL.xls"),
        help="Path to input Product Details workbook (default: Product Details XL.xls)",
    )
    parser.add_argument(
        "--farmer-file",
        type=Path,
        default=Path("Farmer Extract XL.xls"),
        help="Path to input Farmer Extract workbook (default: Farmer Extract XL.xls)",
    )
    parser.add_argument(
        "--output-product",
        type=Path,
        default=Path("output/Updated_Product_Details.xlsx"),
        help="Path for updated Product Details workbook",
    )
    parser.add_argument(
        "--output-report",
        type=Path,
        default=Path("output/Reconciliation_Report.xlsx"),
        help="Path for multi-tab Reconciliation Report workbook",
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=Path("config/domain_rules.json"),
        help="Path to externalized domain rules JSON",
    )
    parser.add_argument(
        "--stock-mode",
        choices=["pack_count", "delivered_qty"],
        default="pack_count",
        help=(
            "Stock increment strategy: 'pack_count' adds Count of Pack (Delivered / Pack Size) "
            "for per-pack SKU accuracy (default); 'delivered_qty' adds raw Delivered Qnty."
        ),
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Run matching and generate report without writing the updated Product workbook",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable debug logging",
    )
    return parser


def run_pipeline(
    product_file: Path,
    farmer_file: Path,
    output_product: Path,
    output_report: Path,
    config_path: Path,
    stock_mode: Literal["pack_count", "delivered_qty"] = "pack_count",
    dry_run: bool = False,
) -> tuple[int, int, int, IntegrityReport | None]:
    """Execute end-to-end reconciliation, integrity check, and report generation."""
    logger.info("Loading domain rules from %s", config_path)
    rules = DomainRules(config_path)

    logger.info("Reading Product catalogue: %s", product_file)
    product_rows, product_meta = read_product_catalogue(product_file)

    logger.info("Reading Farmer extract: %s", farmer_file)
    farmer_rows, farmer_meta = read_farmer_extract(farmer_file)

    logger.info("Running multi-stage matching (stock_mode=%s)...", stock_mode)
    records, updates = reconcile_catalogue(
        farmer_rows=farmer_rows,
        product_rows=product_rows,
        rules=rules,
        stock_mode=stock_mode,
    )

    matched = [r for r in records if r.status == "MATCHED"]
    ambiguous = [r for r in records if r.status == "AMBIGUOUS"]
    unmatched = [r for r in records if r.status == "UNMATCHED"]

    logger.info(
        "Reconciliation complete: %d MATCHED, %d AMBIGUOUS, %d UNMATCHED",
        len(matched),
        len(ambiguous),
        len(unmatched),
    )

    for rec in records:
        if rec.status == "MATCHED" and rec.matched_product is not None:
            logger.info(
                "  [MATCHED]   Farmer R%d '%s' (%s) -> Product R%d (pid=%r) '%s' | "
                "price %s->%s, mrp %s->%s, stock %s+%s=%s",
                rec.farmer.excel_row,
                rec.farmer.product_name,
                rec.farmer_pack_display,
                rec.matched_product.excel_row,
                rec.matched_product.product_id,
                rec.matched_product.parent_product_name,
                rec.old_price,
                rec.new_price,
                rec.old_mrp,
                rec.new_mrp,
                rec.old_stock,
                rec.stock_delta,
                rec.new_stock,
            )
        elif rec.status == "AMBIGUOUS":
            logger.warning(
                "  [AMBIGUOUS] Farmer R%d '%s' (%s) -> %s",
                rec.farmer.excel_row,
                rec.farmer.product_name,
                rec.farmer_pack_display,
                rec.match_reason,
            )
        else:
            logger.info(
                "  [UNMATCHED] Farmer R%d '%s' (%s) -> %s",
                rec.farmer.excel_row,
                rec.farmer.product_name,
                rec.farmer_pack_display,
                rec.match_reason,
            )

    findings = run_data_quality_audit(
        product_rows=product_rows,
        product_meta=product_meta,
        farmer_rows=farmer_rows,
        farmer_meta=farmer_meta,
        records=records,
        rules=rules,
    )

    integrity: IntegrityReport | None = None
    if not dry_run:
        logger.info("Writing updated Product workbook in-place: %s", output_product)
        update_product_workbook_inplace(product_file, output_product, updates)

        if product_meta.detected_format == "ooxml":
            logger.info("Running cell-by-cell integrity verification...")
            integrity = verify_output_integrity(product_file, output_product, updates)
            if not integrity.passed:
                logger.error(
                    "Integrity verification FAILED with %d unauthorized mutations: %s",
                    len(integrity.unauthorized_mutations),
                    integrity.unauthorized_mutations[:5],
                )
            else:
                logger.info(
                    "Integrity verification PASSED (%d cells checked, %d authorized edits)",
                    integrity.total_cells_checked,
                    integrity.authorized_cells_modified,
                )
    else:
        logger.info("Dry-run enabled; skipping Updated_Product_Details.xlsx write.")

    logger.info("Generating reconciliation report: %s", output_report)
    generate_reconciliation_report(
        output_path=output_report,
        records=records,
        findings=findings,
        integrity=integrity,
        product_meta=product_meta,
        farmer_meta=farmer_meta,
        stock_mode=stock_mode,
        dry_run=dry_run,
    )

    return len(matched), len(ambiguous), len(unmatched), integrity


def main(argv: list[str] | None = None) -> int:
    """CLI entrypoint."""
    parser = build_parser()
    args = parser.parse_args(argv)
    configure_logging(verbose=args.verbose)

    try:
        _, _, _, integrity = run_pipeline(
            product_file=args.product_file,
            farmer_file=args.farmer_file,
            output_product=args.output_product,
            output_report=args.output_report,
            config_path=args.config,
            stock_mode=args.stock_mode,
            dry_run=args.dry_run,
        )
        if integrity is not None and not integrity.passed:
            return 2
        return 0
    except Exception:
        logger.exception("Pipeline failed due to an unexpected error")
        return 1


if __name__ == "__main__":
    sys.exit(main())
