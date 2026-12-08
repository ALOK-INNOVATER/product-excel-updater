"""CLI entry point for the automated Product Excel Updater."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.config import MatchConfig
from src.updater import run_update


def build_parser() -> argparse.ArgumentParser:
    base_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Automatically update Product Details Excel using Farmer Extract Excel with intelligent fuzzy matching."
    )
    parser.add_argument(
        "--product-file",
        type=Path,
        default=base_dir / "input" / "Product Details XL.xls",
        help="Path to the existing Product Details Excel file (.xlsx or OOXML .xls).",
    )
    parser.add_argument(
        "--farmer-file",
        type=Path,
        default=base_dir / "input" / "Farmer Extract XL.xls",
        help="Path to the Farmer Extract Excel file (.xlsx or OOXML .xls).",
    )
    parser.add_argument(
        "--output-product",
        type=Path,
        default=base_dir / "output" / "Updated_Product_Details.xlsx",
        help="Destination path for the updated Product Details Excel file.",
    )
    parser.add_argument(
        "--output-report",
        type=Path,
        default=base_dir / "output" / "Reconciliation_Report.xlsx",
        help="Destination path for the multi-sheet Reconciliation & Manual Review Excel report.",
    )
    parser.add_argument(
        "--output-json",
        type=Path,
        default=base_dir / "output" / "reconciliation_audit.json",
        help="Destination path for the JSON audit summary.",
    )
    parser.add_argument(
        "--stock-mode",
        choices=("pack", "delivered"),
        default="pack",
        help=(
            "How stock increments are computed: 'pack' (default) adds Count of Pack (Delivered Qnty / Pack Size); "
            "'delivered' adds raw Delivered Qnty."
        ),
    )
    parser.add_argument(
        "--auto-threshold",
        type=float,
        default=0.86,
        help="Minimum similarity score (0-1) required for automatic match.",
    )
    parser.add_argument(
        "--review-threshold",
        type=float,
        default=0.62,
        help="Minimum similarity score (0-1) to flag as ambiguous for manual review instead of unmatched.",
    )
    parser.add_argument(
        "--allow-not-used",
        action="store_true",
        help="Allow auto-updating catalog entries whose Category is 'Not Used'.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Run matching and generate reconciliation reports without writing the updated product Excel.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    cfg = MatchConfig(
        auto_match_threshold=args.auto_threshold,
        review_threshold=args.review_threshold,
        stock_mode=args.stock_mode,
        allow_not_used_auto_update=args.allow_not_used,
    )

    result = run_update(
        product_file=args.product_file,
        farmer_file=args.farmer_file,
        output_product_path=args.output_product,
        output_report_path=args.output_report,
        output_json_path=args.output_json,
        match_cfg=cfg,
        dry_run=args.dry_run,
    )

    print("=== Product Excel Update Summary ===")
    print(f"Catalog rows loaded : {result.total_catalog_rows}")
    print(f"Farmer rows loaded  : {result.total_farmer_rows}")
    print(f"Matched & updated   : {len(result.matched_updates)}")
    print(f"Flagged ambiguous   : {len(result.ambiguous_outcomes)}")
    print(f"Unmatched/additional: {len(result.unmatched_outcomes)}")
    print(f"Data quality notes  : {len(result.data_issues)}")

    if result.matched_updates:
        print("\n--- Matched Updates ---")
        for u in result.matched_updates:
            print(
                f"  [Row {u.catalog_row_num}] {u.farmer_product_name} -> {u.catalog_parent_name} "
                f"| price: {u.old_price}->{u.new_price}, mrp: {u.old_mrp}->{u.new_mrp}, "
                f"stock: {u.old_stock} + {u.stock_added:g} -> {u.new_stock} (conf={u.confidence:.3f})"
            )

    if result.ambiguous_outcomes:
        print("\n--- Flagged for Manual Review ---")
        for o in result.ambiguous_outcomes:
            print(f"  {o.farmer_row.product_name}: {o.match_reason} {o.variant_notes}".strip())

    if result.unmatched_outcomes:
        print("\n--- Unmatched / Additional Products ---")
        for o in result.unmatched_outcomes:
            print(f"  {o.farmer_row.product_name} ({o.farmer_row.category}): {o.match_reason}")

    if result.output_product_path:
        print(f"\nUpdated Product Excel : {result.output_product_path}")
    if result.output_report_path:
        print(f"Reconciliation Report : {result.output_report_path}")
    if result.output_json_path:
        print(f"JSON Audit Log        : {result.output_json_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
