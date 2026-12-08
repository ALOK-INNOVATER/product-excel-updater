"""Orchestrates catalog updating, audit logging, and reconciliation report generation."""

from __future__ import annotations

import io
import json
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook

from .config import ColumnConfig, MatchConfig
from .io_utils import (
    FarmerRow,
    ProductRow,
    build_header_map,
    coerce_number,
    load_farmer_extract,
    load_farmer_extract_from_bytes,
    load_product_catalog,
    load_product_catalog_from_bytes,
)
from .matcher import MatchOutcome, group_catalog_products, match_farmer_row


@dataclass
class UpdateRecord:
    """Audit record of a single applied catalog update."""

    farmer_row_num: int
    farmer_product_name: str
    catalog_row_num: int
    product_id: Any
    catalog_parent_name: str
    catalog_child_name: str
    old_price: Optional[float]
    new_price: Optional[float]
    old_mrp: Optional[float]
    new_mrp: Optional[float]
    delivered_qty: Optional[float]
    pack_size: Optional[float]
    pack_count: Optional[float]
    stock_added: float
    old_stock: Optional[float]
    new_stock: Optional[float]
    confidence: float
    match_reason: str
    variant_notes: str


@dataclass
class RunResult:
    """Complete result summary of an updater execution."""

    total_catalog_rows: int
    total_farmer_rows: int
    matched_updates: list[UpdateRecord]
    ambiguous_outcomes: list[MatchOutcome]
    unmatched_outcomes: list[MatchOutcome]
    data_issues: list[dict[str, Any]]
    output_product_path: Optional[Path]
    output_report_path: Optional[Path]
    output_json_path: Optional[Path]


def _clean_excel_num(val: Optional[float]) -> Optional[int | float]:
    """Return int if float is whole, otherwise rounded float, preserving None."""
    if val is None:
        return None
    if abs(val - round(val)) < 1e-9:
        return int(round(val))
    return round(val, 4)


def _compute_stock_delta(farmer_row: FarmerRow, stock_mode: str) -> Optional[float]:
    """Determine how many stock units to add based on configured stock_mode."""
    if farmer_row.delivered_qty is None or farmer_row.delivered_qty < 0:
        return None

    if stock_mode == "delivered":
        return farmer_row.delivered_qty

    # Default 'pack' mode: use Count of Pack (which equals Delivered Qnty when Pack Size == 1)
    if farmer_row.pack_count is not None and farmer_row.pack_count >= 0:
        return farmer_row.pack_count
    if farmer_row.pack_size is not None and farmer_row.pack_size > 0:
        return farmer_row.delivered_qty / farmer_row.pack_size
    return farmer_row.delivered_qty


def _style_sheet_table(ws, headers: list[str], rows: list[list[Any]], header_hex: str = "1F4E78") -> None:
    """Write a styled header + data table and auto-fit column widths."""
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color=header_hex, end_color=header_hex, fill_type="solid")
    body_font = Font(name="Calibri", size=10)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for row in rows:
        ws.append(row)

    for r_idx in range(2, ws.max_row + 1):
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(r_idx, c_idx)
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"

    for c_idx in range(1, len(headers) + 1):
        max_len = len(str(headers[c_idx - 1]))
        for r_idx in range(2, ws.max_row + 1):
            v = ws.cell(r_idx, c_idx).value
            if v is not None:
                first_line = str(v).split("\n")[0]
                max_len = max(max_len, min(len(first_line), 55))
        ws.column_dimensions[get_column_letter(c_idx)].width = max(12, max_len + 4)


def _build_reconciliation_workbook(
    result: RunResult,
    product_source: str,
    farmer_source: str,
    cfg: MatchConfig,
) -> Workbook:
    """Create a multi-sheet Excel reconciliation and manual-review workbook."""
    wb = openpyxl.Workbook()

    # 1. Summary sheet
    ws_sum = wb.active
    ws_sum.title = "Summary"
    summary_rows = [
        ["Run Timestamp (UTC)", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")],
        ["Product Catalogue Source", product_source],
        ["Farmer Extract Source", farmer_source],
        ["Updated Product Output", str(result.output_product_path) if result.output_product_path else "In-Memory / Dry Run"],
        ["Stock Increment Mode", f"{cfg.stock_mode} ({'Count of Pack = Delivered / Pack Size' if cfg.stock_mode == 'pack' else 'Raw Delivered Qnty'})"],
        ["Auto-Match Threshold", cfg.auto_match_threshold],
        ["Manual Review Threshold", cfg.review_threshold],
        ["Total Catalog Rows Loaded", result.total_catalog_rows],
        ["Total Farmer Extract Rows", result.total_farmer_rows],
        ["Matched & Auto-Updated", len(result.matched_updates)],
        ["Flagged for Manual Review (Ambiguous)", len(result.ambiguous_outcomes)],
        ["Unmatched / Additional Products", len(result.unmatched_outcomes)],
        ["Data Quality Notes / Anomalies", len(result.data_issues)],
    ]
    _style_sheet_table(ws_sum, ["Metric", "Value"], summary_rows, header_hex="1F4E78")

    # 2. Matched_Updates sheet
    ws_match = wb.create_sheet("Matched_Updates")
    match_headers = [
        "Farmer Row",
        "Farmer Product Name",
        "Catalog Row",
        "Product ID",
        "Catalog Parent Name",
        "Catalog Child Name",
        "Old Sale Price",
        "New Sale Price",
        "Old MRP",
        "New MRP",
        "Delivered Qnty",
        "Pack Size",
        "Packs Added",
        "Old Stock",
        "New Stock",
        "Confidence",
        "Variant Resolution",
        "Match Reason",
    ]
    match_rows = [
        [
            u.farmer_row_num,
            u.farmer_product_name,
            u.catalog_row_num,
            u.product_id,
            u.catalog_parent_name,
            u.catalog_child_name,
            _clean_excel_num(u.old_price),
            _clean_excel_num(u.new_price),
            _clean_excel_num(u.old_mrp),
            _clean_excel_num(u.new_mrp),
            _clean_excel_num(u.delivered_qty),
            _clean_excel_num(u.pack_size),
            _clean_excel_num(u.stock_added),
            _clean_excel_num(u.old_stock),
            _clean_excel_num(u.new_stock),
            u.confidence,
            u.variant_notes,
            u.match_reason,
        ]
        for u in result.matched_updates
    ]
    _style_sheet_table(ws_match, match_headers, match_rows, header_hex="2E7D32")

    # 3. Ambiguous_Manual_Review sheet
    ws_amb = wb.create_sheet("Ambiguous_Manual_Review")
    amb_headers = [
        "Farmer Row",
        "Farmer Product Name",
        "Farmer Category",
        "Delivered Qnty",
        "Unit",
        "Pack Size",
        "Count of Pack",
        "Sale Price",
        "MRP",
        "Top Confidence",
        "Flag Reason",
        "Variant Details",
        "Candidate Catalog Matches",
    ]
    amb_rows = []
    for o in result.ambiguous_outcomes:
        fr = o.farmer_row
        cand_summary = "\n".join(
            f"- {c.group.parent_name} [{c.group.category}/{c.group.sub_category}] (score={c.score:.3f}, {len(c.group.variants)} variants)"
            for c in o.candidates[:3]
        )
        amb_rows.append([
            fr.row_num,
            fr.product_name,
            fr.category,
            _clean_excel_num(fr.delivered_qty),
            fr.unit,
            _clean_excel_num(fr.pack_size),
            _clean_excel_num(fr.pack_count),
            _clean_excel_num(fr.sale_price),
            _clean_excel_num(fr.mrp),
            o.confidence,
            o.match_reason,
            o.variant_notes,
            cand_summary,
        ])
    _style_sheet_table(ws_amb, amb_headers, amb_rows, header_hex="BF8F00")

    # 4. Unmatched_Additional sheet
    ws_unm = wb.create_sheet("Unmatched_Additional")
    unm_headers = [
        "Farmer Row",
        "Product Name",
        "Product Category",
        "Ordered Quantity",
        "Delivered Qnty",
        "Unit",
        "Cost Price",
        "Pack Size",
        "Count of Pack",
        "Sale Price",
        "MRP",
        "Highest Rejected Score",
        "Analysis / Notes",
    ]
    unm_rows = []
    for o in result.unmatched_outcomes:
        fr = o.farmer_row
        unm_rows.append([
            fr.row_num,
            fr.product_name,
            fr.category,
            _clean_excel_num(fr.ordered_qty),
            _clean_excel_num(fr.delivered_qty),
            fr.unit,
            _clean_excel_num(fr.cost_price),
            _clean_excel_num(fr.pack_size),
            _clean_excel_num(fr.pack_count),
            _clean_excel_num(fr.sale_price),
            _clean_excel_num(fr.mrp),
            o.confidence,
            o.match_reason,
        ])
    _style_sheet_table(ws_unm, unm_headers, unm_rows, header_hex="C62828")

    # 5. Data_Quality_Issues sheet
    ws_dq = wb.create_sheet("Data_Quality_Issues")
    dq_headers = ["Source", "Row", "Issue Type", "Details"]
    dq_rows = [
        [d["source"], d["row"], d["issue_type"], d["details"]]
        for d in result.data_issues
    ]
    _style_sheet_table(ws_dq, dq_headers, dq_rows, header_hex="546E7A")

    return wb


def _write_reconciliation_report(
    report_path: Path,
    result: RunResult,
    product_file: Path,
    farmer_file: Path,
    cfg: MatchConfig,
) -> None:
    """Save reconciliation workbook to disk."""
    wb = _build_reconciliation_workbook(result, str(product_file), str(farmer_file), cfg)
    report_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(report_path)
    wb.close()


def build_audit_payload(result: RunResult, cfg: MatchConfig) -> dict[str, Any]:
    """Build JSON-serializable audit dictionary from a RunResult."""
    return {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "config": asdict(cfg),
        "summary": {
            "total_catalog_rows": result.total_catalog_rows,
            "total_farmer_rows": result.total_farmer_rows,
            "matched_count": len(result.matched_updates),
            "ambiguous_count": len(result.ambiguous_outcomes),
            "unmatched_count": len(result.unmatched_outcomes),
            "data_issue_count": len(result.data_issues),
        },
        "matched_updates": [asdict(u) for u in result.matched_updates],
        "ambiguous_manual_review": [
            {
                "farmer_row": o.farmer_row.row_num,
                "product_name": o.farmer_row.product_name,
                "category": o.farmer_row.category,
                "pack_size": o.farmer_row.pack_size,
                "unit": o.farmer_row.unit,
                "delivered_qty": o.farmer_row.delivered_qty,
                "pack_count": o.farmer_row.pack_count,
                "sale_price": o.farmer_row.sale_price,
                "mrp": o.farmer_row.mrp,
                "confidence": o.confidence,
                "reason": o.match_reason,
                "variant_notes": o.variant_notes,
                "candidates": [
                    {
                        "parent_name": c.group.parent_name,
                        "category": c.group.category,
                        "sub_category": c.group.sub_category,
                        "score": c.score,
                        "variants": [
                            {
                                "row": v.row_num,
                                "product_id": v.product_id,
                                "child_name": v.child_name,
                                "quantity": v.quantity,
                                "unit": v.unit,
                                "price": v.price,
                                "mrp_price": v.mrp_price,
                                "stock": v.stock,
                            }
                            for v in c.group.variants
                        ],
                    }
                    for c in o.candidates[:3]
                ],
            }
            for o in result.ambiguous_outcomes
        ],
        "unmatched_additional": [
            {
                "farmer_row": o.farmer_row.row_num,
                "product_name": o.farmer_row.product_name,
                "category": o.farmer_row.category,
                "delivered_qty": o.farmer_row.delivered_qty,
                "unit": o.farmer_row.unit,
                "pack_size": o.farmer_row.pack_size,
                "pack_count": o.farmer_row.pack_count,
                "sale_price": o.farmer_row.sale_price,
                "mrp": o.farmer_row.mrp,
                "highest_rejected_score": o.confidence,
                "reason": o.match_reason,
            }
            for o in result.unmatched_outcomes
        ],
        "data_quality_issues": result.data_issues,
    }


def _write_json_audit(json_path: Path, result: RunResult, cfg: MatchConfig) -> None:
    """Write machine-readable JSON audit log."""
    payload = build_audit_payload(result, cfg)
    json_path.parent.mkdir(parents=True, exist_ok=True)
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")


def _apply_updates(
    ws_prod,
    hmap: dict[str, int],
    products: list[ProductRow],
    farmer_rows: list[FarmerRow],
    all_issues: list[dict[str, Any]],
    cols: ColumnConfig,
    match_cfg: MatchConfig,
) -> RunResult:
    """Match farmer rows against catalog products and apply updates to ws_prod."""
    groups = group_catalog_products(products)
    col_price = hmap[cols.prod_price.strip().lower()]
    col_mrp = hmap[cols.prod_mrp.strip().lower()]
    col_stock = hmap[cols.prod_stock.strip().lower()]

    matched_updates: list[UpdateRecord] = []
    ambiguous_outcomes: list[MatchOutcome] = []
    unmatched_outcomes: list[MatchOutcome] = []

    for f_row in farmer_rows:
        outcome = match_farmer_row(f_row, groups, match_cfg)

        if outcome.status == "MATCHED" and outcome.matched_product is not None:
            target = outcome.matched_product
            old_price = target.price
            old_mrp = target.mrp_price
            old_stock = target.stock

            new_price = f_row.sale_price if f_row.sale_price is not None else old_price
            new_mrp = f_row.mrp if f_row.mrp is not None else old_mrp
            stock_delta = _compute_stock_delta(f_row, match_cfg.stock_mode)

            if stock_delta is not None:
                base_stock = old_stock if old_stock is not None else 0.0
                new_stock = base_stock + stock_delta
            else:
                stock_delta = 0.0
                new_stock = old_stock

            target.price = new_price
            target.mrp_price = new_mrp
            target.stock = new_stock

            if new_price is not None:
                ws_prod.cell(target.row_num, col_price).value = _clean_excel_num(new_price)
            if new_mrp is not None:
                ws_prod.cell(target.row_num, col_mrp).value = _clean_excel_num(new_mrp)
            if new_stock is not None:
                ws_prod.cell(target.row_num, col_stock).value = _clean_excel_num(new_stock)

            matched_updates.append(
                UpdateRecord(
                    farmer_row_num=f_row.row_num,
                    farmer_product_name=f_row.product_name,
                    catalog_row_num=target.row_num,
                    product_id=target.product_id,
                    catalog_parent_name=target.parent_name,
                    catalog_child_name=target.child_name,
                    old_price=old_price,
                    new_price=new_price,
                    old_mrp=old_mrp,
                    new_mrp=new_mrp,
                    delivered_qty=f_row.delivered_qty,
                    pack_size=f_row.pack_size,
                    pack_count=f_row.pack_count,
                    stock_added=stock_delta,
                    old_stock=old_stock,
                    new_stock=new_stock,
                    confidence=outcome.confidence,
                    match_reason=outcome.match_reason,
                    variant_notes=outcome.variant_notes,
                )
            )
        elif outcome.status == "AMBIGUOUS":
            ambiguous_outcomes.append(outcome)
        else:
            unmatched_outcomes.append(outcome)

    return RunResult(
        total_catalog_rows=len(products),
        total_farmer_rows=len(farmer_rows),
        matched_updates=matched_updates,
        ambiguous_outcomes=ambiguous_outcomes,
        unmatched_outcomes=unmatched_outcomes,
        data_issues=all_issues,
        output_product_path=None,
        output_report_path=None,
        output_json_path=None,
    )


def run_update_from_bytes(
    product_bytes: bytes,
    farmer_bytes: bytes,
    product_label: str = "Product Details.xlsx",
    farmer_label: str = "Farmer Extract.xlsx",
    cols: ColumnConfig = ColumnConfig(),
    match_cfg: MatchConfig = MatchConfig(),
) -> tuple[RunResult, bytes, bytes, dict[str, Any]]:
    """Run the full update pipeline in memory and return (result, updated_product_xlsx_bytes, report_xlsx_bytes, audit_dict)."""
    wb_prod, ws_prod, hmap, products, prod_issues = load_product_catalog_from_bytes(
        product_bytes, label=product_label, cols=cols
    )
    farmer_rows, farmer_issues = load_farmer_extract_from_bytes(
        farmer_bytes, label=farmer_label, cols=cols
    )
    result = _apply_updates(
        ws_prod, hmap, products, farmer_rows, prod_issues + farmer_issues, cols, match_cfg
    )

    prod_buf = io.BytesIO()
    try:
        wb_prod.save(prod_buf)
    finally:
        wb_prod.close()

    wb_rep = _build_reconciliation_workbook(result, product_label, farmer_label, match_cfg)
    rep_buf = io.BytesIO()
    try:
        wb_rep.save(rep_buf)
    finally:
        wb_rep.close()

    audit_payload = build_audit_payload(result, match_cfg)
    return result, prod_buf.getvalue(), rep_buf.getvalue(), audit_payload


def run_update(
    product_file: Path,
    farmer_file: Path,
    output_product_path: Optional[Path] = None,
    output_report_path: Optional[Path] = None,
    output_json_path: Optional[Path] = None,
    cols: ColumnConfig = ColumnConfig(),
    match_cfg: MatchConfig = MatchConfig(),
    dry_run: bool = False,
) -> RunResult:
    """Execute the full product catalogue update pipeline from disk paths."""
    wb_prod, ws_prod, hmap, products, prod_issues = load_product_catalog(product_file, cols)
    farmer_rows, farmer_issues = load_farmer_extract(farmer_file, cols)

    result = _apply_updates(
        ws_prod, hmap, products, farmer_rows, prod_issues + farmer_issues, cols, match_cfg
    )

    saved_product_path: Optional[Path] = None
    try:
        if not dry_run and output_product_path is not None:
            final_prod_path = output_product_path
            if final_prod_path.suffix.lower() == ".xls":
                final_prod_path = final_prod_path.with_suffix(".xlsx")
            final_prod_path.parent.mkdir(parents=True, exist_ok=True)
            wb_prod.save(final_prod_path)
            saved_product_path = final_prod_path
    finally:
        wb_prod.close()

    result.output_product_path = saved_product_path
    result.output_report_path = output_report_path
    result.output_json_path = output_json_path

    if output_report_path is not None:
        _write_reconciliation_report(output_report_path, result, product_file, farmer_file, match_cfg)

    if output_json_path is not None:
        _write_json_audit(output_json_path, result, match_cfg)

    return result
