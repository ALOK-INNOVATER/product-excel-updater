"""Excel loading, validation, numeric coercion, and formatting-preserving saving."""

from __future__ import annotations

import io
import warnings
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

warnings.filterwarnings("ignore", message="Unknown extension is not supported", category=UserWarning)

from .config import ColumnConfig


@dataclass
class ProductRow:
    """Represents one row from the Product Details Excel sheet."""

    row_num: int
    product_id: Any
    parent_name: str
    child_name: str
    item_code: str
    price: Optional[float]
    mrp_price: Optional[float]
    stock: Optional[float]
    quantity: Optional[float]
    unit: str
    prod_type: str
    category: str
    sub_category: str
    brand: str
    status: str


@dataclass
class FarmerRow:
    """Represents one row from the Farmer Extract Excel sheet."""

    row_num: int
    product_name: str
    category: str
    ordered_qty: Optional[float]
    delivered_qty: Optional[float]
    unit: str
    cost_price: Optional[float]
    pack_size: Optional[float]
    pack_count: Optional[float]
    sale_price: Optional[float]
    mrp: Optional[float]
    data_notes: list[str]


def coerce_number(val: Any) -> Optional[float]:
    """Convert numeric values or numeric strings (with optional currency symbols/commas) to float."""
    if val is None:
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s.lower() in ("none", "nan", "na", "n/a", "-"):
        return None
    cleaned = s.replace(",", "").replace("₹", "").replace("Rs.", "").replace("Rs", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return None


def coerce_text(val: Any) -> str:
    """Convert cell value to stripped string (empty string for None)."""
    if val is None:
        return ""
    return str(val).strip()


def _is_ooxml_zip(raw_bytes: bytes) -> bool:
    """Check whether raw bytes represent a ZIP/OOXML (.xlsx) archive."""
    return len(raw_bytes) >= 4 and raw_bytes[:4] == b"PK\x03\x04" and zipfile.is_zipfile(io.BytesIO(raw_bytes))


def load_workbook_from_bytes(raw_bytes: bytes, label: str = "workbook.xlsx", data_only: bool = False) -> Workbook:
    """Load an Excel workbook from raw bytes, supporting OOXML files even if named .xls."""
    if _is_ooxml_zip(raw_bytes):
        return openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=data_only)

    raise ValueError(
        f"Unsupported Excel binary format for '{label}'. "
        "Please save the workbook as .xlsx (OOXML) or ensure it is a valid .xlsx archive."
    )


def load_workbook_resilient(path: Path, data_only: bool = False) -> Workbook:
    """Load an Excel workbook, supporting OOXML files even if named with a .xls extension."""
    if not path.exists():
        raise FileNotFoundError(f"Excel file not found: {path}")

    return load_workbook_from_bytes(path.read_bytes(), label=path.name, data_only=data_only)


def build_header_map(ws: Worksheet) -> dict[str, int]:
    """Map normalized (lowercase, collapsed whitespace) header names to 1-based column indices."""
    header_map: dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(1, col_idx).value
        if val is not None:
            key = " ".join(str(val).strip().lower().split())
            if key and key not in header_map:
                header_map[key] = col_idx
    return header_map


def _col_idx(header_map: dict[str, int], name: str, required: bool = True) -> Optional[int]:
    key = " ".join(name.strip().lower().split())
    idx = header_map.get(key)
    if idx is None and required:
        raise KeyError(f"Required column '{name}' not found in sheet headers: {list(header_map.keys())}")
    return idx


def load_product_catalog_from_workbook(
    wb: Workbook,
    cols: ColumnConfig = ColumnConfig(),
) -> tuple[Workbook, Worksheet, dict[str, int], list[ProductRow], list[dict[str, Any]]]:
    """Parse an opened Product Details Workbook into structured rows and data quality issues."""
    ws = wb.active
    hmap = build_header_map(ws)

    idx_id = _col_idx(hmap, cols.prod_id)
    idx_parent = _col_idx(hmap, cols.prod_parent_name)
    idx_child = _col_idx(hmap, cols.prod_child_name)
    idx_code = _col_idx(hmap, cols.prod_item_code)
    idx_price = _col_idx(hmap, cols.prod_price)
    idx_mrp = _col_idx(hmap, cols.prod_mrp)
    idx_stock = _col_idx(hmap, cols.prod_stock)
    idx_qty = _col_idx(hmap, cols.prod_qty)
    idx_unit = _col_idx(hmap, cols.prod_unit)
    idx_type = _col_idx(hmap, cols.prod_type)
    idx_cat = _col_idx(hmap, cols.prod_category)
    idx_sub = _col_idx(hmap, cols.prod_sub_category)
    idx_brand = _col_idx(hmap, cols.prod_brand, required=False)
    idx_status = _col_idx(hmap, cols.prod_status, required=False)

    products: list[ProductRow] = []
    issues: list[dict[str, Any]] = []
    seen_ids: dict[str, int] = {}

    for r in range(2, ws.max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if all(v is None or str(v).strip() == "" for v in row_vals):
            issues.append({
                "source": "Product Details",
                "row": r,
                "issue_type": "blank_row",
                "details": "Completely blank row skipped during matching.",
            })
            continue

        parent_name = coerce_text(ws.cell(r, idx_parent).value)
        if not parent_name:
            issues.append({
                "source": "Product Details",
                "row": r,
                "issue_type": "missing_product_name",
                "details": "Row missing parent_product_name; skipped.",
            })
            continue

        pid = ws.cell(r, idx_id).value
        pid_str = coerce_text(pid)
        if pid_str:
            if pid_str in seen_ids:
                issues.append({
                    "source": "Product Details",
                    "row": r,
                    "issue_type": "duplicate_product_id",
                    "details": f"product_id '{pid_str}' also appears on row {seen_ids[pid_str]}.",
                })
            else:
                seen_ids[pid_str] = r

        unit_str = coerce_text(ws.cell(r, idx_unit).value)
        if unit_str.lower() == "250gm":
            issues.append({
                "source": "Product Details",
                "row": r,
                "issue_type": "combined_unit_string",
                "details": f"Unit column contains combined value '{unit_str}' (normalized automatically).",
            })

        price = coerce_number(ws.cell(r, idx_price).value)
        mrp = coerce_number(ws.cell(r, idx_mrp).value)
        stock = coerce_number(ws.cell(r, idx_stock).value)
        if price is not None and mrp is not None and price > mrp:
            issues.append({
                "source": "Product Details",
                "row": r,
                "issue_type": "price_exceeds_mrp",
                "details": f"Existing price ({price}) > mrp_price ({mrp}) for '{parent_name}'.",
            })

        products.append(
            ProductRow(
                row_num=r,
                product_id=pid,
                parent_name=parent_name,
                child_name=coerce_text(ws.cell(r, idx_child).value),
                item_code=coerce_text(ws.cell(r, idx_code).value),
                price=price,
                mrp_price=mrp,
                stock=stock,
                quantity=coerce_number(ws.cell(r, idx_qty).value),
                unit=unit_str,
                prod_type=coerce_text(ws.cell(r, idx_type).value),
                category=coerce_text(ws.cell(r, idx_cat).value),
                sub_category=coerce_text(ws.cell(r, idx_sub).value),
                brand=coerce_text(ws.cell(r, idx_brand).value) if idx_brand else "",
                status=coerce_text(ws.cell(r, idx_status).value) if idx_status else "",
            )
        )

    return wb, ws, hmap, products, issues


def load_product_catalog(
    path: Path,
    cols: ColumnConfig = ColumnConfig(),
) -> tuple[Workbook, Worksheet, dict[str, int], list[ProductRow], list[dict[str, Any]]]:
    """Load Product Details Excel from disk."""
    wb = load_workbook_resilient(path, data_only=False)
    return load_product_catalog_from_workbook(wb, cols)


def load_product_catalog_from_bytes(
    raw_bytes: bytes,
    label: str = "Product Details.xlsx",
    cols: ColumnConfig = ColumnConfig(),
) -> tuple[Workbook, Worksheet, dict[str, int], list[ProductRow], list[dict[str, Any]]]:
    """Load Product Details Excel from raw bytes."""
    wb = load_workbook_from_bytes(raw_bytes, label=label, data_only=False)
    return load_product_catalog_from_workbook(wb, cols)


def load_farmer_extract_from_workbooks(
    wb_val: Workbook,
    wb_frm: Workbook,
    cols: ColumnConfig = ColumnConfig(),
) -> tuple[list[FarmerRow], list[dict[str, Any]]]:
    """Parse Farmer Extract Workbooks (value + formula views), resolving Count of Pack."""
    ws_val = wb_val.active
    ws_frm = wb_frm.active
    hmap = build_header_map(ws_val)

    idx_name = _col_idx(hmap, cols.farm_name)
    idx_cat = _col_idx(hmap, cols.farm_category, required=False)
    idx_ord = _col_idx(hmap, cols.farm_ordered_qty, required=False)
    idx_deliv = _col_idx(hmap, cols.farm_delivered_qty)
    idx_unit = _col_idx(hmap, cols.farm_unit, required=False)
    idx_cost = _col_idx(hmap, cols.farm_cost_price, required=False)
    idx_pack_sz = _col_idx(hmap, cols.farm_pack_size, required=False)
    idx_pack_cnt = _col_idx(hmap, cols.farm_pack_count, required=False)
    idx_sale = _col_idx(hmap, cols.farm_sale_price)
    idx_mrp = _col_idx(hmap, cols.farm_mrp)

    farmer_rows: list[FarmerRow] = []
    issues: list[dict[str, Any]] = []

    try:
        for r in range(2, ws_val.max_row + 1):
            row_vals = [ws_val.cell(r, c).value for c in range(1, ws_val.max_column + 1)]
            if all(v is None or str(v).strip() == "" for v in row_vals):
                continue

            notes: list[str] = []
            name = coerce_text(ws_val.cell(r, idx_name).value)
            if not name:
                issues.append({
                    "source": "Farmer Extract",
                    "row": r,
                    "issue_type": "missing_product_name",
                    "details": "Farmer extract row has empty Product name; skipped.",
                })
                continue

            delivered = coerce_number(ws_val.cell(r, idx_deliv).value)
            pack_size = coerce_number(ws_val.cell(r, idx_pack_sz).value) if idx_pack_sz else None
            pack_count = coerce_number(ws_val.cell(r, idx_pack_cnt).value) if idx_pack_cnt else None

            # If Count of Pack is an uncached formula, compute Delivered / Pack Size
            if pack_count is None and delivered is not None and pack_size is not None and pack_size > 0:
                raw_formula = ws_frm.cell(r, idx_pack_cnt).value if idx_pack_cnt else None
                pack_count = delivered / pack_size
                notes.append(f"Computed Count of Pack ({pack_count:g}) from formula '{raw_formula}' / Delivered/PackSize.")

            if delivered is None:
                notes.append("Missing Delivered Qnty; stock will not be incremented unless resolved.")
            elif delivered < 0:
                notes.append(f"Negative Delivered Qnty ({delivered}); clamped/flagged.")

            sale_price = coerce_number(ws_val.cell(r, idx_sale).value)
            mrp = coerce_number(ws_val.cell(r, idx_mrp).value)
            if sale_price is None:
                notes.append("Missing Sale Price; existing price will be preserved on match.")
            if mrp is None:
                notes.append("Missing MRP; existing MRP will be preserved on match.")
            if sale_price is not None and mrp is not None and sale_price > mrp:
                notes.append(f"Sale Price ({sale_price}) > MRP ({mrp}).")

            if notes:
                issues.append({
                    "source": "Farmer Extract",
                    "row": r,
                    "issue_type": "row_data_note",
                    "details": f"{name}: " + " | ".join(notes),
                })

            farmer_rows.append(
                FarmerRow(
                    row_num=r,
                    product_name=name,
                    category=coerce_text(ws_val.cell(r, idx_cat).value) if idx_cat else "",
                    ordered_qty=coerce_number(ws_val.cell(r, idx_ord).value) if idx_ord else None,
                    delivered_qty=delivered,
                    unit=coerce_text(ws_val.cell(r, idx_unit).value) if idx_unit else "",
                    cost_price=coerce_number(ws_val.cell(r, idx_cost).value) if idx_cost else None,
                    pack_size=pack_size,
                    pack_count=pack_count,
                    sale_price=sale_price,
                    mrp=mrp,
                    data_notes=notes,
                )
            )
    finally:
        wb_val.close()
        wb_frm.close()

    return farmer_rows, issues


def load_farmer_extract(
    path: Path,
    cols: ColumnConfig = ColumnConfig(),
) -> tuple[list[FarmerRow], list[dict[str, Any]]]:
    """Load Farmer Extract Excel from disk."""
    wb_val = load_workbook_resilient(path, data_only=True)
    wb_frm = load_workbook_resilient(path, data_only=False)
    return load_farmer_extract_from_workbooks(wb_val, wb_frm, cols)


def load_farmer_extract_from_bytes(
    raw_bytes: bytes,
    label: str = "Farmer Extract.xlsx",
    cols: ColumnConfig = ColumnConfig(),
) -> tuple[list[FarmerRow], list[dict[str, Any]]]:
    """Load Farmer Extract Excel from raw bytes."""
    wb_val = load_workbook_from_bytes(raw_bytes, label=label, data_only=True)
    wb_frm = load_workbook_from_bytes(raw_bytes, label=label, data_only=False)
    return load_farmer_extract_from_workbooks(wb_val, wb_frm, cols)
