"""Unit tests for intelligent matching, ambiguity flagging, and false-positive rejection."""

import unittest

from src.config import MatchConfig
from src.io_utils import FarmerRow, ProductRow
from src.matcher import group_catalog_products, match_farmer_row


def _make_prod(
    row_num: int,
    parent: str,
    child: str = "-",
    qty: float = 1,
    unit: str = "Piece",
    cat: str = "Veggies & Fruits",
    sub: str = "Vegetables",
    price: float = 50.0,
    mrp: float = 55.0,
    stock: float = 10.0,
) -> ProductRow:
    return ProductRow(
        row_num=row_num,
        product_id=str(row_num),
        parent_name=parent,
        child_name=child,
        item_code=f"CODE{row_num}",
        price=price,
        mrp_price=mrp,
        stock=stock,
        quantity=qty,
        unit=unit,
        prod_type="child_product",
        category=cat,
        sub_category=sub,
        brand="Sudh Desi",
        status="Enabled",
    )


def _make_farmer(
    name: str,
    cat: str = "Vegetables",
    delivered: float = 2.0,
    unit: str = "kg",
    pack_size: float = 1.0,
    pack_count: float = 2.0,
    sale_price: float = 45.0,
    mrp: float = 50.0,
) -> FarmerRow:
    return FarmerRow(
        row_num=2,
        product_name=name,
        category=cat,
        ordered_qty=delivered,
        delivered_qty=delivered,
        unit=unit,
        cost_price=30.0,
        pack_size=pack_size,
        pack_count=pack_count,
        sale_price=sale_price,
        mrp=mrp,
        data_notes=[],
    )


class TestMatcher(unittest.TestCase):
    def setUp(self) -> None:
        self.catalog = [
            _make_prod(10, "Yellow Capsicum - Natural ", "ढाई सौ ग्राम", 250, "gm", "Veggies & Fruits", "Salads"),
            _make_prod(11, "Yellow Capsicum - Natural ", "450-550 gm", 500, "gm", "Veggies & Fruits", "Salads"),
            _make_prod(12, "Palak / Spinach - Natural", "-", 1, "Bundle", "Veggies & Fruits", "Leafy Vegetables"),
            _make_prod(13, "Malbar Spinach  - Natural", "-", 1, "Bundle", "Veggies & Fruits", "Leafy Vegetables"),
            _make_prod(14, "Rose Apple/Panneer - Natural", "आधा किलो", 500, "gm", "Veggies & Fruits", "Fruits"),
            _make_prod(15, "Rose Apple/Panneer - Natural", "एक किलो", 1, "kg", "Veggies & Fruits", "Fruits"),
            _make_prod(16, "Green Grapes - Natural", "आधा किलो", 500, "gm", "Not Used", "Not Used"),
            _make_prod(17, "Kanji Traditional Drink (Beetroot) - Natural", "ढाई सौ", 250, "ml", "Ready to Eat", "Drinks"),
            _make_prod(18, "Wheat/Gehun/Godi (Sharbati) - Natural", "एक किलो", 1, "kg", "Groceries", "Grains-Pulses"),
            _make_prod(19, "Bottle Gourd/Lauki/ (Long)", "Approx 500 - 600 gm", 1, "Piece", "Veggies & Fruits", "Vegetables"),
            _make_prod(20, "Papaya", "950 - 1050 gm", 1, "Piece", "Veggies & Fruits", "Fruits"),
        ]
        self.groups = group_catalog_products(self.catalog)
        self.cfg = MatchConfig()

    def test_word_order_and_pack_disambiguation(self) -> None:
        # 'Capsicum Yellow' (reversed word order) with 0.25 kg pack -> matches Row 10 (250 gm)
        f = _make_farmer("Capsicum Yellow", cat="Vegetables", delivered=2, unit="kg", pack_size=0.25, pack_count=8)
        out = match_farmer_row(f, self.groups, self.cfg)
        self.assertEqual(out.status, "MATCHED")
        self.assertEqual(out.matched_product.row_num, 10)

    def test_spelling_variation_and_bilingual_synonym(self) -> None:
        # Typo 'Malabar Spinch' -> 'Malbar Spinach  - Natural'
        f1 = _make_farmer("Malabar Spinch", cat="Leafy Vegetables", delivered=5, unit="Bundle", pack_size=1, pack_count=5)
        out1 = match_farmer_row(f1, self.groups, self.cfg)
        self.assertEqual(out1.status, "MATCHED")
        self.assertEqual(out1.matched_product.row_num, 13)

        # Synonym 'Spinach' -> 'Palak / Spinach - Natural'
        f2 = _make_farmer("Spinach", cat="Leafy Vegetables", delivered=5, unit="Bundle", pack_size=1, pack_count=5)
        out2 = match_farmer_row(f2, self.groups, self.cfg)
        self.assertEqual(out2.status, "MATCHED")
        self.assertEqual(out2.matched_product.row_num, 12)

        # Hindi synonym 'Lauki Long' -> 'Bottle Gourd/Lauki/ (Long)'
        f3 = _make_farmer("Lauki Long", cat="Vegetables", delivered=3, unit="Piece", pack_size=1, pack_count=3)
        out3 = match_farmer_row(f3, self.groups, self.cfg)
        self.assertEqual(out3.status, "MATCHED")
        self.assertEqual(out3.matched_product.row_num, 19)

    def test_variant_mismatch_flagged_ambiguous(self) -> None:
        f = _make_farmer("Rose Apple", cat="Fruits", delivered=2, unit="kg", pack_size=0.25, pack_count=8)
        out = match_farmer_row(f, self.groups, self.cfg)
        self.assertEqual(out.status, "AMBIGUOUS")
        self.assertIsNone(out.matched_product)

    def test_false_positive_rejections(self) -> None:
        for name, cat in [
            ("Lettuce Green", "Salads"),
            ("Beetroot Ooty", "Vegetables"),
            ("Cauliflower, 1 pc", "Vegetables"),
        ]:
            f = _make_farmer(name, cat=cat, delivered=2, unit="kg", pack_size=1, pack_count=2)
            out = match_farmer_row(f, self.groups, self.cfg)
            self.assertEqual(out.status, "UNMATCHED", f"Expected {name} to be UNMATCHED, got {out.status}: {out.match_reason}")


if __name__ == "__main__":
    unittest.main()
