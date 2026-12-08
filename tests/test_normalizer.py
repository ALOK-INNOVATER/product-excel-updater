"""Unit tests for text, alias, and unit/pack-size normalization."""

import unittest

from src.normalizer import (
    extract_aliases,
    parse_pack_from_text,
    resolve_catalog_pack,
    strip_noise_and_clean,
    to_canonical_unit,
    tokenize,
)


class TestNormalizer(unittest.TestCase):
    def test_strip_noise_and_devanagari(self) -> None:
        cleaned = strip_noise_and_clean("Desi Cow Fresh A2 Milk (देसी गाय दूध)")
        self.assertEqual(cleaned, "desi cow fresh a2 milk")
        self.assertEqual(tokenize(cleaned, drop_stopwords=True), ["cow", "a2", "milk"])
        self.assertEqual(
            strip_noise_and_clean("Cauliflower, 1 pc"),
            "cauliflower",
        )
        self.assertEqual(
            strip_noise_and_clean("Raw Banana (For Curry) - Natural"),
            "raw banana",
        )

    def test_extract_aliases_slash_and_parens(self) -> None:
        aliases = extract_aliases("Palak / Spinach - Natural")
        self.assertIn("palak", aliases)
        self.assertIn("spinach", aliases)

        aliases_rose = extract_aliases("Rose Apple/Panneer - Natural")
        self.assertIn("rose apple", aliases_rose)
        self.assertIn("panneer", aliases_rose)

    def test_canonical_units_and_combined_strings(self) -> None:
        self.assertEqual(to_canonical_unit(0.25, "kg"), (250.0, "gm"))
        self.assertEqual(to_canonical_unit(500, "gm"), (500.0, "gm"))
        self.assertEqual(to_canonical_unit(250, "250gm"), (250.0, "gm"))
        self.assertEqual(to_canonical_unit(1.5, "ltr"), (1500.0, "ml"))
        self.assertEqual(to_canonical_unit(1, "Piece"), (1.0, "piece"))
        self.assertEqual(to_canonical_unit(1, "Bundle"), (1.0, "bundle"))

    def test_hindi_and_range_pack_parsing(self) -> None:
        p1 = parse_pack_from_text("ढाई सौ ग्राम ")
        self.assertIsNotNone(p1)
        self.assertEqual((p1.value, p1.unit), (250.0, "gm"))

        p2 = parse_pack_from_text("आधा किलो")
        self.assertIsNotNone(p2)
        self.assertEqual((p2.value, p2.unit), (500.0, "gm"))

        p3 = resolve_catalog_pack(1, "Piece", "950 - 1050 gm")
        self.assertEqual(p3.unit, "piece")
        self.assertEqual(p3.approx_range_gm, (950.0, 1050.0))


if __name__ == "__main__":
    unittest.main()
