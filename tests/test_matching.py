import unittest
from decimal import Decimal

from update_catalogue import name_score, select_variant, unit_measure, as_decimal, patch_cell, parse_child_measure


class MatchingTests(unittest.TestCase):
    def test_word_order_and_descriptive_suffix(self):
        self.assertEqual(name_score("Yellow Capsicum", "Yellow Capsicum - Natural"), 100)
        self.assertGreater(name_score("Palak", "Palak / Spinach - Natural"), 85)
        self.assertLess(name_score("Cauliflower", "Mango Leaves (Puja)"), 85)

    def test_pack_size_converts_units(self):
        self.assertEqual(unit_measure(0.25, "kg"), ("mass", Decimal("250.00")))
        self.assertEqual(parse_child_measure("950 - 1050 gm"), ("mass", Decimal("1000")))

    def test_pack_size_selects_catalogue_variant(self):
        variants = [
            (10, ("Yellow Capsicum", "250 g", 55, 55, 0, 250, "gm")),
            (11, ("Yellow Capsicum", "500 g", 99, 99, 0, 500, "gm")),
        ]
        chosen, reason = select_variant(variants, 0.25, "kg", {"catalogue_quantity": 6, "unit": 7, "child_name": 2})
        self.assertIsNone(reason)
        self.assertEqual(chosen[0], 10)

    def test_pack_size_gap_requires_review(self):
        variants = [
            (10, ("Rose Apple", "500 g", 145, 150, 0, 500, "gm")),
            (11, ("Rose Apple", "1 kg", 279, 300, 0, 1, "kg")),
        ]
        chosen, reason = select_variant(variants, 0.25, "kg", {"catalogue_quantity": 6, "unit": 7, "child_name": 2})
        self.assertIsNone(chosen)
        self.assertIn("within 20%", reason)

    def test_cell_patch_preserves_other_cells(self):
        xml = b'<worksheet><sheetData><row r="2"><c r="E2" s="4" t="n"><v>1</v></c><c r="F2" s="5" t="n"><v>2</v></c></row></sheetData></worksheet>'
        changed = patch_cell(xml, "E2", "55")
        self.assertIn(b'<c r="E2" s="4" t="n"><v>55</v></c>', changed)
        self.assertIn(b'<c r="F2" s="5" t="n"><v>2</v></c>', changed)

    def test_self_closing_cell_is_populated(self):
        xml = b'<worksheet><sheetData><row r="2"><c r="E2" s="4" t="n"/></row></sheetData></worksheet>'
        changed = patch_cell(xml, "E2", "55")
        self.assertIn(b'<c r="E2" s="4" t="n"><v>55</v></c>', changed)

    def test_invalid_decimal_is_not_coerced(self):
        self.assertIsNone(as_decimal("not a number"))
        self.assertEqual(as_decimal("1,250.5"), Decimal("1250.5"))


if __name__ == "__main__":
    unittest.main()
