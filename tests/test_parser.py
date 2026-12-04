import unittest

from onbuy_listing_builder import parse_details, resolve_category


class ListingParserTests(unittest.TestCase):
    def setUp(self):
        self.sample = """# 1. MAIN PRODUCT TITLE
YUNJU Grey Mailing Bags Four Sizes Self Seal Plastic Postage Bags Pack of 25 Pcs

# 2. CATEGORY
Business, Office & Industrial Supplies > Packaging & Shipping Supplies

# 3. EAN
5055860661439

# 4. DESCRIPTION TITLE
25 Pack YUNJU Grey Self-Seal Plastic Mailing Bags, Assorted Small to Large Recyclable Postage Bags, Strong 55 Micron Parcel Packaging Bags

# 5. SUMMARY POINTS
- Strong Self-Seal Closure: Each mailing bag features a permanent self-adhesive strip for quick and easy sealing, helping keep parcels securely closed during transit.
- Secure and Tamper-Resistant Packaging: The strong adhesive closure makes sealed bags difficult to reopen, helping protect contents from accidental opening and tampering.
- Assorted Mailing Bag Sizes: Includes four listed sizes: 4.5 x 7 inches, 6.5 x 9 inches, 9 x 12 inches and 10 x 14 inches, providing options for packing small and larger items.
- Lightweight and Durable Material: Made from opaque 55-micron plastic, these lightweight grey mailing bags help protect parcels from dirt and moisture during everyday mailing.
- Recyclable and Versatile Packaging: These recyclable plastic postage bags are suitable for personal and business mailing, courier parcels, shipping, posting and storage of suitable items.

# 6. PRODUCT DETAILS
Width: 4.5, 6.5, 9 and 10 inches (assorted sizes)
Length: 7, 9, 12 and 14 inches (assorted sizes)
Height: Not specified
Material: Plastic, 55 Micron
Weight: 550 g

# 7. SKU
TEST-MAIL-BAG-25
# 8. BRAND
YUNJU
"""
        self.categories = {
            "22354": "Business, Office & Industrial Supplies > Packaging & Shipping Supplies > Packaging Boxes & Bags > Poly & Plastic Packaging Bags",
            "22357": "Business, Office & Industrial Supplies > Packaging & Shipping Supplies > Bubble Pack Supplies > Bubble Pack Pouches",
            "22361": "Business, Office & Industrial Supplies > Packaging & Shipping Supplies > Dunnage & Protectors > Packaging Newsprint",
            "35219": "Business, Office & Industrial Supplies > Packaging & Shipping Supplies > Packaging Tape & Dispensers > Packing Tape",
        }

    def test_markdown_headings_and_following_line_values(self):
        parsed = parse_details(self.sample)
        self.assertIn("YUNJU Grey Mailing Bags", parsed["Product_Name"])
        self.assertEqual(parsed["EAN / UPC"], "5055860661439")
        self.assertTrue(parsed["Description"].startswith("25 Pack YUNJU"))
        self.assertEqual(parsed["SKU"], "TEST-MAIL-BAG-25")
        self.assertEqual(parsed["Brand"], "YUNJU")

    def test_summary_points_are_separated(self):
        parsed = parse_details(self.sample)
        self.assertTrue(parsed["Summary_Point_One"].startswith("Strong Self-Seal Closure"))
        self.assertTrue(parsed["Summary_Point_Five"].startswith("Recyclable and Versatile Packaging"))

    def test_product_details_are_kept_as_attributes(self):
        parsed = parse_details(self.sample)
        self.assertEqual(parsed["Data_One_Name"], "Width")
        self.assertIn("4.5", parsed["Data_One_Value"])
        self.assertEqual(parsed["Data_Four_Name"], "Material")
        self.assertEqual(parsed["Data_Five_Name"], "Weight")

    def test_parent_category_resolves_to_relevant_official_leaf(self):
        parsed = parse_details(self.sample)
        paths = {path.lower().replace(" ", "").replace(">", "").replace("&", ""): cid
                 for cid, path in self.categories.items()}
        cid, path, unresolved = resolve_category(
            parsed["__category_input__"], paths, self.categories,
            set(self.categories), " ".join(str(v) for v in parsed.values())
        )
        self.assertEqual(cid, "22354")
        self.assertIn("Poly & Plastic Packaging Bags", path)
        self.assertIsNone(unresolved)


if __name__ == "__main__":
    unittest.main()
