from pathlib import Path
import unittest
from unittest.mock import patch

import pandas as pd

from printerproof.book_reference import (
    BOOK_NAME_COLUMN,
    QR_COLUMN,
    SUBHEADER_COLUMN,
    book_lookup_from_dataframe,
    check_book_reference,
    fetch_book_reference,
    match_book_reference,
)


class BookReferenceTests(unittest.TestCase):
    def test_preserves_full_bbb_book_name(self):
        frame = pd.DataFrame({"Book": ["  Winston-Salem  "], "Book Drop": ["2027 Spring"]})

        self.assertEqual(book_lookup_from_dataframe(frame), "Winston-Salem")

    def test_matches_reference_case_insensitively(self):
        frame = pd.DataFrame([{
            BOOK_NAME_COLUMN: "Cobb / Marietta",
            SUBHEADER_COLUMN: "",
            QR_COLUMN: "https://bit.ly/example",
        }])

        result = match_book_reference(frame, "cobb / marietta")
        self.assertEqual(result["book_name"], "Cobb / Marietta")

    def test_matches_cobb_fall_fixture_to_reference(self):
        path = Path(__file__).parent / "test-data" / "BPR Cobb Fall 2026 Data (1).csv"
        frame = pd.DataFrame([{
            BOOK_NAME_COLUMN: "Cobb / Marietta",
            SUBHEADER_COLUMN: "",
            QR_COLUMN: "https://bit.ly/example",
        }])
        with patch("printerproof.book_reference.download_published_reference", return_value=frame):
            result = fetch_book_reference(path)

        self.assertEqual(result["lookup"], "Cobb / Marietta")
        self.assertEqual(result["book_name"], "Cobb / Marietta")
        self.assertEqual(match_book_reference(frame, "Fall 2026 - Cobb / Marietta")["book_name"], "Cobb / Marietta")

    def test_prefers_exact_name_when_reference_includes_an_edition(self):
        frame = pd.DataFrame([
            {BOOK_NAME_COLUMN: "Cobb / Marietta", SUBHEADER_COLUMN: "", QR_COLUMN: "https://bit.ly/default"},
            {BOOK_NAME_COLUMN: "Fall 2026 - Cobb / Marietta", SUBHEADER_COLUMN: "", QR_COLUMN: "https://bit.ly/fall"},
        ])

        result = match_book_reference(frame, "Fall 2026 - Cobb / Marietta")

        self.assertEqual(result["back_cover_qr_bitly"], "https://bit.ly/fall")

    def test_rejects_ambiguous_reference_variants(self):
        frame = pd.DataFrame([
            {BOOK_NAME_COLUMN: "Northwest Suburbs", SUBHEADER_COLUMN: "Area One", QR_COLUMN: "https://bit.ly/one"},
            {BOOK_NAME_COLUMN: "Northwest Suburbs", SUBHEADER_COLUMN: "Area Two", QR_COLUMN: "https://bit.ly/two"},
        ])

        with self.assertRaisesRegex(ValueError, "ambiguous"):
            match_book_reference(frame, "Northwest Suburbs")

    def test_checks_spine_front_back_and_qr(self):
        reference = {
            "lookup": "Cobb / Marietta",
            "source_url": "https://example.test/reference.xlsx",
            "book_name": "Cobb / Marietta",
            "book_subheader": "",
            "back_cover_qr_bitly": "https://bit.ly/example",
        }
        layout = {
            1: "BEST PICK REPORTS | Cobb / Marietta",
            2: "Cobb / Marietta\nQuality Home Services Guide",
            3: "Back matter\nCobb / Marietta",
        }
        qr = {"destinations": {"https://bit.ly/example": [3]}}

        result = check_book_reference(layout, qr, reference)
        statuses = {item["name"]: item["status"] for item in result["checks"]}
        self.assertEqual(statuses["Spine book name"], "PASS")
        self.assertEqual(statuses["Front cover book name"], "PASS")
        self.assertEqual(statuses["Front cover book sub-header"], "Not applicable")
        self.assertEqual(statuses["Back cover book name"], "PASS")
        self.assertEqual(statuses["Back cover QR Bitly"], "PASS")

    def test_book_without_spine_checks_the_first_page_as_the_front_cover(self):
        reference = {
            "lookup": "Cherokee County",
            "source_url": "https://example.test/reference.xlsx",
            "book_name": "Cherokee County",
            "book_subheader": "Spring Edition",
            "back_cover_qr_bitly": "https://bit.ly/example",
        }
        layout = {1: "Spring Edition\nCherokee County", 2: "Inside front", 3: "Cherokee County"}
        qr = {"destinations": {"https://bit.ly/example": [3]}}

        checks = check_book_reference(layout, qr, reference, spine_page=None)["checks"]

        self.assertEqual([check["page"] for check in checks], [None, 1, 1, 3, 3])
        self.assertEqual([check["status"] for check in checks], ["Not applicable", "PASS", "PASS", "PASS", "PASS"])

    def test_spine_at_end_does_not_replace_the_back_cover(self):
        reference = {
            "lookup": "Cherokee County",
            "source_url": "https://example.test/reference.xlsx",
            "book_name": "Cherokee County",
            "book_subheader": "",
            "back_cover_qr_bitly": "https://bit.ly/example",
        }
        layout = {1: "Cherokee County", 2: "Interior", 3: "Cherokee County", 4: "Cherokee County spine"}
        qr = {"destinations": {"https://bit.ly/example": [3]}}

        checks = check_book_reference(layout, qr, reference, spine_page=4)["checks"]

        self.assertEqual([check["page"] for check in checks], [4, 1, 1, 3, 3])
        self.assertEqual(checks[-1]["status"], "PASS")


if __name__ == "__main__":
    unittest.main()
