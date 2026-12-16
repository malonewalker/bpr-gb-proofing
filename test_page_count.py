import json
from pathlib import Path
import unittest

from PyPDF2 import PdfReader

from printerproof.adapter import printerproof_rows
from printerproof.bpr_textproof import check_assembly


TEST_DATA = Path(__file__).parent / "test-data"
ISSUE = "Page count not divisible by 8"


class PageCountTests(unittest.TestCase):
    def check_report(self, assembly, offset):
        path = TEST_DATA / "printerproof-test-output" / "run" / "results" / "results.json"
        results = json.loads(path.read_text(encoding="utf-8"))
        results["assembly"] = assembly
        results["folios"]["offset"] = offset
        errors, coverage = printerproof_rows(results, "BPR")
        report = next(row for row in coverage if row["Check"] == "Page count divisible by 8")
        return [row for row in errors if row["Issue"] == ISSUE], report

    def test_cobb_fixture_excludes_four_covers_and_the_separate_spine(self):
        pdf = PdfReader(TEST_DATA / "Cobb Fall 2026 Book_v1 (1).pdf")
        geo = [{"w": float(page.cropbox.width), "h": float(page.cropbox.height)} for page in pdf.pages]
        assembly = check_assembly([{"indb": None}] * len(geo), geo)

        self.assertEqual(assembly["physical_pages"], 133)
        self.assertEqual(assembly["spine_page"], 1)
        self.assertEqual(assembly["spine_pages"], 1)
        self.assertEqual(assembly["interior_pages"], 128)
        errors, report = self.check_report(assembly, offset=None)
        self.assertEqual(errors, [])
        self.assertEqual(report["Status"], "PASS")

    def test_books_without_spines_exclude_only_the_four_covers(self):
        for physical_pages, status in ((132, "PASS"), (133, "FIX")):
            with self.subTest(physical_pages=physical_pages):
                geo = [{"w": 585, "h": 756}] * physical_pages
                assembly = check_assembly([{"indb": None}] * physical_pages, geo)

                self.assertEqual(assembly["spine_pages"], 0)
                errors, report = self.check_report(assembly, offset=3)
                self.assertEqual(report["Status"], status)
                self.assertEqual(len(errors), int(status == "FIX"))
                if errors:
                    self.assertIn("129 interior pages", errors[0]["Found"])

    def test_older_results_can_use_the_folio_offset(self):
        errors, report = self.check_report({"physical_pages": 133, "duplicate_stamps": {}}, offset=3)

        self.assertEqual(errors, [])
        self.assertEqual(report["Status"], "PASS")
