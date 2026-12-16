from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

from printerproof.adapter import write
from printerproof.issue_guidance import add_issue_guidance, guidance_from_workbook


class IssueGuidanceTests(unittest.TestCase):
    def setUp(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "BPR"
        sheet.append(["Issue Key", "Meaning", "Action"])
        sheet.append(["Phone Number Mismatch", "Phone meaning", "Phone action"])
        sheet.append(["Missing license?; Review checkboxes", "License meaning", "License action"])
        sheet.append(["Missing qual data", "Qual meaning", "Qual action"])
        sheet.append(["Spelling: Inconsistent spelling", "Spelling meaning", "Line one\nLine two"])
        self.guidance = guidance_from_workbook(workbook)

    def test_matches_renamed_and_combined_issues(self):
        issues = [
            "Phone Numbers Mismatch",
            "Missing license?; review checkboxes; missing qual data",
            "Unknown issue",
        ]
        rows = list(add_issue_guidance([{"Issue": issue} for issue in issues], self.guidance))
        self.assertEqual([row["Issue"] for row in rows], issues)
        self.assertEqual(rows[0]["Meaning"], "Phone meaning")
        self.assertEqual(rows[1]["Action"], "License action\n\nQual action")
        self.assertEqual((rows[2]["Meaning"], rows[2]["Action"]), ("", ""))

    def test_workbook_places_guidance_after_found(self):
        errors = [{"Issue": "Phone Numbers Mismatch", "Found": "555-0100", "Page": 8, "Priority": "P1"}]
        spelling = [{"Issue": "Spelling: Inconsistent spelling -- 'example'", "Priority": "P2"}]
        with TemporaryDirectory() as directory:
            path = Path(directory) / "proof.xlsx"
            write(path, errors, [], {}, None, spellcheck=spelling, issue_guidance=self.guidance)
            workbook = load_workbook(path)
            self.addCleanup(workbook.close)
            for name in ("Errors", "Spellcheck"):
                self.assertEqual(
                    [cell.value for cell in workbook[name][1][5:]],
                    ["Found", "Reviewed", "Meaning", "Action", "Page", "Source", "Priority"],
                )
                self.assertIsNone(workbook[name]["G2"].value)
            self.assertEqual(workbook["Errors"]["H2"].value, "Phone meaning")
            self.assertEqual(workbook["Errors"]["J2"].value, 8)
            self.assertEqual(workbook["Errors"]["L2"].fill.patternType, "solid")
            self.assertEqual(workbook["Spellcheck"]["I2"].value, "Line one\nLine two")
