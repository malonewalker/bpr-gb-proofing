from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from printerproof.bpr_textproof import check_qr


class CoverQRTests(unittest.TestCase):
    def test_2027_cover_captions_trigger_scans_without_affecting_interior_pages(self):
        pages = {
            1: "Scan to find providers near you.",
            2: "Local Service Providers: Scan to Apply!",
            3: "Scan to find\nproviders near you.",
        }
        with TemporaryDirectory() as workdir, patch("printerproof.bpr_textproof.sh") as render:
            results = check_qr("book.pdf", pages, workdir, verbose=False, back_cover_page=3)

        self.assertEqual([call.args[0][5] for call in render.call_args_list], ["2", "3"])
        self.assertEqual(set(results["short_by_page"]), {2, 3})

    def test_reference_can_require_a_back_cover_scan_without_a_caption(self):
        with TemporaryDirectory() as workdir, patch("printerproof.bpr_textproof.sh") as render:
            results = check_qr(
                "book.pdf", {1: "Back cover"}, workdir, verbose=False,
                back_cover_page=1, expect_back_cover_qr=True,
            )

        render.assert_called_once()
        self.assertEqual(results["short_by_page"][1]["expected"], 1)
