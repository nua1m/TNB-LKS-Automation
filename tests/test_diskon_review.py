import unittest
from datetime import datetime
from types import SimpleNamespace

from openpyxl import Workbook

from core.services.image_injector import ImageInjector
from core.services.quality_control import QualityControl


class DiskonReviewTests(unittest.TestCase):
    def setUp(self):
        workbook = Workbook()
        claim = workbook.active
        claim.title = "CLAIM"
        attachment = workbook.create_sheet("ATTACHMENT")
        claim["B3"] = attachment["B3"] = "SO1"
        claim["I3"] = datetime(2026, 1, 1)
        claim["R3"] = "KIV"
        self.handler = SimpleNamespace(ws_claim=claim, ws_attach=attachment)

    def test_no_timestamp_does_not_mark_blue_or_erase_remarks_two(self):
        report = ImageInjector.apply_diskon_checks(
            self.handler, {"SO1": {"old": "https://3msweb.tnb.com.my/old.jpg"}},
        )

        self.assertEqual(report["diskon_count"], 0)
        self.assertNotIn("review_rows", report)
        self.assertEqual(self.handler.ws_claim["R3"].value, "KIV")
        self.assertIsNone(self.handler.ws_claim["B3"].fill.patternType)
        self.assertIsNone(self.handler.ws_attach["B3"].fill.patternType)

    def test_confirmed_diskon_stays_yellow_and_missing_image_stays_red(self):
        report = ImageInjector.apply_diskon_checks(
            self.handler,
            {"SO1": {"old": "https://3msweb.tnb.com.my/2026/PB/old_read1784776767876.jpg"}},
        )
        self.assertEqual(report["diskon_count"], 1)
        self.assertIn("TECO LEWAT SEBAB DISKON", self.handler.ws_claim["Q3"].value)
        self.assertEqual(self.handler.ws_claim["R3"].value, "KIV")

        QualityControl.mark_diskon(self.handler, report["diskon_rows"])
        self.assertEqual(self.handler.ws_claim["B3"].fill.fgColor.rgb[-6:], "FFFF00")
        self.assertEqual(self.handler.ws_attach["B3"].fill.fgColor.rgb[-6:], "FFFF00")

        QualityControl.mark_defective(self.handler, {"SO1": ["card"]})
        self.assertEqual(self.handler.ws_claim["B3"].fill.fgColor.rgb[-6:], "FF0000")


if __name__ == "__main__":
    unittest.main()
