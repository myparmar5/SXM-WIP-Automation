from io import BytesIO
import unittest

import pandas as pd
from openpyxl import load_workbook

from report import build_report, make_workbook


class ReportTests(unittest.TestCase):
    def setUp(self):
        self.frame = pd.DataFrame({
            "Product SN": ["001", "001", "002", "003", "004", "005", "006", "007", ""],
            "Model": ["Tesla SXM5", "Tesla", "SXM6", "Tesla SXM4", "Tesla SXM6",
                      "Tesla", "Unrelated", "Tesla", "Tesla"],
            "Workstation Name": ["BAT", "fla_repair", " packing ", "RECEIVE",
                                 "SCRAP", "UPGRADE_NC", "TEST", " ", "FA_HOLD"],
            "Previous Station": ["TEST"] * 9,
        })

    def test_counts(self):
        summary, unknown, duplicates, audit = build_report(self.frame)
        counts = summary.set_index("Station")["Count"]
        self.assertEqual(counts["TEST"], 1)
        self.assertEqual(counts["Repair"], 1)
        self.assertEqual(counts["Packing"], 1)
        self.assertEqual(counts["RECEIVE"], 1)
        self.assertEqual(counts["FA_HOLD"], 1)
        self.assertEqual(audit["Source rows"], 9)
        self.assertEqual(audit["Rows included by model"], 8)
        self.assertEqual(audit["Rows excluded by model"], 1)
        self.assertEqual(audit["Main station subtotal"], 2)
        self.assertEqual(audit["Other station rows"], 3)
        self.assertEqual(audit["Rows with unmapped or blank station"], 3)
        self.assertEqual(set(unknown["Source Station"]), {"SCRAP", "UPGRADE_NC", "(blank)"})
        self.assertEqual(duplicates.to_dict("records"), [{"SN": "001", "Occurrences": 2}])
        self.assertEqual(audit["Blank SN rows in included models"], 1)

    def test_missing_current_station_is_error(self):
        with self.assertRaisesRegex(ValueError, "Workstation Name"):
            build_report(self.frame.drop(columns=["Workstation Name"]))

    def test_empty_report(self):
        summary, unknown, duplicates, audit = build_report(self.frame.iloc[:0])
        self.assertEqual(summary["Count"].sum(), 0)
        self.assertTrue(unknown.empty and duplicates.empty)
        self.assertEqual(audit["Rows included by model"], 0)

    def test_excel_roundtrip(self):
        payload = make_workbook(*build_report(self.frame))
        ws = load_workbook(BytesIO(payload))
        self.assertEqual(ws.sheetnames, ["SXM Summary", "Review", "Unmapped Stations", "Duplicate SNs"])
        self.assertEqual(ws["Duplicate SNs"]["A2"].value, "001")
        self.assertEqual(ws["SXM Summary"]["C18"].value, 2)
        self.assertEqual(ws["SXM Summary"]["A18"].value, "Total")

    def test_untrusted_text_is_not_formula(self):
        frame = self.frame.copy()
        frame.loc[0, "Workstation Name"] = "=1+1"
        book = load_workbook(BytesIO(make_workbook(*build_report(frame))))
        self.assertTrue(any(c.value == "=1+1" and c.data_type == "s" for c in book["Unmapped Stations"]["A"]))


if __name__ == "__main__":
    unittest.main()
