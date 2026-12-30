from io import BytesIO
import unittest

import pandas as pd
from openpyxl import load_workbook
from report import FAMILIES, classify_family, build_family_report, build_report, family_breakdowns, make_workbook


class FamilyReportTests(unittest.TestCase):
    def test_patterns_and_exact_matches(self):
        for pg in (506, 510, 520, 525, 530, 535, 540):
            self.assertEqual(classify_family(f" 692-2g{pg}-0205-5r0 "), f"PG {pg}")
        for pn, family in [
            ("900-21010-0040-000", "PCIE"),
            ("920-23487-2530-0R0", "Red October"),
            ("935-23187-0001-000", "SKJ"),
            ("935-23187-0001-0R0", "SKJ"),
            ("965-24496-0000-000", "SKJ"),
            ("965-24496-0000-0R0", "SKJ"),
            ("935-23587-A800-0R1", "Delta"),
            ("935-23587-0000-201", "Delta"),
            ("935-23587-0000-2R0", "Delta"),
            ("935-23587-A800-201", "Delta"),
            ("935-23587-A800-002", "Delta"),
            ("935-23587-0000-204", "Delta"),
        ]:
            self.assertEqual(classify_family(pn), family)
        for invalid in ["935-23587-AAAA-000", "935-23187-0001-999", "965-21010-0040-000", "692-2G999-0205-5R0", "", None]:
            self.assertIsNone(classify_family(invalid))

    def setUp(self):
        self.frame = pd.DataFrame({
            "Product SN": ["001", "001", "002", "", "004", "005", "006"],
            "Product PN": ["692-2G520-0205-5R0", "692-2G520-0205-5R0", "935-23187-0001-000",
                           "692-2G520-0205-5R0", "965-2G530-0001-0R0", "unknown", "920-23487-2530-0R0"],
            "Workstation Name": ["BAT", "BAT", "SCRAP", "BAT", "BAT_REPAIR", "FQC", ""],
            "Model": ["Tesla SXM5", "Tesla SXM5", "Skinny Joe", "Tesla", "GH200", "Tesla", "Red October"],
        })

    def test_pivot_all_models_and_raw_stations(self):
        pivot, unknown, audit = build_family_report(self.frame)
        p = pivot.set_index("Workstation Name")
        self.assertEqual(list(p.columns), FAMILIES + ["Grand Total"])
        self.assertEqual(p.at["BAT", "PG 520"], 2)
        self.assertEqual(p.at["BAT_REPAIR", "PG 530"], 1)
        self.assertEqual(p.at["SCRAP", "SKJ"], 1)
        self.assertEqual(p.at["(blank)", "Red October"], 1)
        self.assertEqual(p.at["Grand Total", "Grand Total"], 5)
        self.assertEqual(audit["Blank SN rows in selected families"], 1)
        self.assertEqual(unknown["Rows"].sum(), 1)

    def test_selected_and_empty_families(self):
        pivot, _, audit = build_family_report(self.frame, ["PG 520"])
        self.assertEqual(list(pivot.columns), ["Workstation Name", "PG 520", "Grand Total"])
        self.assertEqual(pivot.iloc[-1]["Grand Total"], 2)
        self.assertEqual(audit["Rows in selected families"], 3)
        pivot, _, _ = build_family_report(self.frame, [])
        self.assertEqual(pivot.iloc[-1]["Grand Total"], 0)

    def test_independent_positive_station_breakdowns(self):
        pivot, _, audit = build_family_report(self.frame)
        tables = family_breakdowns(pivot)
        self.assertEqual(list(tables), ["PG 520", "PG 530", "SKJ", "Red October"])
        self.assertEqual(tables["PG 520"].to_dict("records"), [
            {"Workstation Name": "BAT", "Count of Product SN": 2},
            {"Workstation Name": "Grand Total", "Count of Product SN": 2},
        ])
        self.assertNotIn("Delta", tables)
        total = sum(int(t.iloc[-1]["Count of Product SN"]) for t in tables.values() if not t.empty)
        self.assertEqual(total, audit["Counted Product SN rows"])
        for table in tables.values():
            self.assertTrue(table["Count of Product SN"].gt(0).all())

    def test_excel_export(self):
        family = build_family_report(self.frame)
        book = load_workbook(BytesIO(make_workbook(*build_report(self.frame), family)))
        self.assertEqual(book.sheetnames[4:], ["PG 520", "PG 530", "SKJ", "Red October", "Unclassified PNs", "PG Review"])
        ws = book["PG 520"]
        self.assertEqual(ws["A2"].value, "BAT")
        self.assertEqual(ws["B2"].value, 2)
        self.assertEqual(ws["A3"].value, "Grand Total")
        self.assertEqual(ws["B3"].value, 2)
        self.assertNotIn("Delta", book.sheetnames)


    def test_no_classified_records(self):
        frame = self.frame.iloc[0:0]
        family = build_family_report(frame)
        self.assertEqual(family_breakdowns(family[0]), {})
        book = load_workbook(BytesIO(make_workbook(*build_report(frame), family)))
        self.assertNotIn("Delta", book.sheetnames)
        self.assertEqual(book.sheetnames[4:], ["Unclassified PNs", "PG Review"])


if __name__ == "__main__":
    unittest.main()
