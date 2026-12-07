"""Tests on the fictional demo data."""
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from demo import fake_refinitiv
from demo.sample_data import create_sample_data
from peer_report.excel_output import write_report
from peer_report.market_data import MarketData
from peer_report.report import build_report
from peer_report.workbooks import Workbooks


class ReportTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self.tmp.name)
        create_sample_data(self.folder)
        self.workbooks = Workbooks(self.folder / "data")

    def tearDown(self):
        self.tmp.cleanup()

    def build(self):
        return build_report(self.folder / "input_user.xlsx", self.workbooks,
                            MarketData(fake_refinitiv))

    def test_peer_groups_and_averages(self):
        table, companies = self.build()
        rows = table.set_index("Name")
        self.assertEqual(companies, 5)
        self.assertAlmostEqual(rows.loc["💼 Ø Apparel", "P/E"], (18.4 + 22.0 + 15.5) / 3)
        self.assertIn("🏭 Ø Consumer Discretionary", rows.index)

    def test_error_text_becomes_empty(self):
        self.assertEqual(self.workbooks.metrics("SEEF.DEMO", ["ROE"]), {"ROE": ""})

    def test_api_field_without_prefix(self):
        values = MarketData(fake_refinitiv).company_values(["ALPA.DEMO"], ["EBIT"])
        self.assertTrue(values["ALPA.DEMO"]["EBIT"])

    def test_excel_file_is_written(self):
        table, companies = self.build()
        output = self.folder / "output.xlsx"
        write_report(table, output, companies)
        sheet = load_workbook(output).active
        self.assertTrue(sheet["A1"].value.endswith("Apparel"))
        self.assertEqual(sheet["A2"].value, "Name")


if __name__ == "__main__":
    unittest.main()
