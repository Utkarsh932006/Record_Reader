import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

from record_reader.builder import create_uptime_report_workbook
from record_reader.processor import _report_month_minutes, process_report

DOCS_DIR = Path(__file__).resolve().parent.parent / "Docs"


class TestHaierReport(unittest.TestCase):
    def test_create_uptime_report_workbook(self):
        wb = create_uptime_report_workbook()
        self.assertEqual(wb.sheetnames, ["Uptime & Sr details", "Location SLA Summary"])
        self.assertEqual(wb["Uptime & Sr details"].max_column, 16)
        self.assertEqual(wb["Location SLA Summary"].max_column, 15)

    def test_report_period_comes_from_isp_filename(self):
        november_events = datetime(2026, 12, 1, 11, 37, 24)
        _, november_minutes = _report_month_minutes(
            Path("Haier ISP Nov.xlsx"),
            pd.Series([november_events]),
        )
        self.assertEqual(november_minutes, 30 * 24 * 60)

        february_events = datetime(2024, 2, 1)
        _, leap_february_minutes = _report_month_minutes(
            Path("Haier ISP February.xlsx"),
            pd.Series([february_events]),
        )
        self.assertEqual(leap_february_minutes, 29 * 24 * 60)

        with self.assertRaisesRegex(ValueError, "must follow"):
            _report_month_minutes(Path("isp_events.xlsx"), pd.Series([november_events]))

    def test_process_report_e2e(self):
        isp_file = DOCS_DIR / "Haier ISP Nov.xlsx"
        fw_file = DOCS_DIR / "Haier Firewall Nov.xlsx"
        template_file = DOCS_DIR / "Haier_Uptime & Utilization Nov-26.xlsx"

        with tempfile.TemporaryDirectory() as tmp_dir:
            out_file = Path(tmp_dir) / "test_output.xlsx"
            result_path = process_report(
                isp_file=isp_file,
                firewall_file=fw_file,
                output_file=out_file,
                template_file=template_file,
            )

            self.assertTrue(result_path.exists())
            wb = openpyxl.load_workbook(result_path, data_only=False)
            self.assertIn("Uptime & Sr details", wb.sheetnames)
            self.assertIn("Location SLA Summary", wb.sheetnames)
            self.assertEqual(wb["Uptime & Sr details"].max_row, 114)
            self.assertEqual(wb["Location SLA Summary"].max_row, 58)
            self.assertEqual(wb["Uptime & Sr details"]["J2"].value, '=IF(M2>=0.997,"Met","Breached")')
            self.assertEqual(wb["Uptime & Sr details"]["M2"].value, "=(43200-(N2*60))/43200")
            self.assertIsInstance(wb["Uptime & Sr details"]["L2"].value, str)
            self.assertEqual(wb["Uptime & Sr details"]["L2"].number_format, "@")
            self.assertEqual(wb["Location SLA Summary"]["K2"].number_format, "@")
            self.assertIn("COUNTIF", wb["Location SLA Summary"]["A2"].value)
            self.assertIn("MINIFS", wb["Location SLA Summary"]["B2"].value)
            self.assertNotIn("DUMMYFUNCTION", wb["Location SLA Summary"]["B2"].value)
            self.assertTrue(wb.calculation.fullCalcOnLoad)
            template = openpyxl.load_workbook(template_file)
            self.assertEqual(
                wb["Uptime & Sr details"]["A1"].fill.fgColor.rgb,
                template["Uptime & Sr details"]["A1"].fill.fgColor.rgb,
            )


if __name__ == "__main__":
    unittest.main()
