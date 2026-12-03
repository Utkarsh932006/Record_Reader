import tempfile
import unittest
from pathlib import Path
import openpyxl

from record_reader.builder import create_uptime_report_workbook
from record_reader.processor import process_report

DOCS_DIR = Path(__file__).resolve().parent.parent / "Docs"


class TestHaierReport(unittest.TestCase):
    def test_create_uptime_report_workbook(self):
        wb = create_uptime_report_workbook()
        self.assertEqual(wb.sheetnames, ["Uptime & Sr details", "Location SLA Summary"])
        self.assertEqual(wb["Uptime & Sr details"].max_column, 16)
        self.assertEqual(wb["Location SLA Summary"].max_column, 15)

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
            self.assertEqual(wb["Uptime & Sr details"]["M2"].value, "=(720-N2)/720")
            self.assertIn("COUNTIF", wb["Location SLA Summary"]["A2"].value)
            self.assertIn("MAXIFS", wb["Location SLA Summary"]["B2"].value)
            self.assertNotIn("DUMMYFUNCTION", wb["Location SLA Summary"]["B2"].value)
            self.assertTrue(wb.calculation.fullCalcOnLoad)
            template = openpyxl.load_workbook(template_file)
            self.assertEqual(
                wb["Uptime & Sr details"]["A1"].fill.fgColor.rgb,
                template["Uptime & Sr details"]["A1"].fill.fgColor.rgb,
            )


if __name__ == "__main__":
    unittest.main()
