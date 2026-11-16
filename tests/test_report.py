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
        self.assertEqual(wb.sheetnames, ["Uptime & Sr details", "Power Issue", "Inventory"])
        self.assertEqual(wb["Uptime & Sr details"].max_column, 14)
        self.assertEqual(wb["Power Issue"].max_column, 4)
        self.assertEqual(wb["Inventory"].max_column, 11)

    def test_process_report_e2e(self):
        isp_file = DOCS_DIR / "Haier ISP Oct.xlsx"
        fw_file = DOCS_DIR / "Haier Firewall Oct.xlsx"
        ref_file = DOCS_DIR / "Haier Uptime & Utilization Oct'26.xlsx"

        with tempfile.TemporaryDirectory() as tmp_dir:
            out_file = Path(tmp_dir) / "test_output.xlsx"
            result_path = process_report(
                isp_file=isp_file,
                firewall_file=fw_file,
                output_file=out_file,
                reference_file=ref_file,
            )

            self.assertTrue(result_path.exists())
            wb = openpyxl.load_workbook(result_path)
            self.assertIn("Uptime & Sr details", wb.sheetnames)
            self.assertIn("Power Issue", wb.sheetnames)
            self.assertIn("Inventory", wb.sheetnames)
            self.assertGreater(wb["Uptime & Sr details"].max_row, 100)
            self.assertEqual(wb["Inventory"].max_row, 67)


if __name__ == "__main__":
    unittest.main()
