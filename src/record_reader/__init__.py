"""Record Reader - Haier Uptime & SLA Reporting Tool.

Reads ISP and Firewall event logs from Docs and generates an Excel report
matching the format of 'Haier Uptime & Utilization report'.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from record_reader.processor import find_matching_file, process_report

DOCS_DIR = Path(__file__).resolve().parent.parent.parent / "Docs"


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="record-reader",
        description="Generate Haier Uptime & Utilization Report from ISP and Firewall event logs.",
    )
    parser.add_argument(
        "--isp",
        type=Path,
        default=None,
        help="Path to NOC ISP event log Excel file (e.g. Docs/'Haier ISP Oct.xlsx').",
    )
    parser.add_argument(
        "--firewall",
        type=Path,
        default=None,
        help="Path to Firewall event log Excel file (e.g. Docs/'Haier Firewall Oct.xlsx').",
    )
    parser.add_argument(
        "--output",
        "-o",
        type=Path,
        default=None,
        help="Path for generated output report (defaults to Docs/Haier_Uptime_Report_Generated.xlsx).",
    )
    parser.add_argument(
        "--inventory",
        type=Path,
        default=None,
        help="Path to reference report or master inventory containing circuit details.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)

    docs_dir = DOCS_DIR
    isp_file = args.isp
    if isp_file is None:
        isp_file = find_matching_file(docs_dir, "*[iI][sS][pP]*.xlsx")
        if not isp_file:
            print("Error: Could not locate NOC ISP event log file in Docs folder.", file=sys.stderr)
            return 1

    fw_file = args.firewall
    if fw_file is None:
        fw_file = find_matching_file(docs_dir, "*[fF]irewall*.xlsx")
        if not fw_file:
            print("Error: Could not locate Firewall event log file in Docs folder.", file=sys.stderr)
            return 1

    out_file = args.output
    if out_file is None:
        out_file = docs_dir / "Haier_Uptime_Report_Generated.xlsx"

    ref_file = args.inventory
    if ref_file is None:
        ref_file = find_matching_file(docs_dir, "*[uU]ptime*.xlsx")

    try:
        process_report(
            isp_file=isp_file,
            firewall_file=fw_file,
            output_file=out_file,
            reference_file=ref_file,
        )
        return 0
    except Exception as exc:
        print(f"Error generating report: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
