"""Builds the Haier location-level uptime report workbook."""

from __future__ import annotations

from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

DETAIL_SHEET = "Uptime & Sr details"
SUMMARY_SHEET = "Location SLA Summary"

DETAIL_HEADERS = [
    "Location",
    "ISP Name",
    "Customer Name",
    "SR Number",
    "SR Creation",
    "Resolved Time",
    "SR Status",
    "Duration",
    "Case Type",
    "SLA status",
    "Attribution",
    "SI Number",
    "Uptime",
    "Duration in Hrs",
    "Attributed To",
    "Resolution Comments(Based on E noc Report)",
]
SUMMARY_HEADERS = [
    "Location",
    "Customer Name",
    "SR Number",
    "SR Creation",
    "Resolved Time",
    "SR Status",
    "Duration",
    "Case Type",
    "SLA status",
    "Attribution",
    "SI Number",
    "Uptime",
    "Duration in Hrs",
    "Attributed To",
    "Resolution Comments(Based on E noc Report)",
]

DETAIL_WIDTHS = [
    25.75, 14.0, 12.75, 9.25, 15.75, 13.13, 8.75, 8.25,
    8.5, 8.88, 8.75, 18.13, 7.63, 13.13, 13.0, 47.63,
]
SUMMARY_WIDTHS = [
    22.0, 12.75, 9.25, 9.63, 11.75, 8.13, 8.25, 8.5,
    8.88, 8.75, 18.13, 7.13, 11.88, 13.0, 47.88,
]


def _create_empty_workbook() -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    header_fill = PatternFill("solid", fgColor="F2F2F2")
    header_font = Font(name="Arial", size=10, bold=True)
    body_font = Font(name="Arial", size=10)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for title, headers, widths in (
            (DETAIL_SHEET, DETAIL_HEADERS, DETAIL_WIDTHS),
            (SUMMARY_SHEET, SUMMARY_HEADERS, SUMMARY_WIDTHS),
    ):
        ws = wb.create_sheet(title)
        for col, (header, width) in enumerate(zip(headers, widths), start=1):
            cell = ws.cell(1, col, header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
            ws.column_dimensions[get_column_letter(col)].width = width
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        ws.sheet_format.defaultRowHeight = 15.75
    return wb


def create_uptime_report_workbook(template_file: Path | None = None) -> openpyxl.Workbook:
    """Load the report design template, or create a matching blank workbook."""
    if template_file is None:
        wb = _create_empty_workbook()
    else:
        wb = openpyxl.load_workbook(template_file)
        required_sheets = {DETAIL_SHEET, SUMMARY_SHEET}
        if not required_sheets.issubset(wb.sheetnames):
            raise ValueError(
                f"Report template must contain sheets {DETAIL_SHEET!r} and {SUMMARY_SHEET!r}."
            )

        for sheet_name in (DETAIL_SHEET, SUMMARY_SHEET):
            ws = wb[sheet_name]
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.value = None
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    return wb


def _copy_row_style(ws: Worksheet, source_row: int, target_row: int) -> None:
    if source_row == target_row:
        return
    for col in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy(source.alignment)
    if ws.row_dimensions[source_row].height is not None:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def add_circuit_row(
        ws: Worksheet,
        row: int,
        *,
        location: str,
        isp_name: str,
        si_number: int | str,
        duration_text: str,
        duration_hours: float,
        month_minutes: int,
        attributed_to: str | None,
        comments: str | None,
) -> None:
    """Add a location/ISP record and its Excel-calculated SLA and uptime."""
    _copy_row_style(ws, 2, row)
    ws.cell(row, 1, location)
    ws.cell(row, 2, isp_name)
    ws.cell(row, 8, duration_text)
    ws.cell(row, 10, f'=IF(M{row}>=0.997,"Met","Breached")')
    ws.cell(row, 12, si_number)
    ws.cell(row, 12).number_format = "@"
    ws.cell(row, 13, f"=({month_minutes}-(N{row}*60))/{month_minutes}")
    ws.cell(row, 14, duration_hours)
    ws.cell(row, 15, attributed_to)
    ws.cell(row, 16, comments)


def add_location_summary_formulas(
        ws: Worksheet,
        row_count: int,
        detail_row_count: int,
) -> None:
    """Add formulas selecting each location's circuit with the best uptime.

    A location remains functional while either ISP link is available, so the
    summary uses the circuit with the *smallest* outage duration.
    """
    if row_count == 0 or detail_row_count == 0:
        return

    _copy_row_style(ws, 2, row_count + 1)
    last_detail_row = detail_row_count + 1
    detail_locations = f"'{DETAIL_SHEET}'!$A$2:$A${last_detail_row}"
    detail_durations = f"'{DETAIL_SHEET}'!$N$2:$N${last_detail_row}"

    for row in range(2, row_count + 2):
        _copy_row_style(ws, 2, row)
        ws.cell(
            row,
            1,
            f'=IFERROR(INDEX({detail_locations},MATCH(0,'
            f'INDEX(COUNTIF($A$1:A{row - 1},{detail_locations}),0,0),0)),"")',
        )
        for summary_col in range(2, 16):
            detail_col = get_column_letter(summary_col + 1)
            detail_values = (
                f"'{DETAIL_SHEET}'!{detail_col}$2:{detail_col}${last_detail_row}"
            )
            match_row = (
                f"MATCH(1,INDEX(({detail_locations}=$A{row})*"
                f"({detail_durations}=MINIFS({detail_durations},"
                f"{detail_locations},$A{row})),0),0)"
            )
            value = f"INDEX({detail_values},{match_row})"
            ws.cell(
                row,
                summary_col,
                f'=IFERROR(IF({value}="","",{value}),"")',
            )
        ws.cell(row, 11).number_format = "@"
