"""Haier Uptime Report Builder.

Generates Excel reports matching the exact format, styling, fonts, and sheets
of 'Haier Uptime & Utilization Oct\'26.xlsx'.
"""

from __future__ import annotations

from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# === COLOR PALETTE (Trying to Match the given file, subject to change) ===
COLOR_HEADER_GRAY = "D9D9D9"  # Columns A, J, K, L header background
COLOR_HEADER_RED = "C00000"  # Columns B-I, M header background (Airtel Red)
COLOR_HEADER_GOLD = "D6DCE4"  # Column N header background
COLOR_SR_ROW = "FCE4D6"  # Soft peach background for incident/SR rows
COLOR_POWER_HEADER_LSI = "B8CCE4"  # Light steel blue for Power Issue Lsi/Location
COLOR_POWER_HEADER_SR = "C0E6F5"  # Ice blue for Count of SR / Reason
COLOR_INVENTORY_HEADER = "B4C6E7"  # Periwinkle blue for Inventory headers

# === FONTS ===
FONT_NAME = "Aptos Narrow"
FONT_HEADER_UPTIME = Font(name=FONT_NAME, size=8, bold=True, color="000000")
FONT_HEADER_RED = Font(name=FONT_NAME, size=8, bold=True, color="FFFFFF")
FONT_DATA_UPTIME = Font(name=FONT_NAME, size=9, bold=False, color="000000")

FONT_POWER_HEADER_1 = Font(name=FONT_NAME, size=11, bold=True, color="000000")
FONT_POWER_HEADER_2 = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_POWER_DATA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_POWER_TOTAL = Font(name=FONT_NAME, size=10, bold=True, color="000000")

FONT_INVENTORY_HEADER = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_INVENTORY_DATA = Font(name=FONT_NAME, size=10, bold=False, color="000000")

# === BORDERS ===
BORDER_THIN_BLACK = Side(style="thin", color="000000")
BORDER_THIN_GRAY = Side(style="thin", color="D9D9D9")

BORDER_BOX_BLACK = Border(
    left=BORDER_THIN_BLACK,
    right=BORDER_THIN_BLACK,
    top=BORDER_THIN_BLACK,
    bottom=BORDER_THIN_BLACK,
)

BORDER_BOX_GRAY = Border(
    left=BORDER_THIN_GRAY,
    right=BORDER_THIN_GRAY,
    top=BORDER_THIN_GRAY,
    bottom=BORDER_THIN_GRAY,
)


def create_uptime_report_workbook() -> openpyxl.Workbook:
    """Creates a blank workbook configured with the 3 required sheets and styles."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remove default 'Sheet'

    _setup_uptime_sr_sheet(wb)
    _setup_power_issue_sheet(wb)
    _setup_inventory_sheet(wb)

    return wb


def _setup_uptime_sr_sheet(
    wb: openpyxl.Workbook,
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(title="Uptime & Sr details")
    ws.row_dimensions[1].height = 45.0

    headers = [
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
        "Uptime %age",
        "Duration in Hrs\n(Bharti Attributed)",
        "Attributed To",
        "Resolution Comments(Based on E noc Report)",
    ]
    ws.append(headers)

    col_widths = {
        "A": 30.85,
        "B": 13.0,
        "C": 13.3,
        "D": 13.0,
        "E": 13.0,
        "F": 13.0,
        "G": 13.0,
        "H": 13.0,
        "I": 13.0,
        "J": 14.0,
        "K": 13.0,
        "L": 13.0,
        "M": 13.0,
        "N": 27.3,
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    red_cols = {2, 3, 4, 5, 6, 7, 8, 9, 13}
    for c_idx in range(1, 15):
        cell = ws.cell(1, c_idx)
        cell.border = BORDER_BOX_BLACK
        if c_idx in red_cols:
            cell.fill = PatternFill(
                start_color=COLOR_HEADER_RED,
                end_color=COLOR_HEADER_RED,
                fill_type="solid",
            )
            cell.font = FONT_HEADER_RED
        elif c_idx == 14:
            cell.fill = PatternFill(
                start_color=COLOR_HEADER_GOLD,
                end_color=COLOR_HEADER_GOLD,
                fill_type="solid",
            )
            cell.font = FONT_HEADER_UPTIME
        else:
            cell.fill = PatternFill(
                start_color=COLOR_HEADER_GRAY,
                end_color=COLOR_HEADER_GRAY,
                fill_type="solid",
            )
            cell.font = FONT_HEADER_UPTIME

        cell.alignment = Alignment(
            horizontal="center" if c_idx == 10 else "left",
            vertical="center",
            wrap_text=True,
        )

    return ws


def _setup_power_issue_sheet(
    wb: openpyxl.Workbook,
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(title="Power Issue")
    headers = ["Lsi", "Location", "Count of SR Number", "Outage Reason"]
    ws.append(headers)

    col_widths = {"A": 16.14, "B": 16.14, "C": 16.43, "D": 24.57}
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    for c_idx in range(1, 5):
        cell = ws.cell(1, c_idx)
        cell.border = BORDER_BOX_BLACK
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if c_idx in (1, 2):
            cell.fill = PatternFill(
                start_color=COLOR_POWER_HEADER_LSI,
                end_color=COLOR_POWER_HEADER_LSI,
                fill_type="solid",
            )
            cell.font = FONT_POWER_HEADER_1
        else:
            cell.fill = PatternFill(
                start_color=COLOR_POWER_HEADER_SR,
                end_color=COLOR_POWER_HEADER_SR,
                fill_type="solid",
            )
            cell.font = FONT_POWER_HEADER_2

    return ws


def _setup_inventory_sheet(
    wb: openpyxl.Workbook,
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(title="Inventory")
    headers = [
        "Customer_Name",
        "LSI",
        "BW_in_mbps",
        "Product",
        "Sub_product",
        "Service_Type",
        "media",
        "Active_primary_address",
        "Active_primary_city",
        "Active_secondary_address",
        "Active_secondary_city",
    ]
    ws.append(headers)

    col_widths = {
        "A": 33.43,
        "B": 16.14,
        "C": 10.71,
        "D": 13.29,
        "E": 23.43,
        "F": 17.29,
        "G": 15.43,
        "H": 20.57,
        "I": 13.57,
        "J": 13.0,
        "K": 13.0,
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    for c_idx in range(1, 12):
        cell = ws.cell(1, c_idx)
        cell.border = BORDER_BOX_BLACK
        cell.fill = PatternFill(
            start_color=COLOR_INVENTORY_HEADER,
            end_color=COLOR_INVENTORY_HEADER,
            fill_type="solid",
        )
        cell.font = FONT_INVENTORY_HEADER
        cell.alignment = Alignment(horizontal="left", vertical="center")

    return ws


def add_circuit_summary_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    customer_name: str,
    si_number: int | str,
    uptime_ratio: float = 1.0,
    bharti_duration: timedelta | None = None,
) -> int:
    """Appends a circuit master summary row to 'Uptime & Sr details'."""
    row_idx = ws.max_row + 1
    duration_val = bharti_duration if bharti_duration is not None else timedelta(0)

    # Empty values for columns B through I and M through N
    row_vals = [
        customer_name,
        None,
        None,
        None,
        None,
        None,
        None,
        None,
        None,
        si_number,
        uptime_ratio,
        duration_val,
        None,
        None,
    ]
    ws.append(row_vals)

    # Number formats
    cell_j = ws.cell(row_idx, 10)
    cell_j.number_format = "0"
    cell_j.font = FONT_DATA_UPTIME

    cell_k = ws.cell(row_idx, 11)
    cell_k.number_format = "0.00%"
    cell_k.font = FONT_DATA_UPTIME

    cell_l = ws.cell(row_idx, 12)
    cell_l.number_format = "[h]:mm:ss;@"
    cell_l.font = FONT_DATA_UPTIME

    for col in range(1, 15):
        ws.cell(row_idx, col).font = FONT_DATA_UPTIME

    return row_idx


def add_sr_incident_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    customer_name: str,
    sr_number: int | str,
    sr_creation: datetime,
    resolved_time: datetime,
    sr_status: str,
    duration: timedelta | None,
    case_type: str,
    sla_status: str | None,
    attribution: str,
    si_number: int | str,
    attributed_to: str,
    comments: str,
) -> int:
    """Appends an incident / SR detail row with peach background highlight."""
    row_idx = ws.max_row + 1
    duration_val = duration if duration is not None else timedelta(0)

    row_vals = [
        customer_name,
        sr_number,
        sr_creation,
        resolved_time,
        sr_status,
        duration_val,
        case_type,
        sla_status,
        attribution,
        si_number,
        None,
        None,
        attributed_to,
        comments,
    ]
    ws.append(row_vals)

    peach_fill = PatternFill(
        start_color=COLOR_SR_ROW, end_color=COLOR_SR_ROW, fill_type="solid"
    )

    for col in range(1, 15):
        cell = ws.cell(row_idx, col)
        cell.font = FONT_DATA_UPTIME
        cell.fill = peach_fill

    # Specific number formats
    ws.cell(row_idx, 3).number_format = "m/d/yy h:mm"
    ws.cell(row_idx, 4).number_format = "m/d/yy h:mm"
    ws.cell(row_idx, 6).number_format = "[h]:mm:ss;@"
    ws.cell(row_idx, 10).number_format = "0"

    return row_idx


def finalize_uptime_sheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """Enables auto-filters across the full table range."""
    ws.auto_filter.ref = ws.dimensions


def add_power_issue_entry(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    lsi: int | str,
    location: str,
    sr_count: int,
    outage_reason: str = "Customer end Power Issue",
) -> int:
    """Appends an entry to the 'Power Issue' sheet."""
    row_idx = ws.max_row + 1
    ws.append([lsi, location, sr_count, outage_reason])

    for col in range(1, 5):
        cell = ws.cell(row_idx, col)
        cell.font = FONT_POWER_DATA
        cell.border = BORDER_BOX_GRAY
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(row_idx, 1).number_format = "0"
    return row_idx


def finalize_power_issue_sheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """Adds the merged 'Total Sr' summary row at the bottom with a SUM formula."""
    last_data_row = ws.max_row
    total_row = last_data_row + 1

    ws.append(["Total Sr", None, f"=SUM(C2:C{last_data_row})", None])
    ws.merge_cells(f"A{total_row}:B{total_row}")

    ws.cell(total_row, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(total_row, 1).font = FONT_POWER_TOTAL
    ws.cell(total_row, 1).border = BORDER_BOX_BLACK

    cell_c = ws.cell(total_row, 3)
    cell_c.alignment = Alignment(horizontal="center", vertical="center")
    cell_c.font = FONT_POWER_TOTAL
    cell_c.border = BORDER_BOX_BLACK


def add_inventory_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    customer_name: str,
    lsi: int | str,
    bw: str,
    product: str,
    sub_product: str,
    service_type: str,
    media: str,
    primary_address: str,
    primary_city: str,
    sec_address: str | None = None,
    sec_city: str | None = None,
) -> int:
    """Appends a row to the 'Inventory' sheet."""
    row_idx = ws.max_row + 1
    ws.append(
        [
            customer_name,
            lsi,
            bw,
            product,
            sub_product,
            service_type,
            media,
            primary_address,
            primary_city,
            sec_address,
            sec_city,
        ]
    )

    for col in range(1, 12):
        cell = ws.cell(row_idx, col)
        cell.font = FONT_INVENTORY_DATA
        cell.border = BORDER_BOX_GRAY
        cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.cell(row_idx, 2).number_format = "0"
    return row_idx
