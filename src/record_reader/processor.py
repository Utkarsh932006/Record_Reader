"""Haier Uptime Report Processor & Correlation Engine.

Reads:
1. NOC ISP event log: 'haier isp <month>.xlsx'
2. Firewall event log: 'haier firewall <month>.xlsx'
3. Master Inventory / Mapping

Correlates ISP and Firewall events, identifies Power Issues vs ISP Link Outages,
computes circuit-level SLA & Uptime %, and generates the formatted Excel report.
"""

from __future__ import annotations

import re
from calendar import month_abbr, month_name, monthrange
from collections import Counter
from datetime import timedelta
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

from record_reader.builder import (
    DETAIL_SHEET,
    SUMMARY_SHEET,
    add_circuit_row,
    add_location_summary_formulas,
    create_uptime_report_workbook,
)
from record_reader.circuit_mapping import CIRCUITS

# Known city / site name normalization to align NOC and Firewall hostnames
CITY_ALIASES: dict[str, str] = {
    "BHUBNESWAR": "BHUBNAESHWAR",
    "BHUBANESHWAR": "BHUBNAESHWAR",
    "DEHARADUN": "DEHRADUN",
    "GHAIZABAD": "GHAZIABAD",
    "GHAIIZABAD": "GHAZIABAD",
    "GURGAON": "GURUGRAM",
    "BANGALORE": "BANGLORE",
    "COIMBATATORE": "COIMBATORE",
    "AHEMDABAD": "AHMEDABAD",
    "PUNECDC": "PUNE_CDC",
    "CHANDIGARH": "ZIRAKPUR_CHANDIGHAR",
    "ZIRAKPUR": "ZIRAKPUR_CHANDIGHAR",
}
MONTH_TO_NUMBER = {
    name.casefold(): month
    for month in range(1, 13)
    for name in (month_name[month], month_abbr[month])
}
MONTH_TO_MINUTES = {
    name.casefold(): monthrange(2023, month)[1] * 24 * 60
    for month in range(1, 13)
    for name in (month_name[month], month_abbr[month])
}


def normalize_city(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]", "", str(name)).upper()
    for alias_k, canonical in CITY_ALIASES.items():
        k_clean = re.sub(r"[^A-Za-z0-9]", "", alias_k).upper()
        if k_clean == cleaned or k_clean in cleaned:
            return canonical
    return cleaned


def parse_duration_to_seconds(val: Any) -> int:
    """Parses duration string like '1d 12h 23m' or timedelta to total seconds."""
    if pd.isna(val) or val is None:
        return 0
    if isinstance(val, timedelta):
        return int(val.total_seconds())
    s = str(val)
    days = re.search(r"(\d+)\s*d", s)
    hours = re.search(r"(\d+)\s*h", s)
    mins = re.search(r"(\d+)\s*m", s)
    secs = re.search(r"(\d+)\s*s", s)
    total = 0
    if days:
        total += int(days.group(1)) * 86400
    if hours:
        total += int(hours.group(1)) * 3600
    if mins:
        total += int(mins.group(1)) * 60
    if secs:
        total += int(secs.group(1))
    return total


def extract_ckt_id(host: str) -> str:
    m = re.search(r"CK[TD](?:-ID)?-(\d+)", str(host), re.IGNORECASE)
    return m.group(1) if m else ""


def parse_isp_host(host: str) -> dict[str, str]:
    h_str = str(host)
    ckt = extract_ckt_id(h_str)
    parts = h_str.split("-")
    site_type = "BR"
    city = "UNKNOWN"
    isp = "UNKNOWN"
    if len(parts) >= 3:
        site_type = parts[0].strip().upper()
        city = parts[1].strip().upper()
        isp = parts[2].strip()
    norm_city = normalize_city(city)
    return {
        "raw_host": h_str,
        "site_type": site_type,
        "city": city,
        "norm_city": norm_city,
        "isp": isp,
        "ckt_id": ckt,
    }


def parse_fw_host(host: str) -> dict[str, str]:
    h_str = str(host)
    parts = h_str.split("-")
    city = parts[0].strip().upper()
    site_type = "BR"
    if len(parts) > 1 and "WAREHOUSE" in parts[1].upper():
        site_type = "WH"
    norm_city = normalize_city(city)
    return {
        "raw_host": h_str,
        "site_type": site_type,
        "city": city,
        "norm_city": norm_city,
    }


def find_noc_file(docs_dir: Path) -> Path | None:
    """Finds the NOC ISP event log, excluding mapping and generated files."""
    for p in docs_dir.glob("*.xlsx"):
        name = p.name.lower()
        if "isp" in name and not any(x in name for x in ["mapping", "master", "generated", "template", "lock"]):
            return p
    return None


def find_firewall_file(docs_dir: Path) -> Path | None:
    """Finds the Firewall event log, excluding generated files."""
    for p in docs_dir.glob("*.xlsx"):
        name = p.name.lower()
        if "firewall" in name and not any(x in name for x in ["generated", "template", "lock"]):
            return p
    return None


def find_report_template(docs_dir: Path) -> Path | None:
    """Finds a workbook containing the new two-sheet report design."""
    for path in sorted(docs_dir.glob("*.xlsx")):
        try:
            workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except (OSError, ValueError):
            continue
        if {DETAIL_SHEET, SUMMARY_SHEET}.issubset(workbook.sheetnames):
            workbook.close()
            return path
        workbook.close()
    return None


def _report_month_minutes(isp_file: Path, event_times: pd.Series) -> tuple[str, int]:
    """Get report month from the ISP filename and calculate its minutes."""
    match = re.fullmatch(
        r"Haier ISP ([A-Za-z]+)(?:[- ](\d{2,4}))?",
        isp_file.stem,
        flags=re.IGNORECASE,
    )
    if not match:
        raise ValueError(
            f"ISP filename must follow 'Haier ISP month_name.xlsx'; got {isp_file.name!r}."
        )

    month_text, year_text = match.groups()
    month = MONTH_TO_NUMBER.get(month_text.casefold())
    if month is None:
        raise ValueError(f"Unrecognized month {month_text!r} in ISP filename {isp_file.name!r}.")

    valid_times = event_times.dropna()
    if valid_times.empty:
        raise ValueError(f"No valid event timestamps were found in {isp_file}.")

    if year_text:
        year = int(year_text)
        if len(year_text) == 2:
            year += 2000 if year < 70 else 1900
    else:
        matching_month_years = valid_times[valid_times.dt.month == month].dt.year.tolist()
        year_counts = Counter(matching_month_years or valid_times.dt.year.tolist())
        year = year_counts.most_common(1)[0][0]

    month_minutes = MONTH_TO_MINUTES[month_text.casefold()]
    if month == 2 and monthrange(year, month)[1] == 29:
        month_minutes += 24 * 60
    return month_name[month], month_minutes


def load_circuit_registry() -> list[dict[str, Any]]:
    """Load the embedded location, ISP, and circuit-ID registry."""
    return [
        {
            "location": location,
            "isp_name": isp_name,
            "circuit_id": circuit_id,
            "si_number": circuit_id,
        }
        for location, isp_name, circuit_id in CIRCUITS
    ]


def _format_duration(seconds: int) -> str:
    hours, remainder = divmod(max(seconds, 0), 3600)
    minutes = remainder // 60
    return f"{hours}h {minutes:02d}m"


def _circuit_outage_summary(
        events: pd.DataFrame,
        firewall_events: pd.DataFrame,
) -> tuple[int, str | None, str | None]:
    total_seconds = 0
    attributions: set[str] = set()
    has_ongoing_outage = False

    for _, event in events.iterrows():
        duration = int(event["Duration_sec"])
        total_seconds += duration
        start = event["Time"]
        end = event["Recovery time"]
        if pd.isna(end):
            end = start + timedelta(seconds=duration)
            has_ongoing_outage = True

        same_city = firewall_events[firewall_events["Norm_City"] == event["Norm_City"]]
        overlaps_firewall = (
                (same_city["Time"] <= end) & (same_city["Recovery time"] >= start)
        ).any()
        overnight = (
                not pd.isna(start)
                and (start.hour >= 18 or start.hour < 9)
                and duration > 3600
        )
        attributions.add("Customer" if overlaps_firewall or overnight else "Bharti")

    if not len(events):
        return 0, None, None

    labels = [name for name in ("Bharti", "Customer") if name in attributions]
    attribution = ", ".join(labels) or None
    comments: list[str] = []
    if "Bharti" in attributions:
        comments.append("FTTH fiber cut")
    if "Customer" in attributions:
        comments.append("Power issue resolved at customer end")
    outage_count = len(events)
    outage_label = "outage" if outage_count == 1 else "outages"
    if has_ongoing_outage:
        ongoing_label = "ongoing outage" if outage_count == 1 else "ongoing outages"
        outage_text = f"Unavailable by ICMP ping ({outage_count} {ongoing_label})"
    else:
        outage_text = f"Unavailable by ICMP ping ({outage_count} {outage_label})"
    comments.append(outage_text)
    return total_seconds, attribution, "; ".join(comments)


def process_report(
        isp_file: Path,
        firewall_file: Path,
        output_file: Path,
        template_file: Path | None = None,
) -> Path:
    """Executes the full correlation pipeline and generates the report."""
    print(f"Loading ISP NOC event log from: {isp_file.name}")
    df_isp = pd.read_excel(isp_file)
    df_isp["Time"] = pd.to_datetime(df_isp["Time"], errors="coerce")
    df_isp["Recovery time"] = pd.to_datetime(df_isp["Recovery time"], errors="coerce")
    df_isp["Duration_sec"] = df_isp["Duration"].apply(parse_duration_to_seconds)

    isp_parsed = df_isp["Host"].apply(parse_isp_host).tolist()
    df_isp["CKT_ID"] = [p["ckt_id"] for p in isp_parsed]
    df_isp["Norm_City"] = [p["norm_city"] for p in isp_parsed]
    df_isp["ISP_Name"] = [p["isp"] for p in isp_parsed]

    print(f"Loading Firewall event log from: {firewall_file.name}")
    df_fw = pd.read_excel(firewall_file)
    df_fw["Time"] = pd.to_datetime(df_fw["Time"], errors="coerce")
    df_fw["Recovery time"] = pd.to_datetime(df_fw["Recovery time"], errors="coerce")
    df_fw["Duration_sec"] = df_fw["Duration"].apply(parse_duration_to_seconds)

    fw_parsed = df_fw["Host"].apply(parse_fw_host).tolist()
    df_fw["Norm_City"] = [p["norm_city"] for p in fw_parsed]

    report_month, month_minutes = _report_month_minutes(isp_file, df_isp["Time"])
    days_in_month = month_minutes // (24 * 60)
    print(
        f"Report Period: {report_month} "
        f"({days_in_month} days = {month_minutes:,} minutes)"
    )

    registry = load_circuit_registry()
    if not registry:
        raise ValueError("No reportable circuits were found in the template or ISP event log.")
    print(f"Circuits tracked in report: {len(registry)}")

    wb = create_uptime_report_workbook(template_file)
    ws_detail = wb[DETAIL_SHEET]
    ws_summary = wb[SUMMARY_SHEET]

    for row_number, circuit in enumerate(registry, start=2):
        circuit_events = df_isp[df_isp["CKT_ID"] == circuit["circuit_id"]]
        total_seconds, attributed_to, comments = _circuit_outage_summary(
            circuit_events, df_fw
        )
        duration_hours = total_seconds / 3600
        add_circuit_row(
            ws_detail,
            row_number,
            location=circuit["location"],
            isp_name=circuit["isp_name"],
            si_number=circuit["si_number"],
            duration_text=_format_duration(total_seconds),
            duration_hours=duration_hours,
            month_minutes=month_minutes,
            attributed_to=attributed_to,
            comments=comments,
        )

    distinct_locations = len({circuit["location"] for circuit in registry})
    add_location_summary_formulas(ws_summary, distinct_locations, len(registry))

    output_file.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_file)
    print(f"Successfully generated Uptime Report at: {output_file}")
    return output_file
