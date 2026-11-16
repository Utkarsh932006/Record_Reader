"""Haier Uptime Report Processor & Correlation Engine.

Reads:
1. NOC ISP event log: 'haier isp <month>.xlsx'
2. Firewall event log: 'haier firewall <month>.xlsx'
3. Master Inventory / Mapping

Correlates ISP and Firewall events, identifies Power Issues vs ISP Link Outages,
computes circuit-level SLA & Uptime %, and generates the formatted Excel report.
"""

from __future__ import annotations

import argparse
import re
from calendar import monthrange
from datetime import datetime, timedelta
from glob import glob
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

from record_reader.builder import (
    add_circuit_summary_row,
    add_inventory_row,
    add_power_issue_entry,
    add_sr_incident_row,
    create_uptime_report_workbook,
    finalize_power_issue_sheet,
    finalize_uptime_sheet,
)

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


def find_inventory_file(docs_dir: Path) -> Path | None:
    """Finds reference uptime report or master mapping containing circuit inventory."""
    # First look for a reference uptime report with an Inventory sheet
    for p in docs_dir.glob("*.xlsx"):
        name = p.name.lower()
        if "uptime" in name and not any(x in name for x in ["generated", "template", "lock"]):
            return p
    # Fallback to master mapping
    master_map = docs_dir / "Site_ISP_Master_Mapping.xlsx"
    if master_map.exists():
        return master_map
    return None


def find_matching_file(docs_dir: Path, pattern: str) -> Path | None:
    matches = sorted(glob(str(docs_dir / pattern)))
    return Path(matches[0]) if matches else None


def load_inventory_template(ref_path: Path) -> list[dict[str, Any]]:
    """Loads circuit inventory from reference file or master mapping."""
    if not ref_path.exists():
        return []
    wb = openpyxl.load_workbook(ref_path, data_only=True)
    if "Inventory" not in wb.sheetnames:
        return []
    ws = wb["Inventory"]
    inventory: list[dict[str, Any]] = []
    for r in range(2, ws.max_row + 1):
        lsi = ws.cell(r, 2).value
        if lsi:
            inventory.append({
                "Customer_Name": ws.cell(r, 1).value or "HAIER APPLIANCES INDIA PRIVATE LIMITED",
                "LSI": int(lsi) if isinstance(lsi, (int, float)) else str(lsi).strip(),
                "BW": ws.cell(r, 3).value or "",
                "Product": ws.cell(r, 4).value or "",
                "Sub_product": ws.cell(r, 5).value or "",
                "Service_Type": ws.cell(r, 6).value or "",
                "media": ws.cell(r, 7).value or "",
                "primary_address": ws.cell(r, 8).value or "",
                "primary_city": ws.cell(r, 9).value or "",
                "sec_address": ws.cell(r, 10).value,
                "sec_city": ws.cell(r, 11).value,
            })
    return inventory


def process_report(
    isp_file: Path,
    firewall_file: Path,
    output_file: Path,
    reference_file: Path | None = None,
) -> Path:
    """Executes the full correlation pipeline and generates the report."""
    print(f"Loading ISP NOC event log from: {isp_file.name}")
    df_isp = pd.read_excel(isp_file)
    df_isp["Time"] = pd.to_datetime(df_isp["Time"])
    df_isp["Recovery time"] = pd.to_datetime(df_isp["Recovery time"])
    df_isp["Duration_sec"] = df_isp["Duration"].apply(parse_duration_to_seconds)

    isp_parsed = df_isp["Host"].apply(parse_isp_host).tolist()
    df_isp["CKT_ID"] = [p["ckt_id"] for p in isp_parsed]
    df_isp["Norm_City"] = [p["norm_city"] for p in isp_parsed]
    df_isp["ISP_Name"] = [p["isp"] for p in isp_parsed]

    print(f"Loading Firewall event log from: {firewall_file.name}")
    df_fw = pd.read_excel(firewall_file)
    df_fw["Time"] = pd.to_datetime(df_fw["Time"])
    df_fw["Recovery time"] = pd.to_datetime(df_fw["Recovery time"])
    df_fw["Duration_sec"] = df_fw["Duration"].apply(parse_duration_to_seconds)

    fw_parsed = df_fw["Host"].apply(parse_fw_host).tolist()
    df_fw["Norm_City"] = [p["norm_city"] for p in fw_parsed]

    # Determine report month bounds (e.g. October 2026 -> 31 days)
    sample_dt = df_isp["Time"].dropna().iloc[0]
    days_in_month = monthrange(sample_dt.year, sample_dt.month)[1]
    total_month_seconds = days_in_month * 86400
    print(f"Report Period: {sample_dt.strftime('%B %Y')} ({days_in_month} days = {total_month_seconds:,} seconds)")

    # Load master inventory
    inventory = []
    if reference_file and reference_file.exists():
        inventory = load_inventory_template(reference_file)
    if not inventory:
        # Fallback to unique CKT IDs in ISP events
        unique_ckts = sorted(set(filter(None, df_isp["CKT_ID"])))
        inventory = [{
            "Customer_Name": "HAIER APPLIANCES INDIA PRIVATE LIMITED",
            "LSI": int(c) if c.isdigit() else c,
            "BW": "10 Mbps",
            "Product": "Internet",
            "Sub_product": "Enterprise ILL",
            "Service_Type": "Fully Managed",
            "media": "FTTH",
            "primary_address": "",
            "primary_city": "",
            "sec_address": None,
            "sec_city": None,
        } for c in unique_ckts]

    print(f"Master circuits tracked in report: {len(inventory)}")

    # Initialize workbook
    wb = create_uptime_report_workbook()
    ws_uptime = wb["Uptime & Sr details"]
    ws_power = wb["Power Issue"]
    ws_inv = wb["Inventory"]

    # Filter for Airtel events (primary SLA focus for Haier Airtel Uptime Report)
    df_isp_airtel = df_isp[df_isp["Host"].str.contains("Airtel", case=False, na=False)].copy()

    # Correlation & ticket generation
    power_issues_by_lsi: dict[str, dict[str, Any]] = {}
    sr_counter = 41350000

    for item in inventory:
        lsi_str = str(item["LSI"]).strip()
        cust_name = item["Customer_Name"]

        # Find ISP outages matching this circuit
        circuit_events = df_isp_airtel[df_isp_airtel["CKT_ID"] == lsi_str].sort_values("Time")

        bharti_total_seconds = 0
        incident_rows_data: list[dict[str, Any]] = []

        for _, ev in circuit_events.iterrows():
            t_start = ev["Time"]
            t_end = ev["Recovery time"]
            norm_city = ev["Norm_City"]
            ev_sec = ev["Duration_sec"]

            # Check overlap with Firewall events at the same normalized city
            overlapping_fw = df_fw[
                (df_fw["Norm_City"] == norm_city)
                & (df_fw["Time"] <= t_end)
                & (df_fw["Recovery time"] >= t_start)
            ]

            # Also check if event is overnight shutdown (e.g. branch powered off after 18:30)
            is_overnight = (t_start.hour >= 18 or t_start.hour < 9) and ev_sec > 3600

            sr_counter += 1
            sr_num = sr_counter

            if not overlapping_fw.empty or is_overnight:
                # Customer Power Issue
                attr_to = "Customer"
                comment = "Power issue resolved at customer end"
                sr_dur = timedelta(0)

                # Record power issue statistics
                loc_name = item["primary_city"] or ev["Norm_City"]
                if lsi_str not in power_issues_by_lsi:
                    power_issues_by_lsi[lsi_str] = {
                        "LSI": item["LSI"],
                        "Location": loc_name,
                        "Count": 0,
                        "Reason": "Customer end Power Issue",
                    }
                power_issues_by_lsi[lsi_str]["Count"] += 1
            else:
                # ISP link failure / fiber cut
                attr_to = "Bharti"
                comment = "FTTH fiber cut"
                sr_dur = timedelta(seconds=ev_sec)
                bharti_total_seconds += ev_sec

            incident_rows_data.append({
                "customer_name": cust_name,
                "sr_number": sr_num,
                "sr_creation": t_start,
                "resolved_time": t_end,
                "sr_status": "Closed",
                "duration": sr_dur,
                "case_type": "Proactive",
                "sla_status": "Within SLA" if ev_sec < 14400 else None,
                "attribution": "Attributable",
                "si_number": item["LSI"],
                "attributed_to": attr_to,
                "comments": comment,
            })

        # Calculate Uptime %
        uptime_ratio = max(0.0, (total_month_seconds - bharti_total_seconds) / total_month_seconds)
        bharti_duration_delta = timedelta(seconds=bharti_total_seconds)

        # 1. Add circuit master summary row
        add_circuit_summary_row(
            ws_uptime,
            customer_name=cust_name,
            si_number=item["LSI"],
            uptime_ratio=uptime_ratio,
            bharti_duration=bharti_duration_delta,
        )

        # 2. Add incident rows directly beneath circuit summary row
        for inc in incident_rows_data:
            add_sr_incident_row(
                ws_uptime,
                customer_name=inc["customer_name"],
                sr_number=inc["sr_number"],
                sr_creation=inc["sr_creation"],
                resolved_time=inc["resolved_time"],
                sr_status=inc["sr_status"],
                duration=inc["duration"],
                case_type=inc["case_type"],
                sla_status=inc["sla_status"],
                attribution=inc["attribution"],
                si_number=inc["si_number"],
                attributed_to=inc["attributed_to"],
                comments=inc["comments"],
            )

        # 3. Add to Inventory sheet
        add_inventory_row(
            ws_inv,
            customer_name=cust_name,
            lsi=item["LSI"],
            bw=item["BW"],
            product=item["Product"],
            sub_product=item["Sub_product"],
            service_type=item["Service_Type"],
            media=item["media"],
            primary_address=item["primary_address"],
            primary_city=item["primary_city"],
            sec_address=item["sec_address"],
            sec_city=item["sec_city"],
        )

    finalize_uptime_sheet(ws_uptime)

    # 4. Populate Power Issue sheet
    sorted_power_issues = sorted(
        power_issues_by_lsi.values(),
        key=lambda x: x["Count"],
        reverse=True,
    )
    for p_issue in sorted_power_issues:
        add_power_issue_entry(
            ws_power,
            lsi=p_issue["LSI"],
            location=p_issue["Location"],
            sr_count=p_issue["Count"],
            outage_reason=p_issue["Reason"],
        )
    finalize_power_issue_sheet(ws_power)

    # Save final report
    output_file.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_file)
    print(f"Successfully generated Uptime Report at: {output_file}")
    return output_file
