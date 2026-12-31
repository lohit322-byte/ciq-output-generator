"""Generate CIQ workbooks from a site list and the provided master files."""

from __future__ import annotations

import csv
import json
import os
import queue
import re
import sys
import threading
from pathlib import Path

# PyInstaller bundles Tcl/Tk resources under the extraction directory. Point
# Tcl at those bundled scripts before importing tkinter so the app can start
# without a separate Python installation.
if getattr(sys, "frozen", False):
    _bundle_root = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
    os.environ.setdefault("TCL_LIBRARY", str(_bundle_root / "tcl-runtime" / "tcl8.6"))
    os.environ.setdefault("TK_LIBRARY", str(_bundle_root / "tcl-runtime" / "tk8.6"))

from collections import defaultdict
from datetime import datetime
from typing import Any

from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import PatternFill
from copy import copy
from python_calamine import CalamineWorkbook


HAR_SHEETS = {
    "site": "Site Details",
    "lncel": "4G cell",
    "nrcel": "5G cell",
    "2g": "2G Data",
}

# Each target field is populated from the first matching source heading.
ALIASES: dict[str, tuple[str, ...]] = {
    "site_code": ("site_code", "Site ID"),
    "nss_id": ("NSS/SAP - ID", "NSS_ID", "NSS ID"),
    "circle_name": ("circle_name",),
    "project": ("project", "Project", "Project Name", "PROJECT_NAME"),
    "srbts_id": ("MRBTS ID", "srbts_id"),
    "mrbts_id_to_merge": ("mrbts_id_to_merge",),
    "enodebid": ("LNBTS ID", "enodebid"),
    "gnodebid": ("NRBTS ID", "gnodebid"),
    "srbts_name": ("MRBTS Name", "srbts_name"),
    "lcrid_update": ("LCR Update require (Y/N)", "lcrid_update"),
    "release": ("SW Version", "release"),
    "cabinet": ("Cabinet Name", "cabinet"),
    "srbts_sync": ("BTS - Sync", "srbts_sync"),
    "endc_enabled": ("With - ENDC(Y/N)", "endc_enabled"),
    "netact_ip": ("Netact IP Address (V4/V6)", "netact_ip"),
    "srbts_ntp_1": ("NTP 1 Server IP(V4/V6)", "srbts_ntp_1"),
    "srbts_ntp_2": ("NTP 2 Server IP(V4)", "srbts_ntp_2"),
    "lnbts_name": ("LNBTS Name", "lnbts_name"),
    "nrbts_name": ("NRBTS Name", "nrbts_name"),
    "lnbts_tce_ip": ("TCEIP Address (V4/V6)", "lnbts_tce_ip"),
    "lnbts_tceip": ("TCEIP Address (V4/V6)",),
    "srbts_vlan_id_oam": ("CODE_IP_SERVICE_PLANNING_4G_OAM_VLAN_IPV4", "CODE_IP_SERVICE_PLANNING_2G_OAM_VLAN_IPV4"),
    "srbts_ip_sbts_oam_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_OAM_IP_IPV4", "CODE_IP_SERVICE_PLANNING_2G_OAM_IP_IPV4"),
    "srbts_ip_gw_sbts_oam_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_OAM_GW_IPV4", "CODE_IP_SERVICE_PLANNING_2G_OAM_GW_IPV4"),
    "srbts_mask_sbts_oam_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_OAM_SUBNET_IPV4", "CODE_IP_SERVICE_PLANNING_2G_OAM_SUBNET_IPV4"),
    "srbts_ip_sbts_oam_ipv6": (
        "CODE_IP_SERVICE_PLANNING_4G_OAM_IP_IPV6",
        "CODE_IP_SERVICE_PLANNING_5G_OAM_IP_IPV6",
    ),
    "srbts_ip_gw_sbts_oam_ipv6": (
        "CODE_IP_SERVICE_PLANNING_4G_OAM_GW_IPV6",
        "CODE_IP_SERVICE_PLANNING_5G_OAM_GW_IPV6",
    ),
    "srbts_mask_sbts_oam_ipv6": ("CODE_IP_SERVICE_PLANNING_5G_OAM_SUBNET_IPV6",),
    "srbts_vlan_id_2g": ("CODE_IP_SERVICE_PLANNING_2G_BTS_VLAN_IPV4", "CODE_IP_SERVICE_PLANNING_2G_BTS_VLAN_IPV4"),
    "srbts_ip_sbts_2g": ("CODE_IP_SERVICE_PLANNING_2G_BTS_IP_IPV4", "CODE_IP_SERVICE_PLANNING_2G_BTS_IP_IPV6"),
    "srbts_ip_gw_sbts_2g": ("CODE_IP_SERVICE_PLANNING_2G_BTS_GW_IPV4", "CODE_IP_SERVICE_PLANNING_2G_BTS_GW_IPV6"),
    "srbts_mask_sbts_2g": ("CODE_IP_SERVICE_PLANNING_2G_BTS_SUBNET_IPV4", "CODE_IP_SERVICE_PLANNING_2G_BTS_SUBNET_IPV6"),
    "lnbts_vlan_id_4g_c": ("CODE_IP_SERVICE_PLANNING_4G_S1C_VLAN_IPV4",),
    "lnbts_ip_sbts_4g_c_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_S1C_IP_IPV4",),
    "lnbts_ip_gw_sbts_4g_c_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_S1C_GW_IPV4",),
    "lnbts_mask_sbts_4g_c_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_S1C_SUBNET_IPV4",),
    "lnbts_ip_sbts_4g_c_ipv6": ("CODE_IP_SERVICE_PLANNING_4G_S1C_IP_IPV6",),
    "lnbts_ip_gw_sbts_4g_c_ipv6": ("CODE_IP_SERVICE_PLANNING_4G_S1C_GW_IPV6",),
    "lnbts_mask_sbts_4g_c_ipv6": ("CODE_IP_SERVICE_PLANNING_4G_S1C_SUBNET_IPV6",),
    "lnbts_vlan_id_4g_u": ("CODE_IP_SERVICE_PLANNING_4G_S1U_VLAN_IPV4",),
    "lnbts_ip_sbts_4g_u_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_S1U_IP_IPV4",),
    "lnbts_ip_gw_sbts_4g_u_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_S1U_GW_IPV4",),
    "lnbts_mask_sbts_4g_u_ipv4": ("CODE_IP_SERVICE_PLANNING_4G_S1U_SUBNET_IPV4",),
    "lnbts_ip_sbts_4g_u_ipv6": ("CODE_IP_SERVICE_PLANNING_4G_S1U_IP_IPV6",),
    "lnbts_ip_gw_sbts_4g_u_ipv6": ("CODE_IP_SERVICE_PLANNING_4G_S1U_GW_IPV6",),
    "lnbts_mask_sbts_4g_u_ipv6": ("CODE_IP_SERVICE_PLANNING_4G_S1U_SUBNET_IPV6",),
    "nrbts_vlan_id_5g_ng_c": ("CODE_IP_SERVICE_PLANNING_5G_S1C_VLAN_IPV6",),
    "nrbts_ip_sbts_5g_ng_c": ("CODE_IP_SERVICE_PLANNING_5G_S1C_IP_IPV6",),
    "nrbts_ip_gateway_5g_ng_c": ("CODE_IP_SERVICE_PLANNING_5G_S1C_GW_IPV6",),
    "nrbts_mask_5g_ng_c": ("CODE_IP_SERVICE_PLANNING_5G_S1C_SUBNET_IPV6",),
    "nrbts_vlan_id_5g_ng_u": ("CODE_IP_SERVICE_PLANNING_5G_S1U_VLAN_IPV6",),
    "nrbts_ip_sbts_5g_ng_u": ("CODE_IP_SERVICE_PLANNING_5G_S1U_IP_IPV6",),
    "nrbts_ip_gateway_5g_ng_u": ("CODE_IP_SERVICE_PLANNING_5G_S1U_GW_IPV6",),
    "nrbts_mask_5g_ng_u": ("CODE_IP_SERVICE_PLANNING_5G_S1U_SUBNET_IPV6",),
    "lncel_sector": ("Sector ID",),
    "lncel_mcc": ("MCC",),
    "lncel_mnc": ("MNC",),
    "lncel_system": ("Band",),
    "lncel_frequency": ("Frequency",),
    "lncel_lcrid": ("LCR ID",),
    "lncel_operator": ("Operator",),
    "lncel_tac": ("TAC",),
    "lncel_bandwidth": ("Bandwidth",),
    "lncel_rootseqindex": ("RSI",),
    "lncel_phycellid": ("PCI",),
    "lncel_name": ("Cell Name",),
    "lncel_pmax": ("Cell Power",),
    "nbiotmode": ("NB-IOT Mode", "NB IoT Mode"),
    "lnrelg_ci": ("LNADJG_CELL_ID", "lnrelg_ci"),
    "lnrelg_lac": ("LNADJG_LAC", "lnrelg_lac"),
    "nrcel_sector": ("Sector ID",),
    "nrcel_mcc": ("MCC",),
    "nrcel_mnc": ("MNC",),
    "nrcel_system": ("Band",),
    "nrcel_frequency": ("NR Frequency",),
    "nrcel_lcrid": ("LCR ID",),
    "nrcel_operator": ("Operator",),
    "nrcel_tac": ("TAC",),
    "nrcel_bandwidth": ("Bandwidth",),
    "nrcel_rootseqindex": ("RSI",),
    "nrcel_phycellid": ("PCI",),
    "nrcel_name": ("Cell Name",),
    "nrcel_pmax": ("Cell Power",),
    "nrcel_gscnorsspbcharfcn": ("GSCN", "GSCN or SSB Frequency"),
    "nrcel_grpid": ("Group ID",),
    "nrcel_rssetid": ("SET ID",),
    "srbts_bsc_id": ("BSC ID",),
    "srbts_bcf_id": ("BCF ID",),
    "srbts_ip_omusig": ("Omu Sig IP",),
    "srbts_number_of_trx_900": ("All Trx - 900 Band",),
    "srbts_pertrxpower_900": ("All Trx Power - 900 Band",),
    "srbts_number_of_trx_1800": ("All Trx - 1800 Band",),
    "srbts_pertrxpower_1800": ("All Trx Power - 1800 Band",),
    "lnadjg_bcch": ("LNADJG_BCCH",),
    "lnadjg_cell_id": ("LNADJG_CELL_ID",),
    "lnadjg_ncc": ("LNADJG_NCC",),
    "lnadjg_bcc": ("LNADJG_BCC",),
    "lnadjg_lac": ("LNADJG_LAC",),
    "lnadjg_rac": ("LNADJG_RAC",),
    "lnadjg_mcc": ("LNADJG_MCC",),
    "lnadjg_mnc": ("LNADJG_MNC",),
}

E2E_FLAG_BY_TARGET = {
    "srbts_vlan_id_2g": "2gipv4",
    "srbts_ip_sbts_2g": "2gipv4",
    "srbts_ip_gw_sbts_2g": "2gipv4",
    "srbts_mask_sbts_2g": "2gipv4",
    "lnbts_vlan_id_4g_c": "4gipv4",
    "lnbts_ip_sbts_4g_c_ipv4": "4gipv4",
    "lnbts_ip_gw_sbts_4g_c_ipv4": "4gipv4",
    "lnbts_mask_sbts_4g_c_ipv4": "4gipv4",
    "lnbts_vlan_id_4g_u": "4gipv4",
    "lnbts_ip_sbts_4g_u_ipv4": "4gipv4",
    "lnbts_ip_gw_sbts_4g_u_ipv4": "4gipv4",
    "lnbts_mask_sbts_4g_u_ipv4": "4gipv4",
    "lnbts_ip_sbts_4g_c_ipv6": "4gipv6",
    "lnbts_ip_gw_sbts_4g_c_ipv6": "4gipv6",
    "lnbts_mask_sbts_4g_c_ipv6": "4gipv6",
    "lnbts_ip_sbts_4g_u_ipv6": "4gipv6",
    "lnbts_ip_gw_sbts_4g_u_ipv6": "4gipv6",
    "lnbts_mask_sbts_4g_u_ipv6": "4gipv6",
    "nrbts_vlan_id_5g_ng_c": "5g",
    "nrbts_ip_sbts_5g_ng_c": "5g",
    "nrbts_ip_gateway_5g_ng_c": "5g",
    "nrbts_mask_5g_ng_c": "5g",
    "nrbts_vlan_id_5g_ng_u": "5g",
    "nrbts_ip_sbts_5g_ng_u": "5g",
    "nrbts_ip_gateway_5g_ng_u": "5g",
    "nrbts_mask_5g_ng_u": "5g",
    "srbts_ip_sbts_oam_ipv4": "mplaneipv4",
    "srbts_ip_gw_sbts_oam_ipv4": "mplaneipv4",
    "srbts_mask_sbts_oam_ipv4": "mplaneipv4",
    "srbts_ip_sbts_oam_ipv6": "mplaneipv6",
    "srbts_ip_gw_sbts_oam_ipv6": "mplaneipv6",
    "srbts_mask_sbts_oam_ipv6": "mplaneipv6",
}

def e2e_enabled(target: str, csv_row: dict[str, str]) -> bool:
    normalized_target = norm(target)
    if normalized_target == norm("srbts_vlan_id_oam"):
        return any(csv_row.get(flag, "").strip().upper() == "Y" for flag in ("mplaneipv4", "mplaneipv6"))
    if normalized_target in {norm("lnbts_vlan_id_4g_c"), norm("lnbts_vlan_id_4g_u")}:
        return any(csv_row.get(flag, "").strip().upper() == "Y" for flag in ("4gipv4", "4gipv6"))
    flag = next((value for key, value in E2E_FLAG_BY_TARGET.items() if norm(key) == normalized_target), None)
    if flag in {"2gipv4", "4gipv4", "4gipv6"}:
        return csv_row.get(flag, "").strip().upper() == "Y"
    return flag is None or csv_row.get(flag, "").strip().upper() == "Y"


E2E_PREFERRED_TARGETS = {
    "srbts_vlan_id_oam", "srbts_ip_sbts_oam_ipv4", "srbts_ip_gw_sbts_oam_ipv4", "srbts_mask_sbts_oam_ipv4",
    "srbts_vlan_id_2g", "srbts_ip_sbts_2g", "srbts_ip_gw_sbts_2g", "srbts_mask_sbts_2g",
    "lnbts_vlan_id_4g_c", "lnbts_vlan_id_4g_u",
}

MASK_PREFIX_TARGETS = {
    "srbts_mask_sbts_oam_ipv4",
    "srbts_mask_sbts_2g",
    "lnbts_mask_sbts_4g_c_ipv4",
    "lnbts_mask_sbts_4g_u_ipv4",
}


def subnet_prefix(value: Any) -> Any:
    if value in (None, ""):
        return value
    text = str(value).strip()
    if "/" in text:
        suffix = text.rsplit("/", 1)[1].strip()
        return int(suffix) if suffix.isdigit() else suffix
    return value


def norm(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def clean(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        if value in {"#N/A", "#VALUE!", "#REF!", "#DIV/0!"}:
            return None
        return ILLEGAL_CHARACTERS_RE.sub("", value)
    return value


def id_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_csv(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as file:
        sample = file.read(4096)
        file.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(file, dialect=dialect))
        if not rows:
            raise ValueError("CSV file mein header row nahi mila.")
        first_cell = norm(rows[0][0]) if rows[0] else ""
        normalized_first_row = {norm(value) for value in rows[0]}
        has_header = first_cell in {"sitecode", "siteid", "sitename"} or bool(
            normalized_first_row.intersection({"circlename", "project", "2g", "4g", "5g", "mplaneipv6"})
        )
        header_row = rows[0] if has_header else []
        data_rows = rows[1:] if has_header else rows
        output = []
        for values in data_rows:
            if not values:
                continue
            row = {norm(header): (values[index] or "").strip()
                   for index, header in enumerate(header_row)
                   if header and index < len(values)}
            # Site codes are always read from Column A, even if its header differs.
            row["sitecode"] = (values[0] or "").strip()
            row["2g"] = "Y" if any(row.get(key, "").strip().upper() == "Y" for key in ("2gipv4", "2gipv6", "2g")) else "N"
            row["4g"] = "Y" if any(row.get(key, "").strip().upper() == "Y" for key in ("4gipv4", "4gipv6", "4g")) else "N"
            if row["sitecode"]:
                output.append(row)
        if not output:
            raise ValueError("CSV mein koi site_code data row nahi mila.")
        return output


def output_circle_prefix(rows: list[dict[str, str]]) -> str:
    circles = sorted({row.get("circlename", "").strip() for row in rows if row.get("circlename", "").strip()})
    raw = circles[0] if len(circles) == 1 else "MULTI_CIRCLE" if circles else "CIQ"
    return re.sub(r"[^A-Za-z0-9_-]+", "_", raw).strip("_-") or "CIQ"


def sheet_rows(ws) -> tuple[list[str], list[dict[str, Any]]]:
    headers = [str(cell.value or "").strip() for cell in ws[1]]
    records: list[dict[str, Any]] = []
    for values in ws.iter_rows(min_row=2, values_only=True):
        record = {norm(header): clean(value) for header, value in zip(headers, values) if header}
        if any(value not in (None, "") for value in record.values()):
            records.append(record)
    return headers, records


def read_xlsb_site_rows(path: Path, site_nss_by_code: dict[str, str], progress=None) -> dict[str, dict[str, Any]]:
    """Collect E2E rows by NSS_ID, using SITE_ID only to resolve a blank HAR NSS ID."""
    site_codes = set(site_nss_by_code)
    stat = path.stat()
    selection = ",".join(f"{code}:{site_nss_by_code[code]}" for code in sorted(site_codes))
    cache_key = f"calamine-v1|{path.resolve()}|{stat.st_size}|{stat.st_mtime_ns}|{selection}"
    app_folder = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    cache_path = app_folder / ".ciq_e2e_cache.json"
    try:
        cached = json.loads(cache_path.read_text(encoding="utf-8"))
        if cached.get("key") == cache_key and isinstance(cached.get("data"), dict):
            if progress:
                progress("Using cached E2E data for the selected sites...")
            return cached["data"]
    except (OSError, ValueError, AttributeError):
        pass

    result: dict[str, dict[str, Any]] = defaultdict(dict)
    codes_by_nss: dict[str, set[str]] = defaultdict(set)
    for code, nss_id in site_nss_by_code.items():
        if nss_id:
            codes_by_nss[nss_id].add(code)
    if progress:
        progress("Fast-loading E2E ATOM Report_Overall...")
    workbook = CalamineWorkbook.from_path(str(path))
    sheet = workbook.get_sheet_by_name("ATOM Report_Overall")
    rows = sheet.to_python(skip_empty_area=False)
    header_index = next(
        (
            index
            for index, row in enumerate(rows[:12])
            if {norm(value) for value in row}.intersection({"siteid", "sitecode"})
            and {norm(value) for value in row}.intersection({"nssid", "nsssapid"})
        ),
        None,
    )
    if header_index is None:
        raise ValueError("E2E Summary ke ATOM Report_Overall sheet mein SITE_ID aur NSS_ID headers nahi mile.")
    headers = [norm(value) for value in rows[header_index]]
    site_column = next(index for index, name in enumerate(headers) if name in {"siteid", "sitecode"})
    nss_column = next(index for index, name in enumerate(headers) if name in {"nssid", "nsssapid"})
    data_rows = rows[header_index + 1 :]
    total_rows = len(data_rows)
    if progress:
        progress(f"E2E loaded; checking NSS_ID in {total_rows:,} rows...")
    for row_number, row in enumerate(data_rows, start=1):
        row_site = norm(row[site_column]) if site_column < len(row) else ""
        row_nss = norm(row[nss_column]) if nss_column < len(row) else ""
        matched_codes = set(codes_by_nss.get(row_nss, ())) if row_nss else set()
        # Resolve blank HAR NSS IDs from E2E SITE_ID, then associate the NSS_ID row.
        if row_site in site_codes and not site_nss_by_code[row_site]:
            matched_codes.add(row_site)
            if row_nss:
                site_nss_by_code[row_site] = row_nss
                codes_by_nss[row_nss].add(row_site)
        if matched_codes:
            fields = {header: clean(value) for header, value in zip(headers, row) if header and value not in (None, "")}
            for code in matched_codes:
                for key, value in fields.items():
                    result[code].setdefault(key, value)
        if progress and row_number % 5000 == 0:
            progress(f"E2E NSS_ID search: {row_number:,}/{total_rows:,} rows checked...")

    try:
        cache_path.write_text(json.dumps({"key": cache_key, "data": result}, ensure_ascii=False, default=str), encoding="utf-8")
    except OSError:
        pass
    return result


def get(record: dict[str, Any], target: str) -> Any:
    return get_from_headings(record, ALIASES.get(target, (target,)))


def get_from_headings(record: dict[str, Any], headings: tuple[str, ...]) -> Any:
    for heading in headings:
        value = record.get(norm(heading))
        if value not in (None, ""):
            return value
    return None


def make_output_record(sheet: str, record: dict[str, Any], csv_row: dict[str, str], e2e: dict[str, Any]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for target in ALIASES:
        if target == "mrbts_id_to_merge" and csv_row.get("4grf", "").strip().upper() == "Y":
            value = None
        elif target == "mrbts_id_to_merge":
            lnbts_id = get(record, "enodebid")
            merge_id = record.get(norm("Merging Site-MRBTSID"))
            ids = [id_text(value) for value in (lnbts_id, merge_id) if id_text(value)]
            value = "/".join(ids) if ids else None
        else:
            value = get(record, target)
        if e2e_enabled(target, csv_row) and target in E2E_PREFERRED_TARGETS:
            e2e_value = get_from_headings(e2e, ALIASES.get(target, (target,)))
            if e2e_value is not None:
                value = e2e_value
        if target in MASK_PREFIX_TARGETS and e2e_enabled(target, csv_row):
            e2e_value = get_from_headings(e2e, ALIASES.get(target, (target,)))
            if e2e_value is not None:
                value = e2e_value
            value = subnet_prefix(value)
        if value is None and e2e_enabled(target, csv_row):
            headings = ALIASES.get(target, (target,))
            if target in {"srbts_ip_sbts_oam_ipv6", "srbts_ip_gw_sbts_oam_ipv6", "srbts_mask_sbts_oam_ipv6"} and csv_row.get("5g", "").strip().upper() == "Y":
                headings = tuple(sorted(headings, key=lambda heading: "5g" not in norm(heading)))
            value = get_from_headings(e2e, headings)
        if value is not None:
            result[norm(target)] = value
    for key, value in e2e.items():
        target = norm(key)
        if not e2e_enabled(target, csv_row):
            continue
        result.setdefault(key, value)
    code = csv_row.get("sitecode", "")
    result["sitecode"] = code
    if "circlename" in csv_row:
        result["circlename"] = csv_row["circlename"]
    if csv_row.get("project"):
        result["project"] = csv_row["project"]
    return result


def append_records(ws, records: list[dict[str, Any]], csv_by_code: dict[str, dict[str, str]], e2e_by_code: dict[str, dict[str, Any]]) -> None:
    headers = [norm(cell.value) for cell in ws[1]]
    two_g_fields = {
        "srbtsvlanid2g", "srbtsipsbts2g", "srbtsipgwsbts2g", "srbtsmasksbts2g",
        "srbtsbscid", "srbtsbcfid", "srbtsipomusig", "srbtsnumberoftrx900",
        "srbtspertrxpower900", "srbtsnumberoftrx1800", "srbtspertrxpower1800",
        "lnadjgbcch", "lnadjgcellid", "lnadjgncc", "lnadjgbcc", "lnadjglac",
        "lnadjgrac", "lnadjgmcc", "lnadjgmnc",
    }
    four_g_ip_fields = {
        "lnbtsvlanid4gc", "lnbtsipsbts4gcipv4", "lnbtsipgwsbts4gcipv4", "lnbtsmasksbts4gcipv4",
        "lnbtsipsbts4gcipv6", "lnbtsipgwsbts4gcipv6", "lnbtsmasksbts4gcipv6", "lnbtsvlanid4gu",
        "lnbtsipsbts4guipv4", "lnbtsipgwsbts4guipv4", "lnbtsmasksbts4guipv4", "lnbtsipsbts4guipv6",
        "lnbtsipgwsbts4guipv6", "lnbtsmasksbts4guipv6",
    }
    srbts_4g_oam_ipv4_fields = {"srbtsipsbtsoamipv4", "srbtsipgwsbtsoamipv4", "srbtsmasksbtsoamipv4"}
    # Keep the template's header and styles, and discard its example data rows.
    style_snapshot = [copy(cell._style) for cell in ws[2]] if ws.max_row >= 2 else None
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for record in records:
        code = norm(get(record, "site_code"))
        csv_row = csv_by_code.get(code)
        if not csv_row:
            continue
        e2e = e2e_by_code.get(code, {})
        merged = make_output_record(ws.title, record, csv_row, e2e)
        row_num = ws.max_row + 1
        for col_num, header in enumerate(headers, start=1):
            value = merged.get(header)
            if value is None:
                # Alias-based lookup also allows differently named source sheets.
                target = header
                source_value = record.get(header)
                if source_value is None and e2e_enabled(header, csv_row):
                    source_value = e2e.get(header)
                value = source_value
            if header == "srbtsvlanidoam" and not e2e_enabled("srbts_vlan_id_oam", csv_row):
                value = None
            if ws.title == "srbts" and header == "mrbtsidtomerge" and csv_row.get("4grf", "").strip().upper() == "Y":
                value = None
            mplane_flag = next((flag for target, flag in E2E_FLAG_BY_TARGET.items() if norm(target) == header), None)
            if mplane_flag in {"mplaneipv4", "mplaneipv6"} and csv_row.get(mplane_flag, "").strip().upper() != "Y":
                value = None
            if header in {"lnrelgci", "lnrelglac"} and isinstance(value, str):
                value = value.replace("|", "/")
            if header in {
                "srbtsnumberoftrx900", "srbtspertrxpower900",
                "srbtsnumberoftrx1800", "srbtspertrxpower1800",
                "lnadjgbcch", "lnadjgcellid", "lnadjgncc", "lnadjgbcc",
                "lnadjglac", "lnadjgrac",
            } and isinstance(value, str):
                value = value.replace("|", "/")
            if header in {"lnadjgmcc", "lnadjgmnc"} and isinstance(value, str):
                value = value.split("|", 1)[0].strip()
            if header == "srbtsipomusig" and isinstance(value, str):
                value = value.replace("\"", "").replace("'", "").strip()
            if header in two_g_fields and csv_row.get("2g", "").strip().upper() != "Y":
                value = None
            if header in {"nbiotmode", "lnrelgci", "lnrelglac"} and not any(
                csv_row.get(flag, "").strip().upper() == "Y" for flag in ("2gipv4", "2gipv6")
            ):
                value = None
            if ws.title == "srbts" and header == "srbtsconfiguration":
                value = None
            cell = ws.cell(row=row_num, column=col_num, value=clean(value))
            if style_snapshot and col_num <= len(style_snapshot):
                source_style = style_snapshot[col_num - 1]
                if source_style:
                    cell._style = copy(source_style)
            if ws.title == "site" and col_num == 2:
                cell.fill = PatternFill(fill_type=None)
        # CSV fields always override any same-named master data.
        ws.cell(row=row_num, column=1, value=csv_row.get("sitecode", ""))
        if ws.title == "site":
            ws.cell(row=row_num, column=2, value=csv_row.get("circlename", ""))
            ws.cell(row=row_num, column=3).value = None


def generate(csv_path: Path, e2e_path: Path, har_path: Path, template_path: Path, output_path: Path, progress=None) -> tuple[int, list[str]]:
    if progress:
        progress("Reading site codes from Input Sheet Column A...")
    inputs = read_csv(csv_path)
    csv_by_code = {row["sitecode"].upper(): row for row in inputs}
    codes = set(csv_by_code)
    if progress:
        progress("Fetching technical data from the HAR RF+2G master...")
    har = load_workbook(har_path, data_only=True, read_only=True)
    need_4g_cells = any(row.get("4grf", "").strip().upper() == "Y" for row in inputs)
    need_5g_cells = any(row.get("5g", "").strip().upper() == "Y" for row in inputs)
    need_2g_data = any(row.get("2g", "").strip().upper() == "Y" for row in inputs)
    needed_sources = ["site"]
    if need_4g_cells:
        needed_sources.append("lncel")
    if need_5g_cells:
        needed_sources.append("nrcel")
    if need_2g_data:
        needed_sources.append("2g")
    missing = [HAR_SHEETS[key] for key in needed_sources if HAR_SHEETS[key] not in har.sheetnames]
    if missing:
        har.close()
        raise ValueError("HAR master mein required sheets nahi mile: " + ", ".join(missing))

    source_records: dict[str, list[dict[str, Any]]] = {}
    for key in needed_sources:
        name = HAR_SHEETS[key]
        _, source_records[key] = sheet_rows(har[name])
    har.close()

    details_by_code = {norm(get(row, "site_code")): row for row in source_records["site"]}
    problems: list[str] = []
    nss_by_code: dict[str, str] = {}
    for code, csv_row in ((norm(raw_code), row) for raw_code, row in csv_by_code.items()):
        details = details_by_code.get(code)
        if details is None:
            problems.append(f"{csv_row['sitecode']}: HAR Site Details mein site nahi mila")
            nss_by_code[code] = ""
        else:
            nss_by_code[code] = norm(get(details, "nss_id"))

    if progress:
        progress(f"Searching E2E NSS_ID for {len(codes)} selected site(s)...")
    e2e_by_code = read_xlsb_site_rows(e2e_path, nss_by_code, progress)

    two_g_by_code: dict[str, dict[str, Any]] = {}
    for row in source_records.get("2g", []):
        code = norm(row.get(norm("Site ID")))
        if code:
            two_g_by_code[code] = row

    selected = {norm(code): values for code, values in csv_by_code.items()}
    site_records: list[dict[str, Any]] = []
    srbts_records: list[dict[str, Any]] = []
    lnbts_records: list[dict[str, Any]] = []
    nrbts_records: list[dict[str, Any]] = []
    lncel_records: list[dict[str, Any]] = []
    nrcel_records: list[dict[str, Any]] = []

    for code, csv_row in selected.items():
        details = details_by_code.get(code)
        if not details:
            continue
        if code not in e2e_by_code:
            if nss_by_code.get(code):
                problems.append(f"{csv_row['sitecode']}: E2E Summary mein NSS_ID {get(details, 'nss_id')} nahi mila")
            else:
                problems.append(f"{csv_row['sitecode']}: NSS ID HAR aur E2E Summary dono mein resolve nahi hua")
        site_records.append({**details, "site_code": csv_row["sitecode"]})
        srbts_records.append(details)
        # Always emit the LNBTS identity row so its RF master fields are present
        # for every selected site, regardless of the technology flags.
        lnbts_records.append(details)
        if csv_row.get("5g", "").strip().upper() == "Y":
            nrbts_records.append(details)

        for mode, source_key, destination, flag_key in (("4g", "lncel", lncel_records, "4grf"), ("5g", "nrcel", nrcel_records, "5g")):
            if csv_row.get(flag_key, "").strip().upper() != "Y":
                continue
            matched = [row for row in source_records[source_key] if norm(get(row, "site_code")) == code]
            if not matched:
                problems.append(f"{csv_row['sitecode']}: {mode.upper()} Y hai, lekin {HAR_SHEETS[source_key]} mein data nahi mila")
            elif mode == "4g" and csv_row.get("2g", "").strip().upper() == "Y":
                two_g = two_g_by_code.get(code, {})
                matched = [
                    {
                        **row,
                        norm("lnrelg_ci"): two_g.get(norm("LNADJG_CELL_ID")),
                        norm("lnrelg_lac"): two_g.get(norm("LNADJG_LAC")),
                    }
                    for row in matched
                ]
            destination.extend(matched)

        if csv_row.get("2g", "").strip().upper() == "Y":
            two_g = two_g_by_code.get(code)
            if two_g:
                srbts_records[-1] = {**details, **two_g}
            else:
                problems.append(f"{csv_row['sitecode']}: 2G Y hai, lekin 2G Data mein row nahi mila")

    template = load_workbook(template_path)
    expected = {"site", "srbts", "lnbts", "lncel", "nrbts", "nrcel"}
    if not expected.issubset(set(template.sheetnames)):
        template.close()
        raise ValueError("Output template mein expected sheets nahi mile: " + ", ".join(sorted(expected)))

    record_sets = {
        "site": site_records,
        "srbts": srbts_records,
        "lnbts": lnbts_records,
        "lncel": lncel_records,
        "nrbts": nrbts_records,
        "nrcel": nrcel_records,
    }
    if progress:
        progress("Populating the six output sheets...")
    for sheet_name, records in record_sets.items():
        append_records(template[sheet_name], records, selected, e2e_by_code)
    if progress:
        progress("Saving the generated workbook...")
    template.save(output_path)
    template.close()
    return len(site_records), problems


