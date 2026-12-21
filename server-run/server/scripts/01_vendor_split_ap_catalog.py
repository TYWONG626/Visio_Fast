# -*- coding: utf-8 -*-
"""Standalone AP catalog. Does not import the pipeline.

One LLDP neighbor is one AP. A Cisco description may join DNAC only,
by the DNAC Ethernet MAC. A Huawei description may join NCE only, and
only when the MAC matches and the AP name matches. "/" and "_" are the
same character in that name check. The IP is never a join key.

A radio that has no allowed match stays as the one source that exists:
DNAC alone, NCE alone, or LLDP alone.

The displayed name and the vendor come from that LLDP neighbor when LLDP
saw the radio. DNAC and NCE supply the IP and the MAC when they joined.
If the controller IP or MAC is blank, the LLDP value fills that field.

Two catalog rows may show the exact same AP name only because LLDP has
exactly two neighbors with that name. Other name collisions stay in the
workbook with repeated_name_ok = no, so a real radio is not dropped and
is not merged into the other vendor.

Inputs (defaults are the files for this run):
  data/LLDP/LLDP_job_65.xlsx
  data/DNAC/Devices-10-16-2026.csv
  data/NCE/2026_10_16_17_02_31deviceinfo.csv

Output:
  Results/01_AP_Source_Catalog_vendor_split.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent

DEFAULT_LLDP = ROOT / "data" / "LLDP" / "LLDP_job_65.xlsx"
DEFAULT_DNAC = ROOT / "data" / "DNAC" / "Devices-10-16-2026.csv"
DEFAULT_NCE = ROOT / "data" / "NCE" / "2026_10_16_17_02_31deviceinfo.csv"
DEFAULT_OUT = ROOT / "Results" / "01_AP_Source_Catalog_vendor_split.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
FILL_YES = PatternFill("solid", fgColor="C6EFCE")
FILL_NO = PatternFill("solid", fgColor="FFC7CE")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")

AP_TOKEN_RE = re.compile(r"(?i)(?:^|[_/\-])AP(?:[-_]?\d{1,3}|_[A-Za-z])")
CDP_ENTRY_RE = re.compile(
    r"(?P<switch>[^,]+?)\s*\(\s*Port\s*:\s*(?P<port>[^)]+)\)",
    re.I,
)
AP_OWN_PORT_RE = re.compile(r"(?i)^(?:GigabitEthernet|Gi|GE)?\s*0(?:/0)?$")


def clean(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\t", " ").strip())


def normalize_mac(value) -> str:
    digits = re.sub(r"[^0-9A-Fa-f]", "", str(value or ""))
    if len(digits) != 12:
        return ""
    return ":".join(digits[i : i + 2] for i in range(0, 12, 2)).lower()


def normalize_ip(value) -> str:
    text = clean(value)
    if re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", text):
        return text
    return ""


def exact_name_key(name: str) -> str:
    """Same hostname. Does not treat Gym_Rm_1 and Gym_Rm1 as one name."""
    return clean(name).casefold()


def same_controller_name(left: str, right: str) -> bool:
    """True when the names match, with / and _ treated as the same character."""
    def key(name: str) -> str:
        return clean(name).casefold().replace("_", "/")

    return bool(key(left)) and key(left) == key(right)


def looks_like_ap_name(name: str) -> bool:
    text = clean(name)
    if not text:
        return False
    if AP_TOKEN_RE.search(text):
        return True
    if re.search(r"(?i)^AP[-_]?\d|^C\d{4}.*(?:ap|test)|unified\s*ap|airengine", text):
        return True
    return False


def looks_like_ap_neighbor(name: str) -> bool:
    text = clean(name)
    if not text:
        return False
    if AP_TOKEN_RE.search(text):
        return True
    return bool(re.search(r"(?i)(?:^|/)AP\d{1,3}(?:[-_/]|$)", text))


def is_ap_own_port(port: str) -> bool:
    text = clean(port).replace(" ", "")
    if not text:
        return False
    if AP_OWN_PORT_RE.match(text):
        return True
    return bool(re.fullmatch(r"(?i)(?:GigabitEthernet|Gi|GE)0", text))


def lldp_ap_vendor(description: str) -> str:
    """Vendor when LLDP system_description clearly identifies an AP."""
    text = clean(description).casefold()
    if not text:
        return ""
    if "cisco ap software" in text or re.search(r"(?i)\bcisco\s+ap\b", text):
        return "Cisco"
    if "huawei ap" in text or "airengine" in text:
        return "Huawei"
    has_ap = bool(re.search(r"(?i)\bap\b", text))
    if has_ap and "cisco" in text:
        return "Cisco"
    if has_ap and "huawei" in text:
        return "Huawei"
    return ""


def is_nce_ap_device(role: str = "", device_type: str = "") -> bool:
    """AP only — exclude WAC/AC even when Device Type is AirEngine9700-M1."""
    role = clean(role).casefold()
    dt = clean(device_type).casefold()
    if dt and re.search(r"9700|\bwac\b|controller", dt):
        return False
    if role and role != "ap":
        return False
    if role == "ap":
        return True
    if not dt or "airengine" not in dt:
        return False
    return True


def is_lldp_ap_neighbor(system_name: str = "", system_description: str = "") -> bool:
    if lldp_ap_vendor(system_description):
        return True
    return looks_like_ap_name(system_name)


def switch_vendor(name: str) -> str:
    text = clean(name).upper()
    if not text:
        return ""
    if re.search(r"C9[123]\d{2}|C3650|C3850|C3750|C2960|WS-C", text):
        return "Cisco"
    if re.search(r"S5755|S5735|S5732|S6730|S12700|S7700|AIRENGINE", text):
        return "Huawei"
    return ""


def topology_class(ap_vendor: str, sw_vendor: str) -> str:
    if ap_vendor == "Cisco" and sw_vendor == "Cisco":
        return "same_cisco"
    if ap_vendor == "Huawei" and sw_vendor == "Huawei":
        return "same_huawei"
    if ap_vendor and sw_vendor and ap_vendor != sw_vendor:
        return "cross_" + ap_vendor.casefold() + "_on_" + sw_vendor.casefold()
    return ""


def judge_cdp(raw: str) -> dict:
    text = clean(raw)
    empty = {
        "cdp_class": "BAD_0",
        "cdp_good": "no",
        "switch": "",
        "port": "",
        "raw": text,
        "total": 0,
        "valid_count": 0,
        "note": "no CDP neighbor",
    }
    if not text or text.upper() in {"NA", "N/A", "--", "NONE", "NULL"}:
        return empty
    entries = []
    for match in CDP_ENTRY_RE.finditer(text):
        switch = clean(match.group("switch"))
        port = clean(match.group("port"))
        reasons = []
        if is_ap_own_port(port):
            reasons.append("port is Gi0 / GigabitEthernet0")
        if looks_like_ap_neighbor(switch):
            reasons.append("neighbor hostname looks like an AP")
        entries.append({"switch": switch, "port": port, "reasons": reasons, "raw": match.group(0)})
    if not entries:
        empty["note"] = "CDP text did not match switch(Port:...)"
        empty["raw"] = text
        return empty
    valid = [item for item in entries if not item["reasons"]]
    raw_join = "; ".join(item["raw"] for item in entries)
    if len(valid) != len(entries):
        reasons = []
        for item in entries:
            reasons.extend(item["reasons"])
        note = f"CDP valid_count ({len(valid)}) != total ({len(entries)}); list not trusted"
        if reasons:
            note += " [" + "; ".join(dict.fromkeys(reasons)) + "]"
        return {
            "cdp_class": "BAD_valid_ne_total",
            "cdp_good": "no",
            "switch": "",
            "port": "",
            "raw": raw_join,
            "total": len(entries),
            "valid_count": len(valid),
            "note": note,
        }
    ports = {(item["switch"].casefold(), item["port"].casefold()) for item in valid}
    if len(ports) != 1:
        return {
            "cdp_class": "BAD_valids_disagree",
            "cdp_good": "no",
            "switch": "",
            "port": "",
            "raw": raw_join,
            "total": len(entries),
            "valid_count": len(valid),
            "note": f"CDP has {len(entries)} valid neighbors but they disagree on switch/port",
        }
    best = max(valid, key=lambda item: len(item["switch"]))
    kind = "GOOD_exactly_1" if len(entries) == 1 else f"GOOD_all_{len(entries)}_valid_agree"
    note = (
        "exactly 1 valid CDP neighbor"
        if len(entries) == 1
        else f"all {len(entries)} CDP neighbors valid and agree on switch+port"
    )
    return {
        "cdp_class": kind,
        "cdp_good": "yes",
        "switch": best["switch"],
        "port": best["port"],
        "raw": best["raw"],
        "total": len(entries),
        "valid_count": len(valid),
        "note": note,
    }


def csv_rows(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def sheet_rows(path: Path, sheet_name: str) -> list[dict]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name]
    rows = ws.iter_rows(values_only=True)
    header = [clean(cell) for cell in next(rows)]
    out = []
    for row in rows:
        if not row or all(cell is None or clean(cell) == "" for cell in row):
            continue
        item = {}
        for key, value in zip(header, row):
            if key:
                item[key] = value
        out.append(item)
    wb.close()
    return out


def load_lldp(path: Path) -> list[dict]:
    out = []
    for row in sheet_rows(path, "Neighbors"):
        name = clean(row.get("system_name") or row.get("neighbor_device"))
        desc = clean(row.get("system_description") or row.get("lldp_system_description"))
        if not name or not is_lldp_ap_neighbor(name, desc):
            continue
        vendor = lldp_ap_vendor(desc)
        out.append(
            {
                "ap_name": name,
                "name_key": exact_name_key(name),
                "ip": normalize_ip(row.get("management_ipv4")),
                "mac": normalize_mac(row.get("chassis_id")),
                "vendor": vendor,
                "switch": clean(row.get("switch_name")),
                "port": clean(row.get("local_interface")),
                "description": desc,
            }
        )
    return out


def load_dnac(path: Path) -> list[dict]:
    out = []
    for row in csv_rows(path):
        name = clean(row.get("Device Name"))
        family = clean(row.get("Device Family"))
        if family and "AP" not in family.upper() and not looks_like_ap_name(name):
            continue
        if not looks_like_ap_name(name):
            continue
        cdp = judge_cdp(str(row.get("AP CDP Neighbors") or ""))
        reach = clean(row.get("Reachability"))
        out.append(
            {
                "ap_name": name,
                "ip": normalize_ip(row.get("IP Address")),
                "mac": normalize_mac(row.get("AP Ethernet MAC Address")),
                "radio_mac": normalize_mac(row.get("MAC Address")),
                "reachability": reach,
                "status_valid": "yes" if reach.casefold() == "reachable" else "no",
                "cdp": cdp,
            }
        )
    return out


def load_nce(path: Path) -> list[dict]:
    out = []
    for row in csv_rows(path):
        name = clean(row.get("Name"))
        role = clean(row.get("Role"))
        device_type = clean(row.get("Device Type"))
        if not name:
            continue
        if not (looks_like_ap_name(name) or is_nce_ap_device(role, device_type)):
            continue
        status = clean(row.get("Status"))
        out.append(
            {
                "ap_name": name,
                "ip": normalize_ip(row.get("Manage IP Address")),
                "mac": normalize_mac(row.get("MAC Address")),
                "reachability": status,
                "status_valid": "yes" if status.casefold() in {"normal", "up", "online", "reachable"} else "no",
                "device_type": device_type,
            }
        )
    return out


def index_by_mac(rows: list[dict]) -> tuple[dict[str, dict], list[str]]:
    found: dict[str, dict] = {}
    notes = []
    for row in rows:
        mac = row.get("mac") or ""
        if not mac:
            continue
        if mac in found:
            notes.append(mac)
            continue
        found[mac] = row
    return found, notes


def blank_cdp() -> dict:
    return judge_cdp("")


def make_row(lldp: dict | None, dnac: dict | None, nce: dict | None, pair_rule: str, lldp_name_count: int) -> dict:
    vendor = ""
    vendor_source = ""
    if lldp:
        vendor, vendor_source = lldp["vendor"], "LLDP"
    elif dnac:
        vendor, vendor_source = "Cisco", "DNAC"
    elif nce:
        vendor, vendor_source = "Huawei", "NCE"

    if lldp:
        ap_name, name_source = lldp["ap_name"], "LLDP"
    elif dnac:
        ap_name, name_source = dnac["ap_name"], "DNAC"
    else:
        ap_name, name_source = nce["ap_name"], "NCE"

    ip = ip_source = mac = mac_source = ""
    if dnac and dnac.get("ip"):
        ip, ip_source = dnac["ip"], "DNAC"
    elif nce and nce.get("ip"):
        ip, ip_source = nce["ip"], "NCE"
    elif lldp and lldp.get("ip"):
        ip, ip_source = lldp["ip"], "LLDP"
    if dnac and dnac.get("mac"):
        mac, mac_source = dnac["mac"], "DNAC"
    elif nce and nce.get("mac"):
        mac, mac_source = nce["mac"], "NCE"
    elif lldp and lldp.get("mac"):
        mac, mac_source = lldp["mac"], "LLDP"

    cdp = (dnac or {}).get("cdp") or blank_cdp()
    lldp_switch = (lldp or {}).get("switch") or ""
    lldp_port = (lldp or {}).get("port") or ""
    if cdp["cdp_good"] == "yes":
        trusted_switch, trusted_port, uplink_source = cdp["switch"], cdp["port"], "DNAC"
        uplink_note = cdp["note"]
    elif lldp_switch and lldp_port:
        trusted_switch, trusted_port, uplink_source = lldp_switch, lldp_port, "LLDP"
        uplink_note = "port from the LLDP neighbor of this vendor"
    else:
        trusted_switch = trusted_port = uplink_source = ""
        uplink_note = "no trusted uplink"

    if dnac and lldp and cdp["cdp_good"] == "yes":
        bucket = "DNAC_CDP_GOOD"
    elif dnac and lldp:
        bucket = "DNAC_CDP_BAD_USE_LLDP"
    elif nce and lldp:
        bucket = "NCE_INVENTORY_LLDP_UPLINK"
    elif lldp and not dnac and not nce:
        bucket = "LLDP_ONLY"
    elif dnac:
        bucket = "DNAC_ONLY_NO_UPLINK" if not uplink_source else "DNAC_CDP_GOOD"
    elif nce:
        bucket = "NCE_ONLY_NO_UPLINK"
    else:
        bucket = "UNKNOWN"

    if dnac:
        reach, status_source, status_valid = dnac["reachability"], "DNAC", dnac["status_valid"]
    elif nce:
        reach, status_source, status_valid = nce["reachability"], "NCE", nce["status_valid"]
    elif lldp:
        reach, status_source, status_valid = "Up", "LLDP", "yes"
    else:
        reach, status_source, status_valid = "", "", "no"

    present = [label for label, rec in (("DNAC", dnac), ("NCE", nce), ("LLDP", lldp)) if rec]
    sw_vendor = switch_vendor(trusted_switch)
    repeated_ok = "yes" if lldp_name_count == 2 else ("no" if lldp_name_count > 2 else "")
    return {
        "ap_name": ap_name,
        "name_key": exact_name_key(ap_name),
        "name_source": name_source,
        "ap_vendor": vendor,
        "vendor_source": vendor_source,
        "in_DNAC": "yes" if dnac else "no",
        "in_NCE": "yes" if nce else "no",
        "in_LLDP": "yes" if lldp else "no",
        "sources_present": "+".join(present),
        "ip": ip,
        "ip_source": ip_source,
        "mac": mac,
        "mac_source": mac_source,
        "reachability": reach,
        "status_source": status_source,
        "status_valid": status_valid,
        "trusted_switch": trusted_switch,
        "trusted_port": trusted_port,
        "uplink_source": uplink_source,
        "uplink_note": uplink_note,
        "switch_vendor": sw_vendor,
        "topology_class": topology_class(vendor, sw_vendor),
        "trust_bucket": bucket,
        "cdp_class": cdp["cdp_class"],
        "cdp_good": cdp["cdp_good"] if dnac else "",
        "cdp_total": cdp["total"] if dnac else "",
        "cdp_valid_count": cdp["valid_count"] if dnac else "",
        "cdp_note": cdp["note"] if dnac else "",
        "DNAC_status": (dnac or {}).get("reachability") or "",
        "NCE_status": (nce or {}).get("reachability") or "",
        "LLDP_status": "Up" if lldp else "",
        "DNAC_switch": cdp["switch"] if dnac and cdp["cdp_good"] == "yes" else "",
        "DNAC_port": cdp["port"] if dnac and cdp["cdp_good"] == "yes" else "",
        "LLDP_switch": lldp_switch,
        "LLDP_port": lldp_port,
        "cdp_raw": cdp["raw"] if dnac else "",
        "pair_rule": pair_rule,
        "lldp_name_count": lldp_name_count,
        "repeated_name_ok": repeated_ok,
        "join_by": "DNAC Ethernet MAC" if lldp and dnac else ("NCE MAC+name" if lldp and nce else ""),
        "join_note": "",
        "DNAC_name": (dnac or {}).get("ap_name") or "",
        "NCE_name": (nce or {}).get("ap_name") or "",
        "LLDP_ip": (lldp or {}).get("ip") or "",
        "LLDP_mac": (lldp or {}).get("mac") or "",
        "DNAC_ip": (dnac or {}).get("ip") or "",
        "DNAC_mac": (dnac or {}).get("mac") or "",
        "DNAC_radio_mac": (dnac or {}).get("radio_mac") or "",
        "NCE_ip": (nce or {}).get("ip") or "",
        "NCE_mac": (nce or {}).get("mac") or "",
    }


def build(lldp_rows: list[dict], dnac_rows: list[dict], nce_rows: list[dict]) -> list[dict]:
    dnac_by_mac, dnac_dup_macs = index_by_mac(dnac_rows)
    nce_by_mac, nce_dup_macs = index_by_mac(nce_rows)
    used_dnac = set()
    used_nce = set()
    name_groups: dict[str, list[dict]] = defaultdict(list)
    for row in lldp_rows:
        name_groups[row["name_key"]].append(row)

    catalog = []
    for name_key, group in name_groups.items():
        count = len(group)
        vendors = {row["vendor"] for row in group}
        if count == 2 and vendors == {"Cisco", "Huawei"}:
            rule = "LLDP exactly 2, Cisco and Huawei"
        elif count == 2:
            rule = "LLDP exactly 2, not one Cisco and one Huawei"
        elif count == 1:
            rule = "LLDP single name"
        else:
            rule = f"LLDP has {count} neighbors with this name"
        for neighbor in group:
            dnac = nce = None
            note = ""
            mac = neighbor["mac"]
            dnac_hit = dnac_by_mac.get(mac) if mac and mac not in dnac_dup_macs else None
            nce_hit = nce_by_mac.get(mac) if mac and mac not in nce_dup_macs else None
            if neighbor["vendor"] == "Cisco":
                dnac = dnac_hit
                if nce_hit:
                    note = "NCE has this MAC. A Cisco LLDP neighbor does not join NCE."
            elif neighbor["vendor"] == "Huawei":
                if dnac_hit:
                    note = "DNAC has this MAC. A Huawei LLDP neighbor does not join DNAC."
                if nce_hit and same_controller_name(neighbor["ap_name"], nce_hit["ap_name"]):
                    nce = nce_hit
                elif nce_hit:
                    note = (
                        "NCE MAC matches, but the AP name differs "
                        f"({nce_hit['ap_name']}). Left as separate sources."
                    )
            if dnac:
                used_dnac.add(id(dnac))
            if nce:
                used_nce.add(id(nce))
            row = make_row(neighbor, dnac, nce, rule, count)
            row["join_note"] = note
            catalog.append(row)

    for row in dnac_rows:
        if id(row) in used_dnac:
            continue
        catalog.append(make_row(None, row, None, "no LLDP", 0))
    for row in nce_rows:
        if id(row) in used_nce:
            continue
        catalog.append(make_row(None, None, row, "no LLDP", 0))

    by_name: dict[str, list[dict]] = defaultdict(list)
    for row in catalog:
        by_name[row["name_key"]].append(row)
    for group in by_name.values():
        if len(group) < 2:
            continue
        lldp_count = max(int(row["lldp_name_count"] or 0) for row in group)
        ok = "yes" if lldp_count == 2 else "no"
        for row in group:
            row["repeated_name_ok"] = ok
            if ok == "no":
                row["pair_rule"] = row["pair_rule"] + "; same catalog name without an LLDP pair of 2"
    catalog.sort(key=lambda row: (row["ap_name"].casefold(), row["ap_vendor"], row["mac"]))
    return catalog


CATALOG_COLS = [
    "ap_name", "name_source", "ap_vendor", "vendor_source",
    "in_DNAC", "in_NCE", "in_LLDP", "sources_present",
    "ip", "ip_source", "mac", "mac_source",
    "reachability", "status_source", "status_valid",
    "trusted_switch", "trusted_port", "uplink_source", "uplink_note",
    "switch_vendor", "topology_class",
    "trust_bucket", "cdp_class", "cdp_good", "cdp_total", "cdp_valid_count", "cdp_note",
    "DNAC_status", "NCE_status", "LLDP_status",
    "DNAC_switch", "DNAC_port", "LLDP_switch", "LLDP_port", "cdp_raw",
    "pair_rule", "lldp_name_count", "repeated_name_ok", "join_by", "join_note",
    "DNAC_name", "NCE_name", "LLDP_ip", "LLDP_mac",
    "DNAC_ip", "DNAC_mac", "DNAC_radio_mac", "NCE_ip", "NCE_mac",
]


def _header(ws, cols: list[str]) -> None:
    for index, name in enumerate(cols, 1):
        cell = ws.cell(1, index, name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def _fit(ws, cols: list[str]) -> None:
    for index, name in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(index)].width = max(14, min(46, len(name) + 2))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(1, ws.max_row)}"


def write_book(path: Path, rows: list[dict], meta: dict) -> Path:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "AP catalog — LLDP vendor splits the radio; DNAC/NCE supply IP and MAC"
    summary["A1"].font = BOLD
    summary["A2"] = f"Built: {meta['stamp']}"
    summary["A3"] = f"DNAC: {meta['dnac']}"
    summary["A4"] = f"NCE:  {meta['nce']}"
    summary["A5"] = f"LLDP: {meta['lldp']}"
    summary["A7"] = (
        "Vendor and AP name come from the LLDP neighbor on that chassis. "
        "A Cisco description joins DNAC by the Ethernet MAC only, and never joins NCE. "
        "A Huawei description joins NCE only when the MAC matches and the name matches, with / and _ treated as the same character, and never joins DNAC. "
        "IP is not a join key. After a join, the IP and MAC come from DNAC or NCE, and from LLDP only when that controller value is blank. "
        "A radio with no allowed match stays as the one source that exists. "
        "The same AP name on two rows is allowed when LLDP has exactly two neighbors with that name."
    )
    summary["A7"].fill = FILL_NOTE
    both = sum(1 for row in rows if row["in_DNAC"] == "yes" and row["in_NCE"] == "yes")
    items = [
        ("Catalog rows", len(rows)),
        ("in DNAC", sum(1 for row in rows if row["in_DNAC"] == "yes")),
        ("in NCE", sum(1 for row in rows if row["in_NCE"] == "yes")),
        ("in LLDP", sum(1 for row in rows if row["in_LLDP"] == "yes")),
        ("Cisco", sum(1 for row in rows if row["ap_vendor"] == "Cisco")),
        ("Huawei", sum(1 for row in rows if row["ap_vendor"] == "Huawei")),
        ("Joined to DNAC by Ethernet MAC", sum(1 for row in rows if row["join_by"] == "DNAC Ethernet MAC")),
        ("Joined to NCE by MAC and name", sum(1 for row in rows if row["join_by"] == "NCE MAC+name")),
        ("Same name allowed (LLDP exactly 2)", sum(1 for row in rows if row["repeated_name_ok"] == "yes")),
        ("Same name needs review", sum(1 for row in rows if row["repeated_name_ok"] == "no")),
        ("Row has both DNAC and NCE", both),
        ("uplink DNAC", sum(1 for row in rows if row["uplink_source"] == "DNAC")),
        ("uplink LLDP", sum(1 for row in rows if row["uplink_source"] == "LLDP")),
        ("uplink none", sum(1 for row in rows if not row["uplink_source"])),
    ]
    for index, (label, value) in enumerate(items, 9):
        summary.cell(index, 1, label)
        summary.cell(index, 2, value)
    summary.column_dimensions["A"].width = 88
    summary.column_dimensions["B"].width = 14

    catalog = wb.create_sheet("Catalog", 1)
    _header(catalog, CATALOG_COLS)
    for row_index, item in enumerate(rows, 2):
        for col_index, col in enumerate(CATALOG_COLS, 1):
            cell = catalog.cell(row_index, col_index, item.get(col, ""))
            if col.startswith("in_") and item.get(col) == "yes":
                cell.fill = FILL_YES
            elif col.startswith("in_") and item.get(col) == "no":
                cell.fill = FILL_NO
            elif col == "repeated_name_ok" and item.get(col) == "no":
                cell.fill = FILL_WARN
            elif col == "repeated_name_ok" and item.get(col) == "yes":
                cell.fill = FILL_YES
            elif col.endswith("_source") and item.get(col):
                cell.fill = FILL_NOTE
    _fit(catalog, CATALOG_COLS)
    catalog.column_dimensions["A"].width = 46

    presence_cols = [
        "ap_name", "ip_candidates", "mac_candidates",
        "in_DNAC", "DNAC_status", "DNAC_switch", "DNAC_port", "DNAC_neighbor_valid", "DNAC_neighbor_note",
        "in_LLDP", "LLDP_status", "LLDP_switch", "LLDP_port", "LLDP_neighbor_valid",
        "in_NCE", "NCE_status", "NCE_switch", "NCE_port",
        "sources_present",
        "trusted_switch", "trusted_port", "uplink_from",
        "ap_vendor", "switch_vendor", "topology_class", "trust_bucket",
        "reachability", "status_from", "status_valid",
        "repeated_name_ok", "pair_rule",
    ]
    presence = wb.create_sheet("Presence", 2)
    _header(presence, presence_cols)
    for row_index, item in enumerate(rows, 2):
        mapped = {
            "ap_name": item["ap_name"],
            "ip_candidates": item["ip"],
            "mac_candidates": item["mac"],
            "in_DNAC": item["in_DNAC"],
            "DNAC_status": item["DNAC_status"],
            "DNAC_switch": item["DNAC_switch"],
            "DNAC_port": item["DNAC_port"],
            "DNAC_neighbor_valid": item["cdp_good"],
            "DNAC_neighbor_note": item["cdp_note"],
            "in_LLDP": item["in_LLDP"],
            "LLDP_status": item["LLDP_status"],
            "LLDP_switch": item["LLDP_switch"],
            "LLDP_port": item["LLDP_port"],
            "LLDP_neighbor_valid": "yes" if item["LLDP_switch"] and item["LLDP_port"] else ("no" if item["in_LLDP"] == "yes" else ""),
            "in_NCE": item["in_NCE"],
            "NCE_status": item["NCE_status"],
            "NCE_switch": "",
            "NCE_port": "",
            "sources_present": item["sources_present"],
            "trusted_switch": item["trusted_switch"],
            "trusted_port": item["trusted_port"],
            "uplink_from": item["uplink_source"],
            "ap_vendor": item["ap_vendor"],
            "switch_vendor": item["switch_vendor"],
            "topology_class": item["topology_class"],
            "trust_bucket": item["trust_bucket"],
            "reachability": item["reachability"],
            "status_from": item["status_source"],
            "status_valid": item["status_valid"],
            "repeated_name_ok": item["repeated_name_ok"],
            "pair_rule": item["pair_rule"],
        }
        for col_index, col in enumerate(presence_cols, 1):
            presence.cell(row_index, col_index, mapped.get(col, ""))
    _fit(presence, presence_cols)

    pair_cols = [
        "ap_name", "ap_vendor", "ip", "ip_source", "mac", "mac_source",
        "LLDP_switch", "LLDP_port", "DNAC_name", "NCE_name", "sources_present",
    ]
    pairs = wb.create_sheet("LLDP name pairs", 3)
    _header(pairs, pair_cols)
    pair_rows = [row for row in rows if row["repeated_name_ok"] == "yes"]
    for row_index, item in enumerate(pair_rows, 2):
        for col_index, col in enumerate(pair_cols, 1):
            pairs.cell(row_index, col_index, item.get(col, ""))
    _fit(pairs, pair_cols)
    pairs.column_dimensions["A"].width = 46

    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}")
        wb.save(alt)
        print(f"Excel locked; saved {alt.name}")
        return alt


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--lldp", default=str(DEFAULT_LLDP))
    parser.add_argument("--dnac", default=str(DEFAULT_DNAC))
    parser.add_argument("--nce", default=str(DEFAULT_NCE))
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args(argv)
    lldp_path, dnac_path, nce_path = Path(args.lldp), Path(args.dnac), Path(args.nce)
    for label, path in (("LLDP", lldp_path), ("DNAC", dnac_path), ("NCE", nce_path)):
        if not path.is_file():
            print(f"Missing {label} file: {path}")
            return 1
    lldp_rows = load_lldp(lldp_path)
    dnac_rows = load_dnac(dnac_path)
    nce_rows = load_nce(nce_path)
    rows = build(lldp_rows, dnac_rows, nce_rows)
    saved = write_book(
        Path(args.out),
        rows,
        {
            "stamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "dnac": str(dnac_path),
            "nce": str(nce_path),
            "lldp": str(lldp_path),
        },
    )
    print(f"LLDP APs {len(lldp_rows)}  DNAC APs {len(dnac_rows)}  NCE APs {len(nce_rows)}")
    print(f"Catalog rows {len(rows)}")
    print("vendors", dict(Counter(row["ap_vendor"] for row in rows)))
    print("repeated_name_ok", dict(Counter(row["repeated_name_ok"] or "single" for row in rows)))
    print(f"Wrote {saved}")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
