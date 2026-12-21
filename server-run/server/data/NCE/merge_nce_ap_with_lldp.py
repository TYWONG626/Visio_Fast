# -*- coding: utf-8 -*-
"""Glue an LLDP Excel (from JSON) onto an NCE AP Excel.

Reads two workbooks and writes one Excel when you run it. This file does not
create that workbook by itself.

NCE rows kept
-------------
When Role / Device Type columns exist: Role=AP (required if Role is set),
or blank Role with an AirEngine *AP* model. Role=WAC / AirEngine9700
controllers are excluded. Hostname that looks like an AP is also kept.

LLDP neighbors indexed
----------------------
Only AP peers: system_description shows Cisco/Huawei + AP (or AirEngine),
or system_name looks like an AP. Switch-to-switch LLDP peers are ignored.

Order of NCE rows
-----------------
  1. Normal
  2. Offline
  3. Non-registered
  4. any other status, last

Join
----
Match an NCE AP to an LLDP neighbor by, in order:
  1. AP name
  2. MAC address
  3. Manage IP, only when that IP maps to exactly one LLDP neighbor

LLDP columns used (header names are flexible):
  AP name  : system_name, neighbor_device, ap_name, name
  switch   : switch_name, switch, local_device
             (if blank, the switch IP is looked up in the NCE/DNAC device export)
  port     : local_interface, local_port, interface, port
  desc     : system_description (AP vs switch filter)

If no LLDP neighbor matches, connected switch and interface port are set to
"LLDP neighbor off" (not left blank). That means this LLDP Excel did not see
the AP. It does not prove LLDP is disabled on the AP if that access switch
was never polled.

Usage
-----
  python merge_nce_ap_with_lldp.py --nce NCE_AP_2026_10_16.xlsx --lldp LLDP_neighbors.xlsx --out NCE_AP_with_LLDP.xlsx
  python merge_nce_ap_with_lldp.py --nce 2026_10_16_17_02_31deviceinfo.csv --lldp ..\\LLDP\\LLDP_job_217.xlsx --out NCE_AP_with_LLDP.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

LLDP_NEIGHBOR_OFF = "LLDP neighbor off"


def _learned_switch_names() -> dict[str, str]:
    """Same IP→hostname map the LLDP converter writes, including earlier runs."""
    lldp_dir = Path(__file__).resolve().parents[1] / "LLDP"
    if str(lldp_dir) not in sys.path:
        sys.path.insert(0, str(lldp_dir))
    from LLDP_JSON_to_Excel import collect_switch_names

    mapping, notes = collect_switch_names()
    for note in notes:
        print(note)
    return mapping

STATUS_RANK = {
    "normal": 0,
    "offline": 1,
    "non-registered": 2,
    "nonregistered": 2,
    "non registered": 2,
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILL_OFF = PatternFill("solid", fgColor="FFEB9C")
FILL_ON = PatternFill("solid", fgColor="C6EFCE")


def clean(value) -> str:
    text = str(value or "").replace("\t", " ").strip()
    return re.sub(r"\s+", " ", text)


def normalize_name(name: str) -> str:
    text = clean(name).upper().replace(" ", "")
    text = re.sub(r"[/_-]+", "-", text)
    return text.strip("-")


def normalize_mac(mac: str) -> str:
    digits = re.sub(r"[^0-9A-Fa-f]", "", mac or "")
    if len(digits) != 12:
        return ""
    return ":".join(digits[i : i + 2] for i in range(0, 12, 2)).lower()


def normalize_ip(ip: str) -> str:
    text = clean(ip)
    return text if re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", text) else ""


def lldp_ap_vendor(description: str) -> str:
    """Cisco/Huawei + AP marker in LLDP system_description → treat as AP."""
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


def looks_like_ap_name(name: str) -> bool:
    text = clean(name)
    if not text:
        return False
    if re.search(r"(?i)(?:^|[_/\-])AP(?:[-_]?\d{1,3}|_[A-Za-z])", text):
        return True
    if re.search(r"(?i)^AP[-_]?\d|^C\d{4}.*(?:ap|test)|unified\s*ap|airengine", text):
        return True
    return False


def status_rank(status: str) -> int:
    key = clean(status).lower()
    return STATUS_RANK.get(key, 9)


def _header_map(header_row) -> dict[str, int]:
    out = {}
    for index, cell in enumerate(header_row):
        if cell is None:
            continue
        key = clean(cell).lower().replace(" ", "_")
        out[key] = index
    return out


def _pick(header: dict[str, int], *names: str) -> int | None:
    for name in names:
        key = name.lower().replace(" ", "_")
        if key in header:
            return header[key]
    for name in names:
        needle = name.lower().replace(" ", "_")
        for key, index in header.items():
            if needle and needle in key:
                return index
    return None


def _cell(row, index: int | None) -> str:
    if index is None or index >= len(row) or row[index] is None:
        return ""
    return clean(row[index])


def load_rows(path: Path, sheet: str | None = None) -> tuple[list[str], list[tuple]]:
    """Load header + data rows from .xlsx/.xlsm or .csv."""
    suffix = path.suffix.casefold()
    if suffix == ".csv":
        # NCE exports are often UTF-8 with BOM; fall back if needed.
        last_err: Exception | None = None
        for encoding in ("utf-8-sig", "utf-8", "cp1252"):
            try:
                with path.open(encoding=encoding, newline="") as handle:
                    reader = csv.reader(handle)
                    header = next(reader, None)
                    if not header:
                        raise SystemExit(f"No header row in {path}")
                    titles = [clean(h) if h is not None else "" for h in header]
                    data: list[tuple] = []
                    for row in reader:
                        if not row or all(clean(v) == "" for v in row):
                            continue
                        data.append(tuple(row))
                return titles, data
            except UnicodeDecodeError as exc:
                last_err = exc
                continue
        raise SystemExit(f"Could not decode CSV {path}: {last_err}")

    if suffix not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        raise SystemExit(
            f"Unsupported file type {path.suffix!r} for {path}. "
            "Use .xlsx/.xlsm or .csv."
        )

    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet and sheet in wb.sheetnames:
        ws = wb[sheet]
    elif "Neighbors" in wb.sheetnames:
        ws = wb["Neighbors"]
    else:
        ws = wb[wb.sheetnames[0]]
    rows = ws.iter_rows(values_only=True)
    header = next(rows, None)
    if not header:
        wb.close()
        raise SystemExit(f"No header row in {path}")
    titles = [clean(h) if h is not None else "" for h in header]
    data = []
    for row in rows:
        if not row or all(v is None or clean(v) == "" for v in row):
            continue
        data.append(tuple(row))
    wb.close()
    return titles, data


def load_lldp_index(
    path: Path, switch_names: dict[str, str] | None = None
) -> dict[str, dict[str, dict]]:
    """Return indexes by name, mac, and ip. One LLDP row per key (first wins).

    Only AP neighbors are indexed: system_description has Cisco/Huawei + AP,
    or the system_name looks like an AP hostname.
    """
    titles, data = load_rows(path)
    header = _header_map(titles)
    name_i = _pick(header, "system_name", "lldp_system_name", "neighbor_device", "ap_name", "name")
    switch_i = _pick(header, "switch_name", "switch", "local_device", "device_name")
    switch_ip_i = _pick(header, "switch_ip", "local_device_ip", "device_ip")
    port_i = _pick(header, "local_interface", "local_port", "interface", "switch_port", "port")
    names = switch_names or {}
    mac_i = _pick(header, "chassis_id", "mac_address", "mac")
    ip_i = _pick(header, "management_ipv4", "management_ip", "manage_ip", "ip_address", "ip")
    desc_i = _pick(
        header,
        "system_description",
        "lldp_system_description",
        "description",
    )
    if name_i is None and mac_i is None and ip_i is None:
        raise SystemExit(
            f"{path} has no AP name, MAC, or IP column. Headers: {titles}"
        )

    by_name: dict[str, dict] = {}
    by_mac: dict[str, dict] = {}
    by_ip: dict[str, dict] = {}
    ip_counts: dict[str, int] = {}

    for row in data:
        name = _cell(row, name_i)
        desc = _cell(row, desc_i)
        # When description is present, require AP evidence; else fall back to name.
        if desc_i is not None:
            if not (lldp_ap_vendor(desc) or looks_like_ap_name(name)):
                continue
        elif not looks_like_ap_name(name):
            continue
        switch = _cell(row, switch_i)
        if not switch:
            switch = names.get(normalize_ip(_cell(row, switch_ip_i)), "")
        rec = {
            "ap_name": name,
            "switch": switch,
            "port": _cell(row, port_i),
            "mac": normalize_mac(_cell(row, mac_i)),
            "ip": normalize_ip(_cell(row, ip_i)),
        }
        if not rec["switch"] and not rec["port"]:
            continue
        key = normalize_name(rec["ap_name"])
        if key and key not in by_name:
            by_name[key] = rec
        if rec["mac"] and rec["mac"] not in by_mac:
            by_mac[rec["mac"]] = rec
        if rec["ip"]:
            ip_counts[rec["ip"]] = ip_counts.get(rec["ip"], 0) + 1
            by_ip.setdefault(rec["ip"], rec)

    # Drop IPs that hit more than one neighbor so we do not glue the wrong switch.
    for ip, count in ip_counts.items():
        if count != 1:
            by_ip.pop(ip, None)
    return {"name": by_name, "mac": by_mac, "ip": by_ip}


def match_lldp(nce: dict, index: dict[str, dict[str, dict]]) -> tuple[dict | None, str]:
    name_key = normalize_name(nce.get("name") or "")
    if name_key and name_key in index["name"]:
        return index["name"][name_key], "name"
    mac = normalize_mac(nce.get("mac") or "")
    if mac and mac in index["mac"]:
        return index["mac"][mac], "mac"
    ip = normalize_ip(nce.get("ip") or "")
    if ip and ip in index["ip"]:
        return index["ip"][ip], "ip"
    return None, ""


def build_rows(nce_path: Path, lldp_path: Path) -> tuple[list[str], list[dict]]:
    titles, data = load_rows(nce_path)
    header = _header_map(titles)
    name_i = _pick(header, "name", "ap_name", "hostname")
    status_i = _pick(header, "status")
    mac_i = _pick(header, "mac_address", "mac")
    ip_i = _pick(header, "manage_ip_address", "manage_ip", "ip_address")
    role_i = _pick(header, "role")
    type_i = _pick(header, "device_type")
    if name_i is None:
        raise SystemExit(f"{nce_path} has no Name column. Headers: {titles}")

    index = load_lldp_index(lldp_path, _learned_switch_names())
    prepared = []
    for row in data:
        name = _cell(row, name_i)
        if not name:
            continue
        role = _cell(row, role_i)
        device_type = _cell(row, type_i)
        # When Role / Device Type columns exist, keep AP / AirEngine rows only.
        if role_i is not None or type_i is not None:
            if not (
                is_nce_ap_device(role, device_type) or looks_like_ap_name(name)
            ):
                continue
        nce = {
            "name": name,
            "status": _cell(row, status_i),
            "mac": _cell(row, mac_i),
            "ip": _cell(row, ip_i),
            "raw": row,
        }
        hit, how = match_lldp(nce, index)
        if hit and (hit.get("switch") or hit.get("port")):
            switch = hit.get("switch") or LLDP_NEIGHBOR_OFF
            port = hit.get("port") or LLDP_NEIGHBOR_OFF
            seen = "yes"
            match_by = how
        else:
            switch = LLDP_NEIGHBOR_OFF
            port = LLDP_NEIGHBOR_OFF
            seen = "no"
            match_by = ""
        prepared.append(
            {
                "rank": status_rank(nce["status"]),
                "status": nce["status"],
                "name": name,
                "raw": row,
                "lldp_connected_switch": switch,
                "lldp_interface_port": port,
                "lldp_neighbor_seen": seen,
                "lldp_match_by": match_by,
            }
        )

    prepared.sort(key=lambda item: (item["rank"], item["name"].upper()))
    extra = [
        "LLDP connected switch",
        "LLDP interface port",
        "LLDP neighbor seen",
        "LLDP match by",
    ]
    return titles + extra, prepared


def write_excel(path: Path, titles: list[str], rows: list[dict]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "NCE AP with LLDP"
    for col, title in enumerate(titles, 1):
        cell = ws.cell(1, col, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    base_width = len(titles) - 4
    for ri, item in enumerate(rows, 2):
        raw = item["raw"]
        for ci in range(base_width):
            value = raw[ci] if ci < len(raw) else ""
            if isinstance(value, str):
                value = clean(value)
            ws.cell(ri, ci + 1, value)
        switch_cell = ws.cell(ri, base_width + 1, item["lldp_connected_switch"])
        port_cell = ws.cell(ri, base_width + 2, item["lldp_interface_port"])
        seen_cell = ws.cell(ri, base_width + 3, item["lldp_neighbor_seen"])
        ws.cell(ri, base_width + 4, item["lldp_match_by"])
        fill = FILL_ON if item["lldp_neighbor_seen"] == "yes" else FILL_OFF
        switch_cell.fill = fill
        port_cell.fill = fill
        seen_cell.fill = fill
    for col in range(1, len(titles) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 22
    ws.column_dimensions["B"].width = 42
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(titles))}{max(1, ws.max_row)}"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--nce",
        required=True,
        help="NCE AP Excel (.xlsx) or CSV export (e.g. deviceinfo.csv)",
    )
    parser.add_argument(
        "--lldp",
        required=True,
        help="LLDP neighbor Excel (.xlsx) converted from JSON",
    )
    parser.add_argument("--out", required=True, help="Output Excel path")
    args = parser.parse_args(argv)

    nce_path = Path(args.nce)
    lldp_path = Path(args.lldp)
    out_path = Path(args.out)
    if not nce_path.is_file():
        raise SystemExit(f"NCE file not found: {nce_path}")
    if not lldp_path.is_file():
        raise SystemExit(f"LLDP file not found: {lldp_path}")

    titles, rows = build_rows(nce_path, lldp_path)
    write_excel(out_path, titles, rows)
    seen = sum(1 for row in rows if row["lldp_neighbor_seen"] == "yes")
    print(f"NCE APs: {len(rows)}")
    print(f"LLDP neighbor seen: {seen}")
    print(f"LLDP neighbor off: {len(rows) - seen}")
    print(f"Wrote: {out_path}")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
