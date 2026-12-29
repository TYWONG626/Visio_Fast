# -*- coding: utf-8 -*-
"""Step 1 — Merge DNAC, NCE, and LLDP into one AP catalog (Visio is not used).

Join keys (any shared key glues records into one AP line)
--------------------------------------------------------
- normalized AP name
- MAC (DNAC uses AP Ethernet MAC first; radio MAC only as fallback)
- IP + MAC together (never IP alone)

Inventory vs name
-----------------
DNAC and NCE are peer controllers for status and MAC. The catalog IP is
DNAC only for a Cisco AP on a Cisco switch, NCE only for a Huawei AP on a
Huawei switch, and LLDP for a cross-vendor pair or a blank same-vendor
controller. When the switch vendor is unknown, the catalog IP is used only
when every source that has an address agrees.
Reachability: cross-vendor → LLDP when present (wire truth). Same-vendor:
both DNAC+NCE → status-first; single controller + confirmed same-family →
source-first (Cisco→DNAC, Huawei→NCE).
Cross-vendor (AP vendor != uplink switch vendor): prefer LLDP system_name
when present — controller hostnames are often wrong on foreign access.
Uplink: a down source's neighbor is not copied when an up source has
one. NCE has no switch port, so an up NCE uses LLDP. A down DNAC CDP
port is not used when LLDP is up, and it is not used when LLDP has no
neighbor either. Otherwise a non-down DNAC CDP wins, else LLDP.
NCE never supplies switch/port. The catalog IP follows the same
reachability rule: a down address is ignored when an up source has one.

CDP is trusted when valid_count == total (>= 1), every neighbor is valid
(not an AP hostname, not Gi0), and they agree on one switch and port.

Output: ../output/01_AP_Source_Catalog.xlsx
"""

from __future__ import annotations

import argparse
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))

from common import (  # noqa: E402
    arbitrate_mac,
    classify_reach_state,
    clean,
    csv_dicts,
    display_name,
    infer_switch_vendor,
    is_lifecycle_tainted,
    is_lldp_ap_neighbor,
    is_nce_ap_device,
    judge_cdp,
    latest_file,
    lldp_ap_vendor,
    looks_like_ap_name,
    normalize_ip,
    normalize_mac,
    normalize_name,
    normalize_switch_key,
    pick_controller_reachability,
    pick_live_uplink,
    sheet_dicts,
    switches_same_chassis,
    topology_class,
    trusted_ap_ip_live,
    trusted_ap_mac,
    vendors_confirmed,
)

OUT = ROOT / "output" / "01_AP_Source_Catalog.xlsx"
DEFAULT_DNAC = ROOT / "data" / "DNAC" / "Devices-10-16-2026.csv"
DEFAULT_NCE = ROOT / "data" / "NCE" / "NCE_AP_with_LLDP.xlsx"
DEFAULT_LLDP = ROOT / "data" / "LLDP" / "LLDP_job_217.xlsx"
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
FILL_YES = PatternFill("solid", fgColor="C6EFCE")
FILL_NO = PatternFill("solid", fgColor="FFC7CE")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")


def _table_rows(path: Path) -> list[dict]:
    """Read a CSV or the first / preferred sheet of an Excel workbook."""
    suffix = path.suffix.casefold()
    if suffix in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
        prefer = ("NCE AP with LLDP", "Catalog", "Sheet1", "NCE")
        sheet = next((name for name in prefer if name in wb.sheetnames), wb.sheetnames[0])
        wb.close()
        return sheet_dicts(path, sheet)
    return csv_dicts(path)


def _dnac_rows(path: Path) -> list[dict]:
    """Read a DNAC Devices CSV, or the first sheet of a DNAC Excel export."""
    suffix = path.suffix.casefold()
    if suffix in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = wb[wb.sheetnames[0]]
            rows = sheet.iter_rows(values_only=True)
            header = [clean(cell) for cell in next(rows, [])]
            out = []
            for row in rows:
                if not row or all(cell is None or clean(cell) == "" for cell in row):
                    continue
                item = {}
                for key, value in zip(header, row):
                    if key:
                        item[key] = value
                out.append(item)
            return out
        finally:
            wb.close()
    return csv_dicts(path)


def load_dnac(path: Path) -> list[dict]:
    out = []
    for row in _dnac_rows(path):
        name = clean(row.get("Device Name") or "")
        family = clean(row.get("Device Family") or "")
        if family and "AP" not in family.upper() and not looks_like_ap_name(name):
            continue
        if not name:
            continue
        cdp = judge_cdp(row.get("AP CDP Neighbors") or "")
        reach = clean(row.get("Reachability") or "")
        tags = clean(row.get("Tags") or "")
        # Wired/chassis MAC matches LLDP chassis_id; radio "MAC Address" does not.
        eth = normalize_mac(row.get("AP Ethernet MAC Address") or "")
        radio = normalize_mac(row.get("MAC Address") or "")
        out.append(
            {
                "ap_name": name,
                "ip": normalize_ip(row.get("IP Address") or ""),
                "mac": eth or radio,
                "mac_kind": "ethernet" if eth else ("radio" if radio else ""),
                "vendor": "Cisco",
                "reachability": reach,
                "status_valid": reach.lower() == "reachable",
                "tags": tags,
                "lifecycle_tainted": is_lifecycle_tainted(tags, name),
                "cdp_class": cdp["cdp_class"],
                "cdp_good": cdp["cdp_good"],
                "switch_name": cdp["switch"],
                "switch_port": cdp["port"],
                "cdp_raw": cdp["raw"],
                "cdp_total": cdp["total"],
                "cdp_valid_count": cdp["valid_count"],
                "cdp_note": cdp["note"],
            }
        )
    return out


def load_lldp(path: Path) -> list[dict]:
    out = []
    for row in sheet_dicts(path, "Neighbors"):
        name = clean(row.get("system_name") or row.get("neighbor_device") or "")
        desc = clean(row.get("system_description") or row.get("lldp_system_description") or "")
        if not name or not is_lldp_ap_neighbor(name, desc):
            continue
        switch = clean(row.get("switch_name") or "")
        port = clean(row.get("local_interface") or "")
        out.append(
            {
                "ap_name": name,
                "ip": normalize_ip(str(row.get("management_ipv4") or "")),
                "mac": normalize_mac(str(row.get("chassis_id") or "")),
                "vendor": lldp_ap_vendor(desc),
                "reachability": "Up",
                "status_valid": True,
                "switch_name": switch,
                "switch_port": port,
                "neighbor_valid": bool(switch and port),
            }
        )
    return out


def load_nce(path: Path) -> list[dict]:
    out = []
    for row in _table_rows(path):
        lower = {clean(k).lower().replace(" ", "_"): v for k, v in row.items()}

        def pick(*keys: str) -> str:
            for key in keys:
                k = key.lower().replace(" ", "_")
                if k in lower and clean(lower[k]):
                    return clean(lower[k])
            for key in keys:
                needle = key.lower().replace(" ", "_")
                for lk, v in lower.items():
                    if needle in lk and clean(v):
                        return clean(v)
            return ""

        name = pick("name", "hostname", "ap_name")
        role = pick("role")
        device_type = pick("device_type")
        if not name:
            continue
        # Hostname APx…, or NCE Role/Device Type marks it as an AP (AirEngine, etc.).
        if not (looks_like_ap_name(name) or is_nce_ap_device(role, device_type)):
            continue
        status = pick("status")
        out.append(
            {
                "ap_name": name,
                "ip": normalize_ip(pick("manage_ip_address", "manage_ip", "ip_address")),
                "mac": normalize_mac(pick("mac_address", "mac")),
                "vendor": "Huawei",
                "reachability": status,
                "status_valid": status.lower() in {"normal", "up", "online", "reachable"},
                "tags": "",
                "lifecycle_tainted": is_lifecycle_tainted("", name),
                "switch_name": "",
                "switch_port": "",
            }
        )
    return out


def _keys(rec: dict) -> set[str]:
    keys = set()
    n = normalize_name(rec.get("ap_name") or "")
    if n:
        keys.add("n:" + n)
    mac = normalize_mac(rec.get("mac") or "")
    if mac:
        keys.add("m:" + mac)
    ip = normalize_ip(rec.get("ip") or "")
    if ip and mac:
        keys.add("im:" + ip + "|" + mac)
    return keys


def _identity_conflict(left: dict, right: dict) -> bool:
    """True when both sides already have IP and/or MAC and they disagree.

    Same name alone must not glue two APs with different non-empty IP/MAC.
    """
    left_mac = normalize_mac(left.get("mac") or "")
    right_mac = normalize_mac(right.get("mac") or "")
    if left_mac and right_mac and left_mac != right_mac:
        return True
    left_ip = normalize_ip(left.get("ip") or "")
    right_ip = normalize_ip(right.get("ip") or "")
    if left_ip and right_ip and left_ip != right_ip:
        return True
    return False


def _cluster_conflicts_with(cluster: dict, rec: dict) -> bool:
    return any(_identity_conflict(existing, rec) for existing in cluster["sources"].values())


def _clusters_conflict(left: dict, right: dict) -> bool:
    for a in left["sources"].values():
        for b in right["sources"].values():
            if _identity_conflict(a, b):
                return True
    return False


def merge(by_source: dict[str, list[dict]]) -> list[dict]:
    clusters: list[dict] = []

    def find(keys, rec):
        for cluster in clusters:
            if not (cluster["keys"] & keys):
                continue
            if _cluster_conflicts_with(cluster, rec):
                continue
            return cluster
        return None

    for source in ("DNAC", "NCE", "LLDP"):
        for rec in by_source.get(source) or []:
            keys = _keys(rec)
            if not keys:
                continue
            cl = find(keys, rec)
            if cl is None:
                cl = {"keys": set(), "sources": {}}
                clusters.append(cl)
            cl["keys"] |= keys
            prev = cl["sources"].get(source)
            if prev is None or (rec.get("status_valid") and not prev.get("status_valid")):
                cl["sources"][source] = rec
    changed = True
    while changed:
        changed = False
        merged = []
        for cl in clusters:
            hit = next(
                (
                    m
                    for m in merged
                    if (m["keys"] & cl["keys"]) and not _clusters_conflict(m, cl)
                ),
                None,
            )
            if hit is None:
                merged.append(cl)
            else:
                hit["keys"] |= cl["keys"]
                for s, rec in cl["sources"].items():
                    hit["sources"].setdefault(s, rec)
                changed = True
        clusters = merged
    return clusters


def decide(srcs: dict) -> dict:
    dnac, nce, lldp = srcs.get("DNAC"), srcs.get("NCE"), srcs.get("LLDP")

    # Tentative inventory. Both DNAC+NCE → do not claim AP vendor until topo is sure.
    if dnac and not nce:
        name, name_src = dnac["ap_name"], "DNAC"
        vendor, vendor_src = "Cisco", "DNAC"
    elif nce and not dnac:
        name, name_src = nce["ap_name"], "NCE"
        vendor, vendor_src = "Huawei", "NCE"
    elif dnac and nce:
        name, name_src = dnac["ap_name"], "DNAC"
        vendor, vendor_src = "", ""
    else:
        name, name_src = lldp["ap_name"], "LLDP"
        # LLDP-only rows still get a vendor from system_description when known.
        vendor = clean((lldp or {}).get("vendor") or "")
        vendor_src = "LLDP" if vendor else ""

    dnac_ip = normalize_ip((dnac or {}).get("ip") or "")
    nce_ip = normalize_ip((nce or {}).get("ip") or "")
    lldp_ip = normalize_ip((lldp or {}).get("ip") or "")
    dnac_mac = normalize_mac((dnac or {}).get("mac") or "")
    nce_mac = normalize_mac((nce or {}).get("mac") or "")
    lldp_mac = normalize_mac((lldp or {}).get("mac") or "")
    mac_verdict = arbitrate_mac(dnac_mac, nce_mac, lldp_mac)

    cdp_good = bool(dnac and dnac.get("cdp_good"))
    lldp_ok = bool(lldp and lldp.get("neighbor_valid"))
    dnac_raw = clean((dnac or {}).get("reachability") or "")
    nce_raw = clean((nce or {}).get("reachability") or "")
    lldp_raw = clean((lldp or {}).get("reachability") or "")
    uplinks: dict[str, tuple[str, str]] = {}
    # MAC verdict "NCE": the wire proves NCE owns this AP, so the DNAC record
    # is old hardware — its CDP neighbor is not a candidate for the port.
    if cdp_good and mac_verdict != "NCE":
        uplinks["DNAC"] = (dnac["switch_name"], dnac["switch_port"])
    if lldp_ok:
        uplinks["LLDP"] = (lldp["switch_name"], lldp["switch_port"])
    # Wire-vs-CDP conflict: when the LLDP neighbor is a different chassis of a
    # different vendor than the CDP neighbor, the CDP record comes from a
    # mixed-age export (e.g. the AP was moved to a Huawei switch but DNAC still
    # shows the old Cisco CDP entry). The wire wins; that CDP port is not a
    # candidate. Same chassis, or only one candidate, keeps the old behavior.
    cdp_wire_conflict = False
    if "DNAC" in uplinks and "LLDP" in uplinks:
        d_sw = uplinks["DNAC"][0]
        l_sw = uplinks["LLDP"][0]
        if d_sw and l_sw and not switches_same_chassis(
            normalize_switch_key(d_sw), normalize_switch_key(l_sw)
        ):
            d_sw_vendor = infer_switch_vendor(d_sw)
            l_sw_vendor = infer_switch_vendor(l_sw)
            if d_sw_vendor and l_sw_vendor and d_sw_vendor != l_sw_vendor:
                uplinks.pop("DNAC")
                cdp_wire_conflict = True
    sw, port, up_src = pick_live_uplink(
        uplinks,
        dnac_status=dnac_raw,
        nce_status=nce_raw,
        lldp_status=lldp_raw,
    )
    dnac_state = classify_reach_state(dnac_raw)
    nce_state = classify_reach_state(nce_raw)
    if nce_state == "up" and dnac_state == "down" and up_src == "LLDP":
        bucket = "NCE_UP_DNAC_DOWN_USE_LLDP"
        note = (
            f"DNAC is {dnac_raw} and NCE is {nce_raw}. "
            "Interface follows the up side: LLDP, because NCE has no switch port."
        )
    elif nce_state == "up" and dnac_state == "down":
        bucket = "NCE_UP_DNAC_DOWN_NO_PORT"
        note = (
            f"DNAC is {dnac_raw} and NCE is {nce_raw}. "
            "NCE is up and LLDP has no neighbor. The down DNAC port is not used."
        )
    elif dnac_state == "up" and nce_state == "down" and up_src == "DNAC":
        bucket = "DNAC_UP_NCE_DOWN_USE_DNAC"
        note = (
            f"DNAC is {dnac_raw} and NCE is {nce_raw}. "
            "Interface follows the up side: DNAC."
        )
    elif dnac_state == "up" and nce_state == "down" and up_src == "LLDP":
        bucket = "DNAC_UP_NCE_DOWN_USE_LLDP"
        note = (
            f"DNAC is {dnac_raw} and NCE is {nce_raw}. "
            "DNAC CDP is not trusted, so the interface is the LLDP neighbor."
        )
    elif dnac_state == "up" and nce_state == "down":
        bucket = "DNAC_UP_NCE_DOWN_NO_PORT"
        note = (
            f"DNAC is {dnac_raw} and NCE is {nce_raw}. "
            "DNAC is up, and neither CDP nor LLDP has an interface."
        )
    elif dnac_state == "down" and up_src == "LLDP":
        bucket = "DNAC_DOWN_USE_LLDP"
        note = (
            f"DNAC is {dnac_raw}. "
            "Interface follows LLDP. The down CDP port is not used."
        )
    elif up_src == "DNAC":
        bucket, note = "DNAC_CDP_GOOD", dnac.get("cdp_note") or "trusted CDP"
    elif up_src == "LLDP":
        if dnac:
            bucket, note = "DNAC_CDP_BAD_USE_LLDP", "inventory DNAC; uplink LLDP"
        elif nce:
            bucket, note = "NCE_INVENTORY_LLDP_UPLINK", "inventory NCE; uplink LLDP"
        else:
            bucket, note = "LLDP_ONLY", "LLDP only"
    elif dnac and dnac_state == "down" and cdp_good:
        bucket = "DNAC_DOWN_PORT_NOT_USED"
        note = (
            f"DNAC is {dnac_raw}. "
            "CDP has a neighbor, but that port is from the down side and LLDP has none, "
            "so no interface is trusted."
        )
    elif dnac:
        bucket, note = "DNAC_CDP_BAD_NO_LLDP", dnac.get("cdp_note") or "CDP not trusted; no LLDP"
    elif nce:
        bucket, note = "NCE_ONLY_NO_UPLINK", "NCE inventory only; no switch/port"
    else:
        bucket, note = "UNKNOWN", "no uplink"
    if cdp_wire_conflict:
        note = (
            (note + "; " if note else "")
            + "CDP switch disagrees with the wire LLDP neighbor — LLDP used "
            "(mixed-age export)"
        )

    sw_vendor = infer_switch_vendor(sw) if sw else ""
    topo = topology_class(vendor, sw_vendor)
    dnac_tainted = bool(dnac and dnac.get("lifecycle_tainted"))
    nce_tainted = bool(nce and nce.get("lifecycle_tainted"))
    # Merged catalog row is tainted when any contributing controller is.
    lifecycle_tainted = dnac_tainted or nce_tainted
    dnac_tags = clean((dnac or {}).get("tags") or "")

    status, status_src, ok = pick_controller_reachability(
        dnac_status=(dnac or {}).get("reachability") or "",
        nce_status=(nce or {}).get("reachability") or "",
        lldp_status=(lldp or {}).get("reachability") or "",
        in_dnac=bool(dnac),
        in_nce=bool(nce),
        in_lldp=bool(lldp),
        ap_vendor=vendor,
        sw_vendor=sw_vendor,
        topology=topo,
        dnac_tainted=dnac_tainted,
        nce_tainted=nce_tainted,
    )
    # Align default name/vendor with the controller that won status when dual-homed
    # and vendors are not confirmed same-family (status-first path).
    if dnac and nce and not vendors_confirmed(vendor, sw_vendor, topo):
        if status_src == "NCE" and nce:
            name, name_src = nce["ap_name"], "NCE"
            vendor, vendor_src = "Huawei", "NCE"
            topo = topology_class(vendor, sw_vendor)
        elif status_src == "DNAC" and dnac:
            name, name_src = dnac["ap_name"], "DNAC"
            vendor, vendor_src = "Cisco", "DNAC"
            topo = topology_class(vendor, sw_vendor)
    elif vendors_confirmed(vendor, sw_vendor, topo):
        if topo == "same_cisco" and dnac:
            name, name_src = dnac["ap_name"], "DNAC"
            vendor, vendor_src = "Cisco", "DNAC"
        elif topo == "same_huawei" and nce:
            name, name_src = nce["ap_name"], "NCE"
            vendor, vendor_src = "Huawei", "NCE"

    # Cross-vendor: trust LLDP advertised name over controller hostname.
    lldp_name = clean((lldp or {}).get("ap_name") or "")
    if topo.startswith("cross_") and lldp_name and name_src != "LLDP":
        if normalize_name(lldp_name) != normalize_name(name):
            note = (note + "; " if note else "") + "cross-vendor name from LLDP"
        name, name_src = lldp_name, "LLDP"

    # Annotate reachability trust choices for the Excel note column.
    dnac_state = clean((dnac or {}).get("reachability") or "")
    nce_state = clean((nce or {}).get("reachability") or "")
    if status_src == "LLDP" and topo.startswith("cross_"):
        note = (note + "; " if note else "") + "cross-vendor reachability from LLDP"
    elif dnac and nce and status_src and not vendors_confirmed(vendor, sw_vendor, topo):
        if (
            status_src == "NCE"
            and classify_reach_state(dnac_state) == "down"
            and classify_reach_state(nce_state) == "up"
        ):
            note = (note + "; " if note else "") + "status-first: NCE up over DNAC down"
        elif (
            status_src == "DNAC"
            and classify_reach_state(nce_state) == "down"
            and classify_reach_state(dnac_state) == "up"
        ):
            note = (note + "; " if note else "") + "status-first: DNAC up over NCE down"
    if dnac and nce and bool(dnac_tainted) != bool(nce_tainted):
        if status_src == "NCE" and dnac_tainted and not nce_tainted:
            note = (
                (note + "; " if note else "")
                + "lifecycle: prefer NCE over DNAC Under Maintenance/decom"
            )
        elif status_src == "DNAC" and nce_tainted and not dnac_tainted:
            note = (
                (note + "; " if note else "")
                + "lifecycle: prefer DNAC over NCE Under Maintenance/decom"
            )

    # LLDP vendor fill-in when controllers left vendor blank (LLDP-only, or
    # dual-homed before topology settled).
    if not vendor and lldp:
        lv = clean(lldp.get("vendor") or "")
        if lv:
            vendor, vendor_src = lv, "LLDP"
            topo = topology_class(vendor, sw_vendor)

    # MAC verdict overrides the status/vendor heuristics: the wire MAC proves
    # which controller owns the physical AP. The other controller's record is
    # old hardware and must not feed trusted IP — but DNAC_ip / NCE_ip columns
    # always keep the raw controller values so people can still see what each
    # side said (e.g. DNAC 10.247.36.35 vs NCE/LLDP 10.247.36.65).
    trust_dnac_ip, trust_nce_ip = dnac_ip, nce_ip
    trust_dnac_raw, trust_nce_raw = dnac_raw, nce_raw
    if mac_verdict == "NCE" and nce:
        name, name_src = nce["ap_name"], "NCE"
        vendor, vendor_src = "Huawei", "LLDP MAC"
        topo = topology_class(vendor, sw_vendor)
        status = clean(nce.get("reachability") or status)
        status_src, ok = "NCE", bool(nce.get("status_valid"))
        trust_dnac_ip, trust_dnac_raw = "", ""
        note = (
            (note + "; " if note else "")
            + "MAC verified: wire MAC = NCE MAC; the DNAC record is old hardware "
            "(DNAC_ip kept for audit, excluded from trusted IP)"
        )
    elif mac_verdict == "DNAC" and dnac:
        name, name_src = dnac["ap_name"], "DNAC"
        vendor, vendor_src = "Cisco", "LLDP MAC"
        topo = topology_class(vendor, sw_vendor)
        status = clean(dnac.get("reachability") or status)
        status_src, ok = "DNAC", bool(dnac.get("status_valid"))
        trust_nce_ip, trust_nce_raw = "", ""
        note = (
            (note + "; " if note else "")
            + "MAC verified: wire MAC = DNAC MAC; the NCE record is old hardware "
            "(NCE_ip kept for audit, excluded from trusted IP)"
        )
    elif mac_verdict == "MISMATCH":
        note = (
            (note + "; " if note else "")
            + "wire MAC matches neither controller MAC — possible replacement; "
            "do not auto-trust"
        )

    ip, ip_src = trusted_ap_ip_live(
        vendor,
        sw_vendor,
        trust_dnac_ip,
        trust_nce_ip,
        lldp_ip,
        trust_dnac_raw,
        trust_nce_raw,
        lldp_raw,
    )
    mac, mac_src = trusted_ap_mac(vendor, sw_vendor, dnac_mac, nce_mac, lldp_mac)
    present = "+".join(s for s in ("DNAC", "NCE", "LLDP") if s in srcs)
    return {
        "ap_name": display_name(name),
        "name_source": name_src,
        # Raw per-source names. When DNAC and NCE record the same physical AP
        # under names that are not exactly the same, the alternates stay
        # available here so step 03 pairing can still recognise the AP.
        "DNAC_name": clean((dnac or {}).get("ap_name") or ""),
        "NCE_name": clean((nce or {}).get("ap_name") or ""),
        "LLDP_name": clean((lldp or {}).get("ap_name") or ""),
        "ap_vendor": vendor,
        "vendor_source": vendor_src,
        "in_DNAC": "yes" if dnac else "no",
        "in_NCE": "yes" if nce else "no",
        "in_LLDP": "yes" if lldp else "no",
        "sources_present": present,
        "ip": ip,
        "ip_source": ip_src,
        "mac": mac,
        "mac_source": mac_src,
        "DNAC_ip": dnac_ip,
        "NCE_ip": nce_ip,
        "LLDP_ip": lldp_ip,
        "DNAC_mac": dnac_mac,
        "NCE_mac": nce_mac,
        "LLDP_mac": lldp_mac,
        "mac_verdict": mac_verdict,
        "reachability": status,
        "status_source": status_src,
        "status_valid": "yes" if ok else "no",  # ok = chosen controller reports up/normal
        "trusted_switch": sw,
        "trusted_port": port,
        "uplink_source": up_src,
        "uplink_note": note,
        "switch_vendor": sw_vendor,
        "topology_class": topo,
        "trust_bucket": bucket,
        "cdp_class": (dnac or {}).get("cdp_class") or "",
        "cdp_good": "yes" if cdp_good else ("no" if dnac else ""),
        "cdp_total": (dnac or {}).get("cdp_total", ""),
        "cdp_valid_count": (dnac or {}).get("cdp_valid_count", ""),
        "cdp_note": (dnac or {}).get("cdp_note") or "",
        "cdp_raw": (dnac or {}).get("cdp_raw") or "",
        "DNAC_status": (dnac or {}).get("reachability") or "",
        "NCE_status": (nce or {}).get("reachability") or "",
        "LLDP_status": (lldp or {}).get("reachability") or "",
        "DNAC_switch": (dnac or {}).get("switch_name") or "",
        "DNAC_port": (dnac or {}).get("switch_port") or "",
        "LLDP_switch": (lldp or {}).get("switch_name") or "",
        "LLDP_port": (lldp or {}).get("switch_port") or "",
        "DNAC_tags": dnac_tags,
        "lifecycle_tainted": "yes" if lifecycle_tainted else "no",
        "DNAC_lifecycle_tainted": "yes" if dnac_tainted else ("no" if dnac else ""),
        "NCE_lifecycle_tainted": "yes" if nce_tainted else ("no" if nce else ""),
        # Filled by annotate_review_links after all rows exist.
        "identity_class": "ok",
        "review_tag": "",
        "same_name_group": "",
        "related_ap_names": "",
        "needs_person": "no",
    }


def _row_ips(row: dict) -> set[str]:
    return {
        normalize_ip(row.get(key) or "")
        for key in ("ip", "DNAC_ip", "NCE_ip", "LLDP_ip")
        if normalize_ip(row.get(key) or "")
    }


def _row_macs(row: dict) -> set[str]:
    return {
        normalize_mac(row.get(key) or "")
        for key in ("mac", "DNAC_mac", "NCE_mac", "LLDP_mac")
        if normalize_mac(row.get(key) or "")
    }


def annotate_review_links(rows: list[dict]) -> None:
    """Tag catalog siblings that share a name or IP but are not one AP.

    Used when identity split keeps two rows (e.g. DNAC Drawing_Offi at
    10.247.36.35 and NCE+LLDP Drawing_Offi at 10.247.36.65). Never deletes.

    Classes:
    - split_out_name_ip_mac_conflict: same name, different IP/MAC
    - same_name_ap_needs_person / same_ip_related / same_name_related: weaker links
    """
    n = len(rows)
    groups: dict[int, set[int]] = {i: {i} for i in range(n)}

    def unite(i: int, j: int) -> None:
        if i == j:
            return
        left, right = groups[i], groups[j]
        if left is right:
            return
        left |= right
        for k in list(right):
            groups[k] = left

    by_name: dict[str, list[int]] = {}
    by_ip: dict[str, list[int]] = {}
    for i, row in enumerate(rows):
        key = normalize_name(row.get("ap_name") or "")
        if key:
            by_name.setdefault(key, []).append(i)
        for ip in _row_ips(row):
            by_ip.setdefault(ip, []).append(i)

    for indexes in by_name.values():
        for j in range(1, len(indexes)):
            unite(indexes[0], indexes[j])
    for indexes in by_ip.values():
        for j in range(1, len(indexes)):
            unite(indexes[0], indexes[j])

    seen: set[int] = set()
    for i in range(n):
        members = sorted(groups[i])
        marker = id(groups[i])
        if marker in seen:
            continue
        seen.add(marker)
        if len(members) < 2:
            continue

        labels = []
        for k in members:
            ap = clean(rows[k].get("ap_name") or "")
            src = clean(rows[k].get("sources_present") or "") or "?"
            labels.append(f"{ap} [{src}]")
        primary = max(
            members,
            key=lambda k: (
                1 if rows[k].get("status_valid") == "yes" else 0,
                1 if rows[k].get("in_NCE") == "yes" else 0,
                1 if rows[k].get("in_LLDP") == "yes" else 0,
                1 if rows[k].get("in_DNAC") == "yes" else 0,
                len(clean(rows[k].get("sources_present") or "")),
            ),
        )
        group_label = clean(rows[primary].get("ap_name") or "") or labels[0]
        related = " | ".join(labels)

        member_ips = [_row_ips(rows[k]) for k in members]
        member_macs = [_row_macs(rows[k]) for k in members]
        norms = [normalize_name(rows[k].get("ap_name") or "") for k in members]
        same_name_pair = any(
            norms[x] and norms[x] == norms[y]
            for x in range(len(members))
            for y in range(x + 1, len(members))
        )
        any_ip_conflict = any(
            member_ips[x] and member_ips[y] and member_ips[x].isdisjoint(member_ips[y])
            for x in range(len(members))
            for y in range(x + 1, len(members))
        )
        any_mac_conflict = any(
            member_macs[x] and member_macs[y] and member_macs[x].isdisjoint(member_macs[y])
            for x in range(len(members))
            for y in range(x + 1, len(members))
        )
        any_ip_shared = any(
            bool(member_ips[x] & member_ips[y])
            for x in range(len(members))
            for y in range(x + 1, len(members))
        )

        def _src_set(row: dict) -> set[str]:
            out: set[str] = set()
            if row.get("in_DNAC") == "yes":
                out.add("DNAC")
            if row.get("in_NCE") == "yes":
                out.add("NCE")
            if row.get("in_LLDP") == "yes":
                out.add("LLDP")
            return out

        shared_sources: set[str] = set()
        for x in range(len(members)):
            for y in range(x + 1, len(members)):
                shared_sources |= _src_set(rows[members[x]]) & _src_set(rows[members[y]])

        for k in members:
            row = rows[k]
            invalid = bool(
                clean(row.get("cdp_class") or "").upper().startswith("BAD")
                or (row.get("in_DNAC") == "yes" and row.get("cdp_good") == "no")
            )
            unreachable = clean(row.get("DNAC_status") or "").lower() == "unreachable" or (
                row.get("status_valid") == "no"
            )
            if same_name_pair and (any_ip_conflict or any_mac_conflict):
                if shared_sources:
                    # e.g. two DNAC records under the same hostname (Decom + live).
                    src_label = "+".join(sorted(shared_sources))
                    row["identity_class"] = "same_source_name_conflict"
                    row["review_tag"] = (
                        f"SAME-SOURCE REPEAT ({src_label}): same name as "
                        f"[{group_label}] but IP/MAC differ inside {src_label}. "
                        f"Related: {related}"
                    )
                else:
                    row["identity_class"] = "split_out_name_ip_mac_conflict"
                    row["review_tag"] = (
                        f"SPLIT OUT: same name as [{group_label}] but IP/MAC differ. "
                        f"Do not treat as one AP. Related: {related}"
                    )
                row["needs_person"] = "yes"
            elif any_ip_shared and (invalid or unreachable):
                row["identity_class"] = "same_name_ap_needs_person"
                row["review_tag"] = (
                    f"SAME-NAME / SAME-IP AP (needs person): keep this record. "
                    f"IP aligns with [{group_label}]; neighbor/CDP not trusted. "
                    f"Related: {related}"
                )
                row["needs_person"] = "yes"
            elif any_ip_shared:
                row["identity_class"] = "same_ip_related"
                row["review_tag"] = (
                    f"Related by same IP to [{group_label}]. Related: {related}"
                )
                row["needs_person"] = "yes"
            elif same_name_pair:
                row["identity_class"] = "same_name_related"
                row["review_tag"] = (
                    f"Related by same name to [{group_label}]. Related: {related}"
                )
                row["needs_person"] = "yes"
            else:
                continue
            row["same_name_group"] = group_label
            row["related_ap_names"] = related


def _header(ws, cols):
    for i, name in enumerate(cols, 1):
        cell = ws.cell(1, i, name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def _fit(ws, cols):
    for i, name in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(42, len(name) + 2))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(1, ws.max_row)}"


def write_book(path: Path, rows: list[dict], meta: dict) -> Path:
    wb = Workbook()
    s = wb.active
    s.title = "Summary"
    s["A1"] = "01 AP Source Catalog — DNAC and NCE above LLDP (Visio not used)"
    s["A1"].font = BOLD
    s["A2"] = f"Built: {meta['stamp']}"
    s["A3"] = f"DNAC: {meta['dnac']}"
    s["A4"] = f"NCE:  {meta['nce']}"
    s["A5"] = f"LLDP: {meta['lldp']}"
    s["A6"] = (
        "Export dates — DNAC: {dnac_d}  NCE: {nce_d}  LLDP: {lldp_d}"
        + ("  (LLDP JSON {lldp_at})".format(lldp_at=meta.get("lldp_exported_at", "")) if meta.get("lldp_exported_at") else "")
    ).format(
        dnac_d=meta.get("dnac_export_date") or "?",
        nce_d=meta.get("nce_export_date") or "?",
        lldp_d=meta.get("lldp_export_date") or "?",
    )
    s["A7"] = (
        "Join: name / ethernet MAC / IP+MAC. Reachability: cross-vendor → LLDP; "
        "same-vendor → DNAC/NCE (status-first if both). "
        "Cross-vendor name: LLDP. Uplink and IP: up sources only when one side is down; a down CDP port or down IP is not copied. "
        "MAC verdict: when both controllers carry the same name, the wire MAC (LLDP) proves which record is live; the other is excluded. A wire MAC that matches no controller blocks all trust. "
        "Same name with different IP/MAC stays as separate rows (identity_class=split_out_name_ip_mac_conflict)."
    )
    s["A7"].fill = FILL_NOTE
    items = [
        ("Catalog rows", len(rows)),
        ("Unique APs", len({str(r.get("ap_name") or "").strip() for r in rows if str(r.get("ap_name") or "").strip()})),
        ("in DNAC", sum(1 for r in rows if r["in_DNAC"] == "yes")),
        ("in NCE", sum(1 for r in rows if r["in_NCE"] == "yes")),
        ("in LLDP", sum(1 for r in rows if r["in_LLDP"] == "yes")),
        ("uplink DNAC", sum(1 for r in rows if r["uplink_source"] == "DNAC")),
        ("uplink LLDP", sum(1 for r in rows if r["uplink_source"] == "LLDP")),
        ("uplink none", sum(1 for r in rows if not r["uplink_source"])),
        (
            "split out (same name, IP/MAC differ)",
            sum(
                1
                for r in rows
                if r.get("identity_class") == "split_out_name_ip_mac_conflict"
            ),
        ),
    ]
    for i, (k, v) in enumerate(items, 9):
        s.cell(i, 1, k)
        s.cell(i, 2, v)
    s.column_dimensions["A"].width = 78
    s.column_dimensions["B"].width = 14

    cols = [
        "ap_name", "name_source", "DNAC_name", "NCE_name", "LLDP_name",
        "ap_vendor", "vendor_source",
        "in_DNAC", "in_NCE", "in_LLDP", "sources_present",
        "ip", "ip_source", "mac", "mac_source",
        "DNAC_ip", "NCE_ip", "LLDP_ip", "DNAC_mac", "NCE_mac", "LLDP_mac", "mac_verdict",
        "reachability", "status_source", "status_valid",
        "trusted_switch", "trusted_port", "uplink_source", "uplink_note",
        "switch_vendor", "topology_class",
        "trust_bucket", "cdp_class", "cdp_good", "cdp_total", "cdp_valid_count", "cdp_note",
        "DNAC_status", "NCE_status", "LLDP_status",
        "DNAC_tags", "lifecycle_tainted", "DNAC_lifecycle_tainted", "NCE_lifecycle_tainted",
        "identity_class", "needs_person", "same_name_group", "related_ap_names", "review_tag",
        "DNAC_switch", "DNAC_port", "LLDP_switch", "LLDP_port", "cdp_raw",
    ]
    ws = wb.create_sheet("Catalog", 1)
    _header(ws, cols)
    for ri, item in enumerate(rows, 2):
        for ci, col in enumerate(cols, 1):
            cell = ws.cell(ri, ci, item.get(col, ""))
            if col.startswith("in_") and item.get(col) == "yes":
                cell.fill = FILL_YES
            elif col.startswith("in_") and item.get(col) == "no":
                cell.fill = FILL_NO
            elif col == "uplink_source" and not item.get(col):
                cell.fill = FILL_WARN
            elif col == "needs_person" and item.get(col) == "yes":
                cell.fill = FILL_WARN
            elif col == "identity_class" and item.get(col) not in ("", "ok"):
                cell.fill = FILL_WARN
            elif col.endswith("_source") and item.get(col):
                cell.fill = FILL_NOTE
    _fit(ws, cols)
    ws.column_dimensions["A"].width = 42

    # Presence sheet so step 03/04 can read trusted uplink columns
    pcols = [
        "ap_name", "DNAC_name", "NCE_name", "LLDP_name",
        "ip_candidates", "mac_candidates",
        "in_DNAC", "DNAC_status", "DNAC_switch", "DNAC_port", "DNAC_neighbor_valid", "DNAC_neighbor_note",
        "in_LLDP", "LLDP_status", "LLDP_switch", "LLDP_port", "LLDP_neighbor_valid",
        "in_NCE", "NCE_status", "NCE_switch", "NCE_port",
        "in_PortConfig", "sources_present",
        "trusted_switch", "trusted_port", "uplink_from", "uplink_confidence",
        "ap_vendor", "switch_vendor", "topology_class", "trust_bucket",
        "reachability", "status_from", "status_valid",
        "DNAC_tags", "lifecycle_tainted", "DNAC_lifecycle_tainted", "NCE_lifecycle_tainted",
        "identity_class", "needs_person", "same_name_group", "related_ap_names", "review_tag",
    ]
    wp = wb.create_sheet("Presence", 2)
    _header(wp, pcols)
    for ri, item in enumerate(rows, 2):
        mapped = {
            "ap_name": item["ap_name"],
            "DNAC_name": item.get("DNAC_name") or "",
            "NCE_name": item.get("NCE_name") or "",
            "LLDP_name": item.get("LLDP_name") or "",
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
            "LLDP_neighbor_valid": "yes" if item["LLDP_switch"] else ("no" if item["in_LLDP"] == "yes" else ""),
            "in_NCE": item["in_NCE"],
            "NCE_status": item["NCE_status"],
            "NCE_switch": "",
            "NCE_port": "",
            "in_PortConfig": "no",
            "sources_present": item["sources_present"],
            "trusted_switch": item["trusted_switch"],
            "trusted_port": item["trusted_port"],
            "uplink_from": item["uplink_source"],
            "uplink_confidence": "high" if item["uplink_source"] else "none",
            "ap_vendor": item["ap_vendor"],
            "switch_vendor": item["switch_vendor"],
            "topology_class": item.get("topology_class") or "",
            "trust_bucket": item["trust_bucket"],
            "reachability": item["reachability"],
            "status_from": item["status_source"],
            "status_valid": item.get("status_valid") or "",
            "DNAC_tags": item.get("DNAC_tags") or "",
            "lifecycle_tainted": item.get("lifecycle_tainted") or "no",
            "DNAC_lifecycle_tainted": item.get("DNAC_lifecycle_tainted") or "",
            "NCE_lifecycle_tainted": item.get("NCE_lifecycle_tainted") or "",
            "identity_class": item.get("identity_class") or "ok",
            "needs_person": item.get("needs_person") or "no",
            "same_name_group": item.get("same_name_group") or "",
            "related_ap_names": item.get("related_ap_names") or "",
            "review_tag": item.get("review_tag") or "",
        }
        for ci, col in enumerate(pcols, 1):
            wp.cell(ri, ci, mapped.get(col, ""))
    _fit(wp, pcols)

    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}")
        wb.save(alt)
        print(f"Excel locked; saved {alt.name}")
        return alt


def _resolve_input(explicit: str | None, default: Path | None, folder: Path, patterns: list[str]) -> Path | None:
    """Explicit path, otherwise the newest file in the folder, otherwise the default."""
    if explicit:
        path = Path(explicit)
        return path if path.is_file() else None
    found = latest_file(folder, patterns)
    if found is not None:
        return found
    if default is not None and default.is_file():
        return default
    return None


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", default=str(ROOT))
    parser.add_argument("--out", default=str(OUT))
    parser.add_argument("--dnac", default="", help="DNAC Devices CSV (default: newest *.csv in data/DNAC)")
    parser.add_argument("--nce", default="", help="NCE CSV or Excel (default: newest file in data/NCE)")
    parser.add_argument("--lldp", default="", help="LLDP neighbors Excel (default: newest LLDP_job_*.xlsx in data/LLDP)")
    parser.add_argument(
        "--no-by-date",
        action="store_true",
        help="Do not resolve inputs from data/by_date (use data/DNAC, NCE, LLDP instead)",
    )
    args = parser.parse_args(argv)
    data = Path(args.root) / "data"
    lib = ROOT / "lib"
    if str(lib) not in sys.path:
        sys.path.insert(0, str(lib))

    explicit = bool(args.dnac or args.nce or args.lldp)
    by_date_root = data / "by_date"
    by_date_resolution: dict = {}
    dnac_p = nce_p = lldp_p = None

    if not args.no_by_date and not explicit and by_date_root.is_dir():
        from resolve_by_date_inputs import resolve_controller_inputs

        resolved = resolve_controller_inputs(by_date_root)
        for note in resolved.notes:
            print(f"  by_date: {note}")
        dnac_p = resolved.dnac.path
        nce_p = resolved.nce.path
        lldp_p = resolved.lldp.path
        by_date_resolution = {
            "DNAC": {"by_date_folder": resolved.dnac.by_date_folder},
            "NCE": {"by_date_folder": resolved.nce.by_date_folder},
            "LLDP": {"by_date_folder": resolved.lldp.by_date_folder},
            "notes": resolved.notes,
        }

    if dnac_p is None:
        dnac_p = _resolve_input(args.dnac or None, DEFAULT_DNAC, data / "DNAC", ["*.csv"])
    if nce_p is None:
        nce_p = _resolve_input(args.nce or None, DEFAULT_NCE, data / "NCE", ["*.xlsx", "*.csv"])
    if lldp_p is None:
        lldp_p = _resolve_input(args.lldp or None, DEFAULT_LLDP, data / "LLDP", ["LLDP_job_*.xlsx"])
    for label, path in (("DNAC", dnac_p), ("NCE", nce_p), ("LLDP", lldp_p)):
        if path is None:
            print(f"Missing {label} input file")
            return 1
    from source_files import source_upload_error

    source_error = source_upload_error(Path(dnac_p), Path(nce_p), Path(lldp_p))
    if source_error:
        print(source_error)
        return 1
    from source_manifest import build_source_manifest, write_source_manifest

    manifest = build_source_manifest(
        dnac_p, nce_p, lldp_p, by_date_resolution=by_date_resolution or None
    )
    out_path = Path(args.out)
    manifest_path = write_source_manifest(out_path.parent, manifest)
    results_dir = ROOT / "Results"
    if results_dir.resolve() != out_path.parent.resolve():
        write_source_manifest(results_dir, manifest)

    print("01 Build AP source catalog")
    print(f"  DNAC {dnac_p}\n  NCE  {nce_p}\n  LLDP {lldp_p}")
    print(f"  Manifest {manifest_path}")
    print(f"  Export day  {manifest.get('primary_export_day') or manifest.get('controller_day')}")
    if manifest.get("mixed_export_sources"):
        print("  Mixed export ages (see manifest export_dates)")
    lldp_meta = manifest.get("LLDP") or {}
    if lldp_meta.get("exported_at"):
        print(f"  LLDP exported_at {lldp_meta.get('exported_at')}")
    print("01 reading DNAC")
    by = {
        "DNAC": load_dnac(dnac_p),
    }
    print(f"01 reading NCE ({len(by['DNAC'])} DNAC APs loaded)")
    by["NCE"] = load_nce(nce_p)
    print(f"01 reading LLDP ({len(by['NCE'])} NCE APs loaded)")
    by["LLDP"] = load_lldp(lldp_p)
    print(f"  loaded DNAC={len(by['DNAC'])} NCE={len(by['NCE'])} LLDP={len(by['LLDP'])}")
    print("01 merging DNAC, NCE, and LLDP into one catalog")
    rows = [decide(c["sources"]) for c in merge(by)]
    rows.sort(key=lambda r: normalize_name(r["ap_name"]))
    annotate_review_links(rows)
    saved = write_book(
        Path(args.out),
        rows,
        {
            "stamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "dnac": str(dnac_p or ""),
            "nce": str(nce_p or ""),
            "lldp": str(lldp_p or ""),
            "manifest": str(manifest_path),
            "dnac_export_date": (manifest.get("DNAC") or {}).get("export_date", ""),
            "nce_export_date": (manifest.get("NCE") or {}).get("export_date", ""),
            "lldp_export_date": (manifest.get("LLDP") or {}).get("export_date", ""),
            "lldp_exported_at": (manifest.get("LLDP") or {}).get("exported_at", ""),
            "primary_export_day": manifest.get("primary_export_day") or "",
            "mixed_export_sources": manifest.get("mixed_export_sources"),
        },
    )
    print(f"  APs {len(rows)} uplink {dict(Counter(r['uplink_source'] or 'none' for r in rows))}")
    print(f"Wrote {saved}")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
