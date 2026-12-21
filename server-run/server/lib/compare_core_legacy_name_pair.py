# -*- coding: utf-8 -*-
# FROZEN SNAPSHOT (name-only pairing, before vendor-aware Visio pairing).
# Do not edit for new features. To restore old step-03 behaviour, run:
#   python scripts\03_compare_catalog_to_visio_legacy_name_pair.py
# or pass --legacy-name-pair on the current 03 script.
# =============================================================================
# PORTABLE PATHS — edit these if you move this Test folder to another PC/path
# =============================================================================
# Most paths are relative to HERE (this file's folder = the Test folder).
# After copying the whole Test folder elsewhere, keep this layout beside this .py:
#   Visio.xlsx                              ← from Visio.py
#   AP_Source_Monitor.xlsx                  ← from Monitor_AP_Sources.py
#   CDN(all have vsdx)/                     ← Visio drawings (optional apply path)
#   Aspose.License.txt                       ← Aspose license (DEFAULT_LICENSE)
#   Correct_Visio_Information_Compare_Monitor.xlsx  ← compare output
# This file is standalone (does not import Compare_DNAC_VISIO.py).
# =============================================================================
"""Compare_DNAC_VISIO_Monitor — Visio Excel vs AP_Source_Monitor.xlsx (hard + soft).

Hard: exclusive 1:1 pairing when >=4/5 AP name elements match (ST1≡SWS).
Soft (unpaired / red only, Path A): may fill recommend_visio_ap_name /
recommend_visio_port without hard-pairing.

Inventory is AP_Source_Monitor.xlsx (Presence sheet), not FINAL AP LIST.
Switch/port used only when DNAC/LLDP neighbor_valid is yes.
Unpaired sheet includes which source(s) each AP came from
(DNAC / LLDP / NCE / PortConfig).

Defaults (Test folder)
----------------------
  Visio Excel : Visio.xlsx
  Monitor     : AP_Source_Monitor.xlsx
  CDN folder  : CDN(all have vsdx)
  License     : Aspose.License.txt (same folder)
  Output      : Correct_Visio_Information_Compare_Monitor.xlsx

Usage
-----
  python Compare_DNAC_VISIO_Monitor.py
  python Compare_DNAC_VISIO_Monitor.py --visio Visio.xlsx --monitor AP_Source_Monitor.xlsx
  python Compare_DNAC_VISIO_Monitor.py --self-check
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
_SCRIPTS = ROOT / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import pick_controller_reachability  # noqa: E402

DEFAULT_CDN_TEST = ROOT / "work" / "CDN"
DEFAULT_LICENSE = ROOT / "Aspose.License.txt"

COMPARE_SHEETS = [
    "AP Source Monitor",
]
MONITOR_SHEET_NAME = "AP Source Monitor"
MONITOR_DIR = HERE / "DNAC_LLDP_NCE_PortConfig(Data monitering)"
SOURCE_FLAGS = ("DNAC", "LLDP", "NCE", "PortConfig")
NO_REACH_INFO = "no such information"

DNAC_AP = "Device name (DNAC / LLDP)"
MAP_AP = "Hostname (Map)"
SOLAR_AP = "Interface description (SolarWinds)"
DNAC_SW = "Access switch (DNAC / LLDP)"
DNAC_PORT = "Access port (DNAC / LLDP)"
SOLAR_SW = "Switch (SolarWinds)"
SOLAR_PORT = "Interface (SolarWinds)"
MAP_PORT = "Port (Map)"

ALL_SAME = "100% same (AP+switch+port)"
AP_OK_PARTIAL = "AP matched; switch/port differ"
AP_LIKELY = "AP very likely; check switch/port"
DIFF = "not the same"
NO_DNAC = "no DNAC name"

# AP pairing uses structured 5-element compare (not SequenceMatcher).
# Exact / 5-of-5 → 1.0 (or 0.99 when only ST1↔SWS site alias differs).
# 4-of-5 → PAIR_LIKELY_SCORE (yellow). Below 4 matching elements → no pair.
PAIR_MIN = 0.90
PAIR_LIKELY_SCORE = 0.95
PAIR_SITE_ALIAS_SCORE = 0.99
SWITCH_LIKELY_MIN = 0.92
# Approved exception (the ONLY site-specific rule): ST1 and SWS are the old
# and new names of the same physical site.
SITE_ALIASES = {"ST1": "ST1_SWS", "SWS": "ST1_SWS"}

FILL_EXACT = PatternFill("solid", fgColor="C6EFCE")
FILL_LIKELY = PatternFill("solid", fgColor="FFEB9C")
FILL_PARTIAL = PatternFill("solid", fgColor="FCE4D6")
FILL_DIFF = PatternFill("solid", fgColor="FFC7CE")
FILL_HEADER = PatternFill("solid", fgColor="D9D9D9")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")
BOLD = Font(bold=True)

PORT_TYPE_ALIASES: list[tuple[str, str]] = [
    ("TWENTYFIVEGIGABITETHERNET", "TWE"),
    ("TWENTYFIVEGIGE", "TWE"),
    ("TWOGIGABITETHERNET", "TW"),
    ("TENGIGABITETHERNET", "TE"),
    ("TEN-GIGABITETHERNET", "TE"),
    ("FIVEGIGABITETHERNET", "FI"),
    ("FIVEGIGE", "FI"),
    ("FIVEGE", "FI"),
    ("XGIGABITETHERNET", "XGE"),
    ("APPGIGABITETHERNET", "AP"),
    ("GIGABITETHERNET", "GE"),
    ("FASTETHERNET", "FA"),
    ("MULTIGE", "MU"),
    ("100GIGABITETHERNET", "100GE"),
    ("40GIGABITETHERNET", "40GE"),
    ("25GIGABITETHERNET", "25GE"),
    ("10GIGABITETHERNET", "10GE"),
    ("100GE", "100GE"),
    ("40GE", "40GE"),
    ("25GE", "25GE"),
    ("10GE", "10GE"),
    ("TWOGE", "TW"),
    ("TWE", "TWE"),
    ("XGE", "XGE"),
    ("MU", "MU"),
    ("FI", "FI"),
    ("TW", "TW"),
    ("TE", "TE"),
    ("TEN", "TE"),
    ("GE", "GE"),
    ("GI", "GE"),
    ("FA", "FA"),
    ("AP", "AP"),
]

REC_AP_PREFIX = "Update Visio AP name to match DNAC: "
REC_PORT_UPDATE_PREFIX = "Update Visio port to: "
REC_PORT_ADD_PREFIX = "Add Visio port: "


# ---------------------------------------------------------------------------
# Basics / paths
# ---------------------------------------------------------------------------

def _pick_existing(candidates: list[Path]) -> Path | None:
    for path in candidates:
        if path.exists():
            return path
    return None


def default_visio_xlsx() -> Path:
    found = _pick_existing(
        [
            HERE / "Visio.xlsx",
            HERE / "FINAL_Visio_AP_Interface_Link_better_with_potential_AP_noise_cut.xlsx",
            *sorted(HERE.glob("Visio*.xlsx")),
            *sorted(HERE.glob("FINAL_Visio_AP_Interface_Link*.xlsx")),
        ]
    )
    return found or (HERE / "Visio.xlsx")


def default_final_xlsx() -> Path:
    """Compatibility alias — monitor workbook is the inventory source."""
    return default_monitor_xlsx()


def default_monitor_xlsx() -> Path:
    preferred: list[Path] = [
        HERE / "AP_Source_Monitor.xlsx",
        MONITOR_DIR / "AP_Source_Monitor.xlsx",
    ]
    preferred.extend(sorted(HERE.glob("AP_Source_Monitor*.xlsx")))
    if MONITOR_DIR.is_dir():
        preferred.extend(sorted(MONITOR_DIR.glob("AP_Source_Monitor*.xlsx")))
    return _pick_existing(preferred) or (HERE / "AP_Source_Monitor.xlsx")


def default_out_xlsx() -> Path:
    return HERE / "Correct_Visio_Information_Compare_Monitor.xlsx"




def clean(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def display_name(name: str) -> str:
    text = clean(name)
    text = re.sub(r"\s*([/_-])\s*", r"\1", text)
    text = re.sub(r"(?i)AP\s+(\d)", r"AP\1", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_name(name: str) -> str:
    text = display_name(name)
    text = re.sub(r"\b\d{1,3}(?:\.\d{1,3}){3}\b", "", text)
    text = text.upper().replace(" ", "")
    text = re.sub(r"[/_-]+", "-", text)
    return text.strip("-")


def normalize_switch(name: str) -> str:
    key = normalize_name(name)
    if not key:
        return ""
    key = re.sub(
        r"-(?:C\d{4}[A-Z0-9]*|S\d{4}[A-Z0-9]*|C9200[A-Z0-9]*|C2960[A-Z0-9]*|"
        r"C3650[A-Z0-9]*|C9300[A-Z0-9]*|S5755[A-Z0-9]*|PSL|LPS)$",
        "",
        key,
    )
    return key.strip("-")


def _port_body(port: str) -> str:
    text = clean(port).upper().replace(" ", "")
    if not text:
        return ""
    return re.split(r"[\(\[]", text, maxsplit=1)[0]


def parse_port(port: str) -> tuple[str, str]:
    text = _port_body(port)
    if not text:
        return "", ""
    for long, short in PORT_TYPE_ALIASES:
        if not text.startswith(long):
            continue
        rest = text[len(long) :]
        if rest == "" or rest[0].isdigit() or rest[0] in "/-":
            numbers = rest.lstrip("/-").replace("-", "/")
            numbers = re.sub(r"/+", "/", numbers).strip("/")
            return short, numbers
    match = re.match(r"^([A-Z]+?)(\d.*)$", text)
    if match:
        numbers = match.group(2).replace("-", "/")
        numbers = re.sub(r"/+", "/", numbers).strip("/")
        return match.group(1), numbers
    return text, ""


def normalize_port(port: str) -> str:
    kind, numbers = parse_port(port)
    if not kind and not numbers:
        return ""
    if not numbers:
        return kind
    return f"{kind}{numbers.replace('/', '-')}"


def to_visio_port_style(port: str) -> str:
    kind, numbers = parse_port(port)
    if not kind:
        return clean(port)
    if not numbers:
        return kind
    return f"{kind}{numbers}"


def _norm_token(text: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "", (text or "").upper())


def _site_key(site: str) -> str:
    key = _norm_token(site)
    return SITE_ALIASES.get(key, key)


def _split_ap_tail(segment: str) -> tuple[str, str]:
    """Split 'AP7-Near_SPD03_10' / 'AP_Pantry' into (ap_num, description)."""
    seg = (segment or "").strip()
    match = re.match(r"(?i)^AP[_\s-]*(\d+)\s*[-_]?\s*(.*)$", seg)
    if match:
        return match.group(1), match.group(2).strip("-_")
    match = re.match(r"(?i)^AP[_\s-]*(.+)$", seg)
    if match:
        return "", match.group(1).strip("-_")
    match = re.match(r"(?i)^(\d+)\s*[-_]?\s*(.*)$", seg)
    if match:
        return match.group(1), match.group(2).strip("-_")
    return "", seg.strip("-_")


def parse_ap_elements(name: str) -> dict[str, str]:
    """Parse AP hostname into site / floor / closet-rack / AP# / description."""
    empty = {"site": "", "floor": "", "closet": "", "ap_num": "", "desc": ""}
    text = display_name(name)
    if not text:
        return empty

    slash_parts = [part for part in re.split(r"[/]+", text) if part]
    site = floor = closet = ap_num = desc = ""

    if len(slash_parts) >= 4:
        site, floor, closet = slash_parts[0], slash_parts[1], slash_parts[2]
        ap_num, desc = _split_ap_tail(slash_parts[3])
    elif len(slash_parts) == 3:
        site, floor = slash_parts[0], slash_parts[1]
        third = slash_parts[2]
        if re.search(r"(?i)AP", third):
            glued = re.match(r"(?i)^(.+?)[-_]?(AP.*)$", third)
            if glued and not re.match(r"(?i)^AP", third):
                closet = glued.group(1)
                ap_num, desc = _split_ap_tail(glued.group(2))
            else:
                ap_num, desc = _split_ap_tail(third)
        else:
            closet = third
    elif len(slash_parts) == 2:
        left, right = slash_parts[0], slash_parts[1]
        ap_num, desc = _split_ap_tail(right)
        bits = re.split(r"[_]+", left)
        if len(bits) >= 3:
            site, floor, closet = bits[0], bits[1], "_".join(bits[2:])
        elif len(bits) == 2:
            site, floor = bits[0], bits[1]
        else:
            bits = re.split(r"[-]+", left)
            if len(bits) >= 3:
                site, floor, closet = bits[0], bits[1], "-".join(bits[2:])
            else:
                site = left
    else:
        raw = slash_parts[0]
        match = re.search(r"(?i)(?:^|[_\-\s])(AP[_\s-]*\d+.*|AP[_\s-].+)$", raw)
        if match:
            tail = match.group(1)
            left = raw[: match.start(1)].strip("_- ")
            ap_num, desc = _split_ap_tail(tail)
            bits = re.split(r"[_]+", left)
            if len(bits) >= 3:
                site, floor, closet = bits[0], bits[1], "_".join(bits[2:])
            elif len(bits) == 2:
                site, floor = bits[0], bits[1]
            else:
                bits = re.split(r"[-]+", left)
                if len(bits) >= 3:
                    site, floor, closet = bits[0], bits[1], "-".join(bits[2:])
                else:
                    site = left
        else:
            site = raw

    return {
        "site": site,
        "floor": floor,
        "closet": closet,
        "ap_num": str(ap_num),
        "desc": desc,
    }


def _ap_num_equal(left: str, right: str) -> bool:
    if not left or not right:
        return False
    return left.lstrip("0") == right.lstrip("0") or left == right


def compare_ap_elements(left: str, right: str) -> tuple[int, int, dict[str, bool | str], bool]:
    """Return (matched, considered, per-field detail, st1_sws_alias_only_site).

    Each of the 5 elements is compared when at least one side has a value.
    ST1 and SWS count as the same site.
    """
    left_parts = parse_ap_elements(left)
    right_parts = parse_ap_elements(right)
    matched = 0
    considered = 0
    detail: dict[str, bool | str] = {}
    site_alias_only = False

    for field in ("site", "floor", "closet", "ap_num", "desc"):
        lv = left_parts[field]
        rv = right_parts[field]
        if field == "ap_num":
            if not lv and not rv:
                detail[field] = "skip"
                continue
            considered += 1
            ok = _ap_num_equal(lv, rv)
        else:
            if not _norm_token(lv) and not _norm_token(rv):
                detail[field] = "skip"
                continue
            considered += 1
            if field == "site":
                ok = bool(_site_key(lv)) and _site_key(lv) == _site_key(rv)
                if ok and _norm_token(lv) != _norm_token(rv):
                    site_alias_only = True
            else:
                ok = bool(_norm_token(lv)) and _norm_token(lv) == _norm_token(rv)
        detail[field] = ok
        if ok:
            matched += 1

    return matched, considered, detail, site_alias_only


def ap_similarity(left: str, right: str) -> float:
    """Structured AP similarity for pairing.

    - Identical normalised name → 1.0
    - 5 comparable elements all match → 1.0 (0.99 if only ST1↔SWS differs)
    - Exactly 4 of 5 match → PAIR_LIKELY_SCORE (yellow)
    - Short names: every present element matches (≥3) → 1.0 / 0.99
    - Otherwise → 0.0 (do not pair; avoids SequenceMatcher false positives)
    """
    a = normalize_name(left)
    b = normalize_name(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0

    matched, considered, _detail, site_alias_only = compare_ap_elements(left, right)
    if considered >= 5 and matched >= 4:
        if matched >= 5:
            return PAIR_SITE_ALIAS_SCORE if site_alias_only else 1.0
        return PAIR_LIKELY_SCORE
    if considered < 5 and considered >= 3 and matched == considered:
        return PAIR_SITE_ALIAS_SCORE if site_alias_only else 1.0
    return 0.0


def similarity(left: str, right: str) -> float:
    """AP name similarity used for pairing / nearest unused Visio."""
    return ap_similarity(left, right)


def switch_similarity(left: str, right: str) -> float:
    a = normalize_switch(left)
    b = normalize_switch(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def port_exact_match(left: str, right: str) -> bool:
    lk, ln = parse_port(left)
    rk, rn = parse_port(right)
    if not lk or not rk or not ln or not rn:
        a = normalize_port(left)
        b = normalize_port(right)
        return bool(a) and a == b
    return lk == rk and ln == rn


def port_similarity(left: str, right: str) -> float:
    if not _port_body(left) or not _port_body(right):
        return 0.0
    return 1.0 if port_exact_match(left, right) else 0.0


def site_code(name: str) -> str:
    key = normalize_name(name)
    return key.split("-", 1)[0] if key else ""


def _header_map(row) -> dict[str, int]:
    return {str(cell).strip(): index for index, cell in enumerate(row) if cell is not None}


def _cell(row, index: int | None) -> str:
    if index is None or not row or index >= len(row) or row[index] is None:
        return ""
    return str(row[index]).strip()


def _switch_status(score: float, left: str, right: str) -> str:
    if not left and not right:
        return "both missing"
    if not left:
        return "Visio missing"
    if not right:
        return "DNAC missing"
    if score >= 1.0:
        return "exact"
    if score >= SWITCH_LIKELY_MIN:
        return "close"
    return "differ"


def _port_status(left: str, right: str) -> str:
    if not left and not right:
        return "both missing"
    if not left:
        return "Visio missing"
    if not right:
        return "DNAC missing"
    if port_exact_match(left, right):
        return "exact"
    return "differ"


def _ap_numbers_agree(visio_ap: str, dnac_ap: str) -> bool:
    """True when AP# matches, or neither side has an AP# (name-only APs)."""
    _matched, _considered, detail, _alias = compare_ap_elements(dnac_ap, visio_ap)
    ap_field = detail.get("ap_num")
    return ap_field is True or ap_field == "skip"


def recommend_visio_ap_name(paired: bool, visio_ap: str, dnac_ap: str) -> str:
    """Recommend catalog hostname; include separator-only _ vs / rewrites."""
    if not paired or not dnac_ap:
        return ""
    vis = display_name(visio_ap)
    dnac = display_name(dnac_ap)
    if not dnac:
        return ""
    if normalize_name(vis) == normalize_name(dnac):
        if vis != dnac:
            return f"{REC_AP_PREFIX}{dnac}"
        return ""
    # Yellow 4/5 pairs may disagree on AP# — show in Excel, but do not auto-rename.
    if not _ap_numbers_agree(visio_ap, dnac_ap):
        return ""
    return f"{REC_AP_PREFIX}{dnac}"


def recommend_visio_port(
    paired: bool,
    port_status: str,
    dnac_port: str,
    visio_port: str,
    visio_ap: str = "",
    dnac_ap: str = "",
) -> str:
    if not paired:
        return ""
    if visio_ap and dnac_ap and not _ap_numbers_agree(visio_ap, dnac_ap):
        return ""
    if port_status == "exact":
        return ""
    if not dnac_port:
        return ""
    suggested = to_visio_port_style(dnac_port)
    if not suggested:
        return ""
    if port_status == "Visio missing":
        return f"{REC_PORT_ADD_PREFIX}{suggested}"
    if port_status == "DNAC missing":
        return ""
    if visio_port and suggested == to_visio_port_style(visio_port):
        return ""
    return f"{REC_PORT_UPDATE_PREFIX}{suggested}"


def extract_recommended_ap(text: str) -> str:
    if (text or "").startswith(REC_AP_PREFIX):
        return text[len(REC_AP_PREFIX) :].strip()
    return ""


def extract_recommended_port(text: str) -> str:
    for prefix in (REC_PORT_UPDATE_PREFIX, REC_PORT_ADD_PREFIX):
        if (text or "").startswith(prefix):
            return text[len(prefix) :].strip()
    return ""


# ---------------------------------------------------------------------------
# Load Excel
# ---------------------------------------------------------------------------

def load_visio_rows(path: Path) -> list[dict]:
    """Unique Visio APs with switch/port + shape ids (from Links when present)."""
    wb = load_workbook(path, read_only=True, data_only=True)
    by_key: dict[str, dict] = {}

    def _add(
        ap_name: str,
        switch: str,
        port: str,
        page: str,
        source: str,
        extra: dict | None = None,
    ):
        name = display_name(ap_name)
        if not name:
            return
        key = normalize_name(name)
        if not key:
            return
        row = {
            "visio_ap_name": name,
            "visio_key": key,
            "visio_switch": display_name(switch),
            "visio_port": clean(port),
            "page": page or "",
            "source_file": source or "",
            "visio_count": 1,
            "ap_shape_id": "",
            "interface_shape_id": "",
            "ap_text": "",
            "interface_text": "",
            "page_index": "",
            "pair_method": "",
            "pair_confidence": "",
        }
        if extra:
            row.update(extra)
        if key in by_key:
            cur = by_key[key]
            cur["visio_count"] += 1
            richer = (row["visio_port"] and not cur["visio_port"]) or (
                row["visio_switch"] and not cur["visio_switch"]
            ) or (row.get("ap_shape_id") and not cur.get("ap_shape_id"))
            if richer:
                row["visio_count"] = cur["visio_count"]
                by_key[key] = row
            return
        by_key[key] = row

    if "Links" in wb.sheetnames:
        ws = wb["Links"]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        for row in rows:
            _add(
                _cell(row, header.get("ap_name")),
                _cell(row, header.get("switch_name")),
                _cell(row, header.get("port")),
                _cell(row, header.get("page")),
                _cell(row, header.get("source_file")),
                {
                    "pair_method": _cell(row, header.get("pair_method")),
                    "pair_confidence": _cell(row, header.get("pair_confidence")),
                    "ap_shape_id": _cell(row, header.get("ap_shape_id")),
                    "interface_shape_id": _cell(row, header.get("interface_shape_id")),
                    "ap_text": _cell(row, header.get("ap_text")),
                    "interface_text": _cell(row, header.get("interface_text")),
                    "page_index": _cell(row, header.get("page_index")),
                },
            )

    if "Shapes" in wb.sheetnames:
        ws = wb["Shapes"]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        kind_i = header.get("kind")
        for row in rows:
            if _cell(row, kind_i).lower() != "ap":
                continue
            ap_name = _cell(row, header.get("ap_name")) or _cell(row, header.get("text"))
            _add(
                ap_name,
                _cell(row, header.get("switch_name")),
                _cell(row, header.get("port")),
                _cell(row, header.get("page")),
                _cell(row, header.get("source_file")),
                {
                    "ap_shape_id": _cell(row, header.get("shape_id")),
                    "ap_text": _cell(row, header.get("text")),
                    "page_index": _cell(row, header.get("page_index")),
                    "pair_method": _cell(row, header.get("pair_method")),
                    "pair_confidence": _cell(row, header.get("pair_confidence")),
                },
            )

    wb.close()
    if not by_key:
        raise SystemExit(f"No Visio AP rows found in {path}")
    return list(by_key.values())


def _is_yes(value) -> bool:
    return clean(value).lower() in {"yes", "y", "true", "1"}


def _header_map_ci(header_row) -> dict[str, int]:
    """Header map with lowercase aliases for AP_Source_Monitor columns."""
    raw = _header_map(header_row)
    out = dict(raw)
    for key, idx in raw.items():
        out.setdefault(str(key).strip().lower(), idx)
    return out


def _col(header: dict, *names: str) -> int | None:
    for name in names:
        if name in header:
            return header[name]
        low = name.lower()
        if low in header:
            return header[low]
    return None


def _source_yes_no(row, header: dict, flag: str) -> str:
    """Return yes/no for in_DNAC / in_LLDP / … Presence columns."""
    idx = _col(header, f"in_{flag}", f"in{flag}")
    if idx is None:
        return ""
    return "yes" if _is_yes(_cell(row, idx)) else "no"


def _reach_or_none(value) -> str:
    """Reachability text, or fixed placeholder when the source has no value."""
    text = clean(value)
    return text if text else NO_REACH_INFO


def _cell_reach(row, header: dict, *names: str) -> str:
    return _reach_or_none(_cell(row, _col(header, *names)))


def load_final_rows(path: Path) -> dict[str, list[dict]]:
    """Load AP_Source_Monitor.xlsx Presence (or DNAC) into compare inventory shape."""
    return load_monitor_rows(path)


def load_monitor_rows(path: Path) -> dict[str, list[dict]]:
    """Build final_by_sheet from AP_Source_Monitor Presence / DNAC sheet."""
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet_name = None
    for candidate in ("Presence", "DNAC", "All AP details"):
        if candidate in wb.sheetnames:
            sheet_name = candidate
            break
    if not sheet_name:
        wb.close()
        raise SystemExit(
            f"{path}: need Presence or DNAC sheet; found {wb.sheetnames}"
        )

    ws = wb[sheet_name]
    rows = ws.iter_rows(values_only=True)
    header = _header_map_ci(next(rows))
    ap_col = _col(header, "ap_name")
    if ap_col is None:
        wb.close()
        raise SystemExit(f"{sheet_name!r}: missing ap_name column")

    is_presence = _col(header, "DNAC_switch", "in_DNAC") is not None
    items: list[dict] = []
    seen_keys: set[str] = set()

    for excel_row, row in enumerate(rows, start=2):
        ap = display_name(_cell(row, ap_col))
        if not ap:
            continue
        key = normalize_name(ap)
        if not key or key in seen_keys:
            continue
        seen_keys.add(key)

        dnac_sw = ""
        dnac_port = ""
        switch_source = ""
        sources_present: list[str] = []

        if is_presence:
            for flag in SOURCE_FLAGS:
                if _source_yes_no(row, header, flag) == "yes":
                    sources_present.append(flag)
            if _is_yes(_cell(row, _col(header, "DNAC_neighbor_valid"))):
                dnac_sw = display_name(_cell(row, _col(header, "DNAC_switch")))
                dnac_port = clean(_cell(row, _col(header, "DNAC_port")))
                if dnac_sw or dnac_port:
                    switch_source = "DNAC"
            if not switch_source and _is_yes(
                _cell(row, _col(header, "LLDP_neighbor_valid"))
            ):
                dnac_sw = display_name(_cell(row, _col(header, "LLDP_switch")))
                dnac_port = clean(_cell(row, _col(header, "LLDP_port")))
                if dnac_sw or dnac_port:
                    switch_source = "LLDP"
            in_dnac = _source_yes_no(row, header, "DNAC") or "no"
            in_lldp = _source_yes_no(row, header, "LLDP") or "no"
            in_nce = _source_yes_no(row, header, "NCE") or "no"
            in_portconfig = _source_yes_no(row, header, "PortConfig") or "no"
            dnac_reach = _cell_reach(row, header, "DNAC_status", "DNAC_reachability")
            lldp_reach = _cell_reach(row, header, "LLDP_status", "LLDP_reachability")
            nce_reach = _cell_reach(row, header, "NCE_status", "NCE_reachability")
            portconfig_reach = _cell_reach(
                row, header, "PortConfig_status", "PortConfig_reachability"
            )
        else:
            # Single-source sheet (DNAC / All AP details)
            src = clean(_cell(row, _col(header, "source"))) or "DNAC"
            sources_present = [src]
            if _is_yes(_cell(row, _col(header, "neighbor_valid"))):
                dnac_sw = display_name(
                    _cell(row, _col(header, "switch_name", "DNAC_switch"))
                )
                dnac_port = clean(
                    _cell(row, _col(header, "switch_port", "DNAC_port"))
                )
                if dnac_sw or dnac_port:
                    switch_source = src
            in_dnac = "yes" if src.upper() == "DNAC" else "no"
            in_lldp = "yes" if src.upper() == "LLDP" else "no"
            in_nce = "yes" if src.upper() == "NCE" else "no"
            in_portconfig = (
                "yes" if src.upper() in {"PORTCONFIG", "PORT CONFIG"} else "no"
            )
            one_reach = _cell_reach(
                row, header, "reachability", "status", "status_note"
            )
            dnac_reach = one_reach if in_dnac == "yes" else NO_REACH_INFO
            lldp_reach = one_reach if in_lldp == "yes" else NO_REACH_INFO
            nce_reach = one_reach if in_nce == "yes" else NO_REACH_INFO
            portconfig_reach = one_reach if in_portconfig == "yes" else NO_REACH_INFO

        by_src_reach = {
            "DNAC": dnac_reach,
            "LLDP": lldp_reach,
            "NCE": nce_reach,
            "PortConfig": portconfig_reach,
        }
        ap_vendor = clean(_cell(row, _col(header, "ap_vendor"))) if is_presence else ""
        switch_vendor = clean(_cell(row, _col(header, "switch_vendor"))) if is_presence else ""
        trust_bucket = clean(_cell(row, _col(header, "trust_bucket"))) if is_presence else ""
        topology = clean(_cell(row, _col(header, "topology_class"))) if is_presence else ""
        # Alive/dead: confirmed same-vendor AP+switch → source-first; else status-first
        # among DNAC/NCE (alive beats unreachable). LLDP never overrides a controller.
        catalog_reach = clean(_cell(row, _col(header, "reachability"))) if is_presence else ""
        catalog_status_src = (
            clean(_cell(row, _col(header, "status_source", "status_from")))
            if is_presence
            else ""
        )
        picked, status_src, status_ok = pick_controller_reachability(
            dnac_status=dnac_reach if dnac_reach != NO_REACH_INFO else "",
            nce_status=nce_reach if nce_reach != NO_REACH_INFO else "",
            lldp_status=lldp_reach if lldp_reach != NO_REACH_INFO else "",
            in_dnac=in_dnac == "yes",
            in_nce=in_nce == "yes",
            in_lldp=in_lldp == "yes",
            ap_vendor=ap_vendor,
            sw_vendor=switch_vendor,
            topology=topology,
        )
        if picked:
            reachability = picked
        elif catalog_reach and catalog_reach != NO_REACH_INFO:
            reachability = catalog_reach
            status_src = catalog_status_src or status_src
            status_ok = False
        else:
            reachability = NO_REACH_INFO
            status_src = ""
            status_ok = False
        if reachability == NO_REACH_INFO and switch_source:
            reachability = by_src_reach.get(switch_source, NO_REACH_INFO)
        status_valid = (
            clean(_cell(row, _col(header, "status_valid")))
            if is_presence
            else ("yes" if status_ok else "no")
        )
        if is_presence and status_ok:
            status_valid = "yes"
        elif is_presence and picked and not status_ok:
            status_valid = "no"

        items.append(
            {
                "final_sheet": MONITOR_SHEET_NAME,
                "final_row": excel_row,
                "dnac_ap_name": ap,
                "dnac_key": key,
                "map_ap_name": "",
                "solar_ap_name": "",
                "dnac_switch": dnac_sw,
                "dnac_port": dnac_port,
                "dnac_switch_raw": dnac_sw,
                "dnac_port_raw": dnac_port,
                "solar_switch": "",
                "solar_port": "",
                "map_port": "",
                "monitor_sheet": sheet_name,
                "ap_sources": "; ".join(sources_present) if sources_present else "",
                "in_DNAC": in_dnac,
                "in_LLDP": in_lldp,
                "in_NCE": in_nce,
                "in_PortConfig": in_portconfig,
                "monitor_switch_source": switch_source,
                "reachability": reachability,
                "status_source": status_src,
                "controller_status": reachability,
                "controller_status_source": status_src,
                "DNAC_reachability": dnac_reach,
                "LLDP_reachability": lldp_reach,
                "NCE_reachability": nce_reach,
                "PortConfig_reachability": portconfig_reach,
                "ap_vendor": ap_vendor,
                "switch_vendor": switch_vendor,
                "trust_bucket": trust_bucket,
                "status_valid": status_valid,
                "topology_class": topology,
            }
        )

    wb.close()
    if not items:
        raise SystemExit(f"No AP rows found in {path} ({sheet_name})")
    return {MONITOR_SHEET_NAME: items}


# ---------------------------------------------------------------------------
# Pairing / compare
# ---------------------------------------------------------------------------

def _contest_key(dnac: str, visio_name: str, score: float) -> tuple:
    """Higher rank wins. Prefer more matching elements, then exact site, then score."""
    matched, considered, detail, site_alias_only = compare_ap_elements(dnac, visio_name)
    literal_site = 1 if detail.get("site") is True and not site_alias_only else 0
    ap_num_ok = 1 if detail.get("ap_num") is True else 0
    return (score, matched, ap_num_ok, literal_site, considered)


def _assign_ap_pairs(visio_aps: list[dict], final_items: list[dict]) -> dict[int, tuple[dict, float]]:
    """Exclusive 1:1 pairing — each Visio AP and each DNAC row used at most once.

    Candidates are ranked by structured element score (5/5 before 4/5). Once a
    Visio AP is taken by a better match, remaining DNAC rows cannot claim it.
    """
    candidates: list[tuple[tuple, int, dict, float]] = []
    for item in final_items:
        dnac = item["dnac_ap_name"]
        if not dnac:
            continue
        for ap in visio_aps:
            score = ap_similarity(dnac, ap["visio_ap_name"])
            if score < PAIR_MIN:
                continue
            rank = _contest_key(dnac, ap["visio_ap_name"], score)
            candidates.append((rank, item["_uid"], ap, score))
    candidates.sort(key=lambda row: row[0], reverse=True)
    paired: dict[int, tuple[dict, float]] = {}
    used_visio: set[str] = set()
    used_dnac: set[int] = set()
    for _rank, uid, ap, score in candidates:
        if uid in used_dnac or ap["visio_key"] in used_visio:
            continue
        paired[uid] = (ap, score)
        used_dnac.add(uid)
        used_visio.add(ap["visio_key"])
    return paired


def _best_visio(
    name: str,
    visio_aps: list[dict],
    *,
    exclude_keys: set[str] | None = None,
) -> tuple[dict | None, float]:
    """Nearest unused Visio AP by structured score (never suggest an already-paired AP)."""
    best = None
    best_score = 0.0
    blocked = exclude_keys or set()
    for ap in visio_aps:
        if ap["visio_key"] in blocked:
            continue
        score = ap_similarity(name, ap["visio_ap_name"])
        if score > best_score:
            best_score = score
            best = ap
    return best, best_score


def _overall_match(paired: bool, ap_score: float, sw_status: str, port_status: str, has_dnac: bool) -> str:
    if not has_dnac:
        return NO_DNAC
    if not paired:
        return DIFF
    sw_ok = sw_status == "exact"
    port_ok = port_status == "exact"
    sw_close = sw_status in {"exact", "close"}
    if ap_score >= 1.0 and sw_ok and port_ok:
        return ALL_SAME
    if ap_score >= 1.0 and (sw_ok or port_ok or sw_close):
        if sw_ok and port_ok:
            return ALL_SAME
        return AP_OK_PARTIAL
    if ap_score >= PAIR_MIN:
        if sw_ok and port_ok:
            return AP_LIKELY if ap_score < 1.0 else ALL_SAME
        return AP_OK_PARTIAL if ap_score >= 1.0 else AP_LIKELY
    return DIFF











# =============================================================================
# ---------------------------------------------------------------------------
# Dead FINAL-era compare_all / Aspose apply / first main removed (unused by
# Try scripts 03/04; soft Path A layer below is the live entrypoint).
# ---------------------------------------------------------------------------

# Soft Path A layer (hard pair helpers live above; this overrides write_workbook/main)
# =============================================================================
from difflib import SequenceMatcher
import sys as _sys

B = _sys.modules[__name__]

ALL_SAME = B.ALL_SAME
AP_OK_PARTIAL = B.AP_OK_PARTIAL
AP_LIKELY = B.AP_LIKELY
DIFF = B.DIFF
NO_DNAC = B.NO_DNAC
COMPARE_SHEETS = B.COMPARE_SHEETS
PAIR_MIN = B.PAIR_MIN
REC_AP_PREFIX = B.REC_AP_PREFIX
REC_PORT_UPDATE_PREFIX = B.REC_PORT_UPDATE_PREFIX
REC_PORT_ADD_PREFIX = B.REC_PORT_ADD_PREFIX

SOFT_PATH_A_SCORE = 0.86
SITE_SIMILAR_MIN = 0.80
DESC_SIMILAR_MIN = 0.72
DESC_PREFIX_MIN = 4
DESC_WEAK_PREFIXES = ("NEAR", "BY", "AT")

FLOOR_TOKEN_RE = re.compile(
    r"(?i)^(?:\d{1,2}(?:F|MF|LM|UM)?|GF|BF|RF|UG|LG|MF|LM|UM|1LM|5MF|LMF|UMF)$"
)
# SITE_FLOOR_Cx/Ry/APn  e.g. LGM_2F_C4/R2/AP19
CANON_SLASH_RE = re.compile(
    r"(?i)^([A-Za-z][A-Za-z0-9-]*)_(\d{1,2}F|GF|BF|RF|\d{1,2}MF|\d{1,2}LM)_"
    r"([A-Za-z0-9]+)/(R\d+)/(AP.*)$"
)

FILL_EXACT = PatternFill("solid", fgColor="C6EFCE")
FILL_LIKELY = PatternFill("solid", fgColor="FFEB9C")
FILL_PARTIAL = PatternFill("solid", fgColor="FCE4D6")
FILL_DIFF = PatternFill("solid", fgColor="FFC7CE")
FILL_HEADER = PatternFill("solid", fgColor="D9D9D9")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")
FILL_SOFT = PatternFill("solid", fgColor="F4B183")
BOLD = Font(bold=True)


def canonicalize_ap_name(name: str) -> str:
    """Normalize odd Visio forms before parsing, e.g. LGM_2F_C4/R2/AP19."""
    text = B.display_name(name)
    match = CANON_SLASH_RE.match(text)
    if match:
        site, floor, closet, rack, ap_tail = match.groups()
        return f"{site}/{floor.upper()}/{closet}-{rack.upper()}/{ap_tail}"
    return text


def parse_parts(name: str) -> dict[str, str]:
    return B.parse_ap_elements(canonicalize_ap_name(name))


def _is_real_floor(floor: str) -> bool:
    return bool(floor and FLOOR_TOKEN_RE.match(floor.strip()))


def floor_compatible(left: str, right: str) -> bool:
    """True unless both sides have a real floor token and they differ."""
    if _is_real_floor(left) and _is_real_floor(right):
        return B._norm_token(left) == B._norm_token(right)
    return True


def site_family_match(site_a: str, site_b: str) -> tuple[bool, str]:
    if not site_a or not site_b:
        return False, ""
    if B._site_key(site_a) and B._site_key(site_a) == B._site_key(site_b):
        if B._norm_token(site_a) != B._norm_token(site_b):
            return True, "alias"
        return True, "exact"
    na, nb = B._norm_token(site_a), B._norm_token(site_b)
    if not na or not nb:
        return False, ""
    ratio = SequenceMatcher(None, na, nb).ratio()
    if ratio >= SITE_SIMILAR_MIN:
        return True, "similar"
    # Shared leading token: PBY-CTR vs PBY-PhaseA
    pa = re.split(r"[-_]", site_a.upper())[0]
    pb = re.split(r"[-_]", site_b.upper())[0]
    if len(pa) >= 3 and pa == pb:
        return True, "prefix"
    # Shared trailing campus token: CPS-COP vs CPA-COP
    ta = re.split(r"[-_]", site_a.upper())
    tb = re.split(r"[-_]", site_b.upper())
    if len(ta) >= 2 and len(tb) >= 2 and ta[-1] == tb[-1] and len(ta[-1]) >= 2:
        head_ratio = SequenceMatcher(None, ta[0], tb[0]).ratio()
        if head_ratio >= 0.5:
            return True, "suffix_family"
    return False, ""


def closet_family_match(closet_a: str, closet_b: str) -> tuple[bool, str]:
    if not closet_a or not closet_b:
        return False, ""
    if B._norm_token(closet_a) == B._norm_token(closet_b):
        return True, "exact"

    def family(closet: str) -> str:
        text = closet.upper().replace("_", "-")
        # C4-R1 / C4/R2 -> C4 ; DC-R2509 -> DC
        match = re.match(r"^([A-Z]*\d*[A-Z]*?)(?:-?R\d+)?$", B._norm_token(closet))
        # Prefer split on -R / R digit
        m2 = re.match(r"^(.+?)[-_]?R\d+$", text.replace("/", "-"))
        if m2:
            return B._norm_token(m2.group(1))
        if match:
            return match.group(1)
        return B._norm_token(closet)

    fa, fb = family(closet_a), family(closet_b)
    if fa and fa == fb and len(fa) >= 2:
        return True, "family"
    return False, ""


def _desc_core(desc: str) -> str:
    """Normalize description; strip weak prefixes like Near_ so SP0719 vs SPB05_02 stay distinct."""
    text = B._norm_token(desc)
    if not text:
        return ""
    for weak in DESC_WEAK_PREFIXES:
        if text.startswith(weak) and len(text) > len(weak) + 2:
            text = text[len(weak) :]
            break
    return text


def desc_related(desc_a: str, desc_b: str) -> tuple[bool, str]:
    a, b = B._norm_token(desc_a), B._norm_token(desc_b)
    if not a or not b:
        return False, ""
    if a == b:
        return True, "exact"
    if min(len(a), len(b)) >= DESC_PREFIX_MIN and (a.startswith(b) or b.startswith(a)):
        return True, "prefix"
    ca, cb = _desc_core(desc_a), _desc_core(desc_b)
    if ca and cb and ca == cb:
        return True, "exact"
    if ca and cb and min(len(ca), len(cb)) >= DESC_PREFIX_MIN and (
        ca.startswith(cb) or cb.startswith(ca)
    ):
        return True, "prefix"
    if ca and cb and SequenceMatcher(None, ca, cb).ratio() >= DESC_SIMILAR_MIN:
        return True, "similar"
    # Shared leading characters >= 4 (Coal_Plant vs Coal_Control -> COAL)
    if ca and cb:
        common = 0
        for left_ch, right_ch in zip(ca, cb):
            if left_ch != right_ch:
                break
            common += 1
        if common >= DESC_PREFIX_MIN:
            return True, "token"
    return False, ""


def evaluate_soft_match(dnac_name: str, visio_name: str) -> dict | None:
    """Return soft-hit info if Path A qualifies; else None.

    Path A: AP# match + site-family + floor OK + (closet-family OR related desc).
    """
    if B.ap_similarity(dnac_name, visio_name) >= PAIR_MIN:
        return None  # hard-pair territory — not a soft hint

    d_parts = parse_parts(dnac_name)
    v_parts = parse_parts(visio_name)
    if not floor_compatible(d_parts["floor"], v_parts["floor"]):
        return None

    site_ok, site_how = site_family_match(d_parts["site"], v_parts["site"])
    if not site_ok:
        return None

    ap_ok = bool(
        d_parts["ap_num"]
        and v_parts["ap_num"]
        and B._ap_num_equal(d_parts["ap_num"], v_parts["ap_num"])
    )
    if not ap_ok:
        return None

    closet_ok, closet_how = closet_family_match(d_parts["closet"], v_parts["closet"])
    desc_ok, desc_how = desc_related(d_parts["desc"], v_parts["desc"])
    if not (
        closet_ok
        or (desc_ok and desc_how in {"exact", "prefix", "similar", "token"})
    ):
        return None

    score = SOFT_PATH_A_SCORE
    if desc_ok:
        score += 0.01
    if closet_how == "exact":
        score += 0.005

    return {
        "path": "A",
        "score": score,
        "site_how": site_how,
        "closet_how": closet_how or "",
        "desc_how": desc_how or "",
        "ap_ok": ap_ok,
        "d_parts": d_parts,
        "v_parts": v_parts,
    }


def _assign_soft_hints(
    visio_aps: list[dict],
    unpaired_items: list[dict],
    used_visio: set[str],
) -> dict[int, dict]:
    """Exclusive Path A soft hints for unpaired DNAC rows."""
    blocked = set(used_visio)
    free_visio = [ap for ap in visio_aps if ap["visio_key"] not in blocked]

    candidates: list[tuple[tuple, int, dict, dict]] = []
    for item in unpaired_items:
        dnac = item.get("dnac_ap_name") or ""
        if not dnac:
            continue
        for ap in free_visio:
            info = evaluate_soft_match(dnac, ap["visio_ap_name"])
            if not info:
                continue
            rank = (
                info["score"],
                1 if info["desc_how"] else 0,
                1 if info["closet_how"] == "exact" else 0,
                1 if info["closet_how"] else 0,
            )
            candidates.append((rank, item["_uid"], ap, info))

    candidates.sort(key=lambda row: row[0], reverse=True)
    soft: dict[int, dict] = {}
    used_soft_visio: set[str] = set()
    used_uid: set[int] = set()
    for _rank, uid, ap, info in candidates:
        if uid in used_uid or ap["visio_key"] in used_soft_visio:
            continue
        soft[uid] = {"ap": ap, **info}
        used_uid.add(uid)
        used_soft_visio.add(ap["visio_key"])
    return soft


def recommend_port_for_soft(dnac_port: str, visio_port: str) -> tuple[str, str]:
    if not dnac_port and not visio_port:
        return "", "both missing"
    if not dnac_port:
        return "", "DNAC missing"
    if not visio_port:
        suggested = B.to_visio_port_style(dnac_port)
        if not suggested:
            return "", "Visio missing"
        return f"{REC_PORT_ADD_PREFIX}{suggested}", "Visio missing"
    if B.port_exact_match(visio_port, dnac_port):
        return "", "exact"
    suggested = B.to_visio_port_style(dnac_port)
    if not suggested:
        return "", "differ"
    if suggested == B.to_visio_port_style(visio_port):
        return "", "exact"
    return f"{REC_PORT_UPDATE_PREFIX}{suggested}", "differ"


def recommend_ap_for_soft(dnac_ap: str, visio_ap: str) -> str:
    if not dnac_ap or not visio_ap:
        return ""
    vis = B.display_name(visio_ap)
    dnac = B.display_name(dnac_ap)
    if B.normalize_name(dnac) == B.normalize_name(vis):
        if dnac != vis:
            return f"{REC_AP_PREFIX}{dnac}"
        return ""
    if B.normalize_name(canonicalize_ap_name(dnac_ap)) == B.normalize_name(
        canonicalize_ap_name(visio_ap)
    ):
        # Canonical form matched — still rewrite if raw separators differ
        if dnac != vis:
            return f"{REC_AP_PREFIX}{dnac}"
        return ""
    return f"{REC_AP_PREFIX}{dnac}"


def compare_all_with_soft_ports(visio_aps: list[dict], final_by_sheet: dict[str, list[dict]]) -> dict:
    final_items: list[dict] = []
    uid = 0
    for sheet in COMPARE_SHEETS:
        for item in final_by_sheet[sheet]:
            row = dict(item)
            row["_uid"] = uid
            final_items.append(row)
            uid += 1

    assigned = B._assign_ap_pairs(visio_aps, final_items)
    used_visio = {ap["visio_key"] for ap, _ in assigned.values()}

    unpaired_items = [
        item for item in final_items
        if item["_uid"] not in assigned and item.get("dnac_ap_name")
    ]
    soft_hints = _assign_soft_hints(visio_aps, unpaired_items, used_visio)
    soft_used_visio = {h["ap"]["visio_key"] for h in soft_hints.values()}

    all_results: list[dict] = []
    by_sheet: dict[str, list[dict]] = {name: [] for name in COMPARE_SHEETS}
    unpaired_dnac: list[dict] = []

    for item in final_items:
        dnac = item["dnac_ap_name"]
        paired = item["_uid"] in assigned
        soft = item["_uid"] in soft_hints
        soft_info = soft_hints.get(item["_uid"])
        visio = None
        ap_score = 0.0
        element_note = ""
        soft_path = ""

        if paired:
            visio, ap_score = assigned[item["_uid"]]
            matched, considered, _detail, _alias = B.compare_ap_elements(
                dnac, visio["visio_ap_name"]
            )
            element_note = f"{matched}/{considered} name elements match"
        elif soft and soft_info:
            visio = soft_info["ap"]
            ap_score = soft_info["score"]
            soft_path = soft_info["path"]
            element_note = (
                f"soft Path {soft_path}: site={soft_info['site_how'] or '-'} "
                f"closet={soft_info['closet_how'] or '-'} "
                f"desc={soft_info['desc_how'] or '-'} "
                f"ap#={'yes' if soft_info['ap_ok'] else 'no'} "
                "(not hard-paired)"
            )

        visio_ap = visio["visio_ap_name"] if visio and paired else ""
        nearest = visio["visio_ap_name"] if soft and visio else ""
        visio_sw = visio["visio_switch"] if visio and (paired or soft) else ""
        visio_port = visio["visio_port"] if visio and (paired or soft) else ""

        dnac_sw = item["dnac_switch"]
        dnac_port = item["dnac_port"]

        if paired:
            sw_score = B.switch_similarity(visio_sw, dnac_sw)
            port_score = B.port_similarity(visio_port, dnac_port)
            sw_status = B._switch_status(sw_score, visio_sw, dnac_sw)
            port_status = B._port_status(visio_port, dnac_port)
            rec_ap = B.recommend_visio_ap_name(True, visio_ap, dnac)
            rec_port = B.recommend_visio_port(
                True, port_status, dnac_port, visio_port, visio_ap=visio_ap, dnac_ap=dnac
            )
            match = B._overall_match(True, ap_score, sw_status, port_status, bool(dnac))
        elif soft and visio:
            sw_score = B.switch_similarity(visio_sw, dnac_sw) if (visio_sw or dnac_sw) else 0.0
            sw_status = B._switch_status(sw_score, visio_sw, dnac_sw)
            rec_port, port_status = recommend_port_for_soft(dnac_port, visio_port)
            port_score = 1.0 if port_status == "exact" else 0.0
            rec_ap = recommend_ap_for_soft(dnac, nearest)
            match = DIFF
        else:
            sw_score = port_score = 0.0
            sw_status = "not paired" if dnac else "no DNAC"
            port_status = "not paired" if dnac else "no DNAC"
            rec_ap = ""
            rec_port = ""
            match = NO_DNAC if not dnac else DIFF

        if not dnac:
            reason = "FINAL row has no DNAC AP name"
            action = "Fill DNAC device name before comparing switch/port"
        elif paired and match == ALL_SAME:
            reason = "AP, switch and port all match after normalising"
            action = "No action"
        elif paired:
            bits = []
            if ap_score < 1.0:
                bits.append(f"AP {round(ap_score * 100, 2)}%")
                if element_note:
                    bits.append(element_note)
            if sw_status != "exact":
                bits.append(f"switch={sw_status}")
            if port_status != "exact":
                bits.append(f"port={port_status}")
            reason = "Paired on AP; " + ", ".join(bits) if bits else "Paired on AP with differences"
            action = "Confirm switch/port on Visio drawing vs DNAC/LLDP"
            if rec_ap or (rec_port and port_status == "differ"):
                action = "Apply allowed recommend_* edits on Visio drawing"
        elif soft:
            reason = (
                f"Unpaired (red) — soft Path {soft_path} near-miss '{nearest}' "
                f"({element_note})"
            )
            if rec_ap or rec_port:
                action = "Review soft AP/port recommend; confirm identity before editing Visio"
            else:
                action = "Soft near-miss found but nothing to recommend"
        else:
            reason = (
                "AP not paired — no unused Visio soft Path A hit "
                "(AP#+site-family+floor OK+(closet-family|related desc)). "
                "Hard pair still needs >=4/5."
            )
            action = "Leave unpaired or fix AP naming on Visio / DNAC"

        row = {
            "match": match,
            "final_sheet": item["final_sheet"],
            "final_row": item["final_row"],
            "dnac_ap_name": dnac,
            "ap_sources": item.get("ap_sources") or "",
            "in_DNAC": item.get("in_DNAC") or "",
            "in_LLDP": item.get("in_LLDP") or "",
            "in_NCE": item.get("in_NCE") or "",
            "in_PortConfig": item.get("in_PortConfig") or "",
            "monitor_switch_source": item.get("monitor_switch_source") or "",
            "reachability": item.get("reachability") or NO_REACH_INFO,
            "controller_status": item.get("controller_status")
            or item.get("reachability")
            or NO_REACH_INFO,
            "controller_status_source": item.get("controller_status_source")
            or item.get("status_source")
            or "",
            "DNAC_reachability": item.get("DNAC_reachability") or NO_REACH_INFO,
            "LLDP_reachability": item.get("LLDP_reachability") or NO_REACH_INFO,
            "NCE_reachability": item.get("NCE_reachability") or NO_REACH_INFO,
            "PortConfig_reachability": item.get("PortConfig_reachability")
            or NO_REACH_INFO,
            "ap_vendor": item.get("ap_vendor") or "",
            "switch_vendor": item.get("switch_vendor") or "",
            "trust_bucket": item.get("trust_bucket") or "",
            "status_valid": item.get("status_valid") or "",
            "topology_class": item.get("topology_class") or "",
            "visio_ap_name": visio_ap,
            "ap_similarity_pct": round(ap_score * 100, 2) if ap_score else "",
            "nearest_visio_ap_name": nearest,
            "soft_path": soft_path,
            "soft_hint": "yes" if soft else "",
            "name_elements_matched": element_note if (paired or soft) else "",
            "dnac_switch": dnac_sw,
            "visio_switch": visio_sw if (paired or soft) else "",
            "switch_status": sw_status,
            "switch_similarity_pct": (
                round(sw_score * 100, 2)
                if (paired or soft) and (visio_sw or dnac_sw)
                else ""
            ),
            "dnac_port": dnac_port,
            "visio_port": visio_port if (paired or soft) else "",
            "port_status": port_status,
            "port_similarity_pct": (
                round(port_score * 100, 2)
                if (paired or soft) and (visio_port or dnac_port)
                else ""
            ),
            "recommend_visio_ap_name": rec_ap,
            "recommend_visio_port": rec_port,
            "map_ap_name": item["map_ap_name"],
            "solar_ap_name": item["solar_ap_name"],
            "reason": reason,
            "recommended_action": action,
            "visio_page": visio.get("page", "") if visio and (paired or soft) else "",
            "visio_source_file": visio.get("source_file", "") if visio and (paired or soft) else "",
            "visio_pair_method": (
                visio.get("pair_method", "") if visio and paired
                else (f"soft_path_{soft_path}" if soft else "")
            ),
            "ap_shape_id": visio.get("ap_shape_id", "") if visio and (paired or soft) else "",
            "interface_shape_id": (
                visio.get("interface_shape_id", "") if visio and (paired or soft) else ""
            ),
            "ap_text": visio.get("ap_text", "") if visio and (paired or soft) else "",
            "interface_text": (
                visio.get("interface_text", "") if visio and (paired or soft) else ""
            ),
            "page_index": visio.get("page_index", "") if visio and (paired or soft) else "",
            "paired": paired,
            "soft_port_hint": soft,
        }
        all_results.append(row)
        by_sheet[item["final_sheet"]].append(row)
        if not paired:
            unpaired_dnac.append(row)

    still_free = used_visio | soft_used_visio
    unpaired_visio = [
        ap for ap in sorted(visio_aps, key=lambda r: r["visio_ap_name"].upper())
        if ap["visio_key"] not in still_free
    ]
    return {
        "all_results": all_results,
        "by_sheet": by_sheet,
        "unpaired_visio": unpaired_visio,
        "unpaired_dnac": unpaired_dnac,
        "used_visio": used_visio,
        "soft_used_visio": soft_used_visio,
        "soft_hint_count": len(soft_hints),
        "visio_count": len(visio_aps),
        "visio_with_port": sum(1 for ap in visio_aps if ap.get("visio_port")),
        "visio_with_switch": sum(1 for ap in visio_aps if ap.get("visio_switch")),
    }


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

DETAIL_COLS = [
    "match",
    "alignment_bucket",
    "human_action",
    "final_sheet",
    "final_row",
    "dnac_ap_name",
    "ap_sources",
    "in_DNAC",
    "in_LLDP",
    "in_NCE",
    "in_PortConfig",
    "reachability",
    "controller_status",
    "controller_status_source",
    "DNAC_reachability",
    "LLDP_reachability",
    "NCE_reachability",
    "PortConfig_reachability",
    "monitor_switch_source",
    "ap_vendor",
    "switch_vendor",
    "topology_class",
    "visio_ap_name",
    "ap_similarity_pct",
    "soft_hint",
    "soft_path",
    "name_elements_matched",
    "nearest_visio_ap_name",
    "dnac_switch",
    "visio_switch",
    "switch_status",
    "switch_similarity_pct",
    "dnac_port",
    "visio_port",
    "port_status",
    "port_similarity_pct",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "suggested_visio_site",
    "suggested_visio_page",
    "placement_evidence",
    "reason",
    "recommended_action",
    "visio_page",
    "visio_pair_method",
    "visio_source_file",
]

UNPAIRED_MONITOR_COLS = [
    "alignment_bucket",
    "human_action",
    "dnac_ap_name",
    "ap_sources",
    "in_DNAC",
    "in_LLDP",
    "in_NCE",
    "in_PortConfig",
    "reachability",
    "controller_status",
    "controller_status_source",
    "DNAC_reachability",
    "LLDP_reachability",
    "NCE_reachability",
    "PortConfig_reachability",
    "monitor_switch_source",
    "dnac_switch",
    "dnac_port",
    "suggested_visio_site",
    "suggested_visio_page",
    "placement_evidence",
    "match",
    "soft_hint",
    "soft_path",
    "nearest_visio_ap_name",
    "ap_similarity_pct",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "reason",
    "recommended_action",
    "final_row",
]


def sheet_summary(rows: list[dict]) -> dict:
    with_dnac = [r for r in rows if r["dnac_ap_name"]]
    paired = [r for r in with_dnac if r["paired"]]
    soft = [r for r in with_dnac if r.get("soft_port_hint")]
    soft_ap = [r for r in soft if r.get("recommend_visio_ap_name")]
    soft_port = [r for r in soft if r.get("recommend_visio_port")]
    return {
        "final_rows": len(rows),
        "dnac_names": len(with_dnac),
        "no_dnac_name": sum(1 for r in rows if not r["dnac_ap_name"]),
        "paired": len(paired),
        "unpaired": len(with_dnac) - len(paired),
        "soft_hints": len(soft),
        "soft_ap_rec": len(soft_ap),
        "soft_port_rec": len(soft_port),
        "all_same": sum(1 for r in paired if r["match"] == ALL_SAME),
        "partial": sum(1 for r in paired if r["match"] == AP_OK_PARTIAL),
        "likely": sum(1 for r in paired if r["match"] == AP_LIKELY),
        "diff": sum(1 for r in with_dnac if r["match"] == DIFF),
        "switch_exact": sum(1 for r in paired if r["switch_status"] == "exact"),
        "port_exact": sum(1 for r in paired if r["port_status"] == "exact"),
        "paired_pct": round(100.0 * len(paired) / len(with_dnac), 2) if with_dnac else 0.0,
    }


def _fill_for(row: dict) -> PatternFill | None:
    if row.get("soft_port_hint"):
        return FILL_SOFT
    match = row.get("match", "")
    if match == ALL_SAME:
        return FILL_EXACT
    if match == AP_LIKELY:
        return FILL_LIKELY
    if match == AP_OK_PARTIAL:
        return FILL_PARTIAL
    if match in {DIFF, NO_DNAC}:
        return FILL_DIFF
    return None


def _write_header(ws, row: int, titles: list[str]) -> None:
    for col, title in enumerate(titles, 1):
        cell = ws.cell(row, col, title)
        cell.font = BOLD
        cell.fill = FILL_HEADER


def _autosize(ws, cols: int, widths: dict[int, int] | None = None) -> None:
    for col in range(1, cols + 1):
        ws.column_dimensions[get_column_letter(col)].width = (widths or {}).get(col, 18)


def _short_sheet_title(final_sheet: str) -> str:
    mapping = {
        "02  Same name": "02 Same name",
        "03  Small difference": "03 Small difference",
        "03A  Cisco, CDP off": "03A Cisco CDP off",
        "04  Names crossed": "04 Names crossed",
        "05  Port wording": "05 Port wording",
        "06  KTO labels": "06 KTO labels",
        "07 SSP 4F C1 and C2": "07 SSP 4F C1 C2",
        "08 Follow up": "08 Follow up",
        "09 Testing, decom or dead": "09 Testing decom dead",
    }
    return mapping.get(final_sheet, final_sheet[:31])


def write_summary(ws, result: dict, stats: dict[str, dict]) -> None:
    ws["A1"] = "Summary — Visio vs AP_Source_Monitor (hard >=4/5; soft Path A for unpaired)"
    ws["A1"].font = BOLD
    ws["A2"] = f"Visio: {result.get('visio_file', '')}"
    ws["A3"] = f"FINAL: {result.get('final_file', '')}"
    ws["A4"] = (
        "Hard pair = exclusive >=4/5. Soft (orange): Path A only = AP#+site-family+"
        "floor OK+(closet-family|related desc). "
        "Soft fills recommend_visio_ap_name / recommend_visio_port; does not hard-pair. "
        "No Visio file edits in this script."
    )
    ws["A4"].fill = FILL_NOTE
    ws.merge_cells("A4:L4")

    ws["A6"] = "Monitor inventory coverage"
    ws["A6"].font = BOLD
    header = [
        "final_sheet", "dnac_names", "paired_AP", "unpaired", "soft_hints",
        "soft_AP_recommends", "soft_port_recommends", "100%_AP+SW+port",
        "AP_ok_SW/port_differ", "AP_very_likely", "not_the_same", "port_exact",
    ]
    _write_header(ws, 7, header)
    for offset, sheet in enumerate(COMPARE_SHEETS):
        item = stats[sheet]
        values = [
            sheet, item["dnac_names"], item["paired"], item["unpaired"], item["soft_hints"],
            item["soft_ap_rec"], item["soft_port_rec"], item["all_same"],
            item["partial"], item["likely"], item["diff"], item["port_exact"],
        ]
        for col, value in enumerate(values, 1):
            cell = ws.cell(8 + offset, col, value)
            if item["all_same"] == item["dnac_names"] and item["dnac_names"]:
                cell.fill = FILL_EXACT
            elif item["paired_pct"] >= 90:
                cell.fill = FILL_LIKELY
            else:
                cell.fill = FILL_DIFF

    row = 8 + len(COMPARE_SHEETS) + 2
    ws.cell(row, 1, "Visio inventory").font = BOLD
    ws.cell(row + 1, 1, "unique_visio_aps")
    ws.cell(row + 1, 2, result["visio_count"])
    ws.cell(row + 2, 1, "hard_paired_to_FINAL")
    ws.cell(row + 2, 2, len(result["used_visio"]))
    ws.cell(row + 2, 1).fill = FILL_EXACT
    ws.cell(row + 3, 1, "soft_path_A_hints")
    ws.cell(row + 3, 2, result.get("soft_hint_count", 0))
    ws.cell(row + 3, 1).fill = FILL_SOFT
    ws.cell(row + 4, 1, "visio_unpaired_after_soft")
    ws.cell(row + 4, 2, len(result["unpaired_visio"]))
    ws.cell(row + 4, 1).fill = FILL_DIFF
    ws.cell(row + 5, 1, "dnac_unpaired_rows")
    ws.cell(row + 5, 2, len(result["unpaired_dnac"]))
    ws.cell(row + 5, 1).fill = FILL_DIFF
    _autosize(ws, 12, {1: 40, 2: 16})


def write_detail_sheet(
    ws, title: str, rows: list[dict], header_row: int = 3, cols: list[str] | None = None
) -> None:
    cols = cols or DETAIL_COLS
    ws.cell(1, 1, title).font = BOLD
    _write_header(ws, header_row, cols)
    order = {ALL_SAME: 0, AP_LIKELY: 1, AP_OK_PARTIAL: 2, NO_DNAC: 3, DIFF: 4}
    ordered = sorted(
        rows,
        key=lambda r: (
            0 if r.get("soft_port_hint") else 1,
            order.get(r.get("match"), 9),
            r.get("final_sheet", ""),
            (r.get("dnac_ap_name") or "").upper(),
        ),
    )
    for offset, row in enumerate(ordered):
        fill = _fill_for(row)
        for col, name in enumerate(cols, 1):
            cell = ws.cell(header_row + 1 + offset, col, row.get(name, ""))
            if fill:
                cell.fill = fill
    _autosize(ws, len(cols), {1: 28, 2: 28, 4: 36, 5: 12, 6: 12, 11: 36, 27: 48})


def write_soft_sheet(ws, rows: list[dict]) -> None:
    soft_rows = [r for r in rows if r.get("soft_port_hint")]
    ws["A1"] = (
        "Unpaired (red) soft Path A hints — recommend_visio_ap_name / recommend_visio_port"
    )
    ws["A1"].font = BOLD
    ws["A2"] = (
        f"Count: {len(soft_rows)} "
        f"(AP recommend: {sum(1 for r in soft_rows if r.get('recommend_visio_ap_name'))}; "
        f"port recommend: {sum(1 for r in soft_rows if r.get('recommend_visio_port'))})"
    )
    ws["A2"].fill = FILL_SOFT
    write_detail_sheet(ws, ws["A1"].value, soft_rows, header_row=4)


def write_unpaired_visio(ws, unpaired: list[dict]) -> None:
    ws["A1"] = "Visio APs not used by hard pair or soft Path A hint"
    ws["A1"].font = BOLD
    ws["A2"] = f"Count: {len(unpaired)}"
    ws["A2"].fill = FILL_DIFF
    titles = ["visio_ap_name", "visio_switch", "visio_port", "page", "source_file", "reason"]
    _write_header(ws, 4, titles)
    for offset, ap in enumerate(unpaired):
        values = [
            ap["visio_ap_name"], ap.get("visio_switch", ""), ap.get("visio_port", ""),
            ap.get("page", ""), ap.get("source_file", ""),
            "Not used by hard >=4/5 pair or soft Path A hint",
        ]
        for col, value in enumerate(values, 1):
            ws.cell(5 + offset, col, value).fill = FILL_DIFF
    _autosize(ws, 6, {1: 40, 2: 36, 5: 55, 6: 48})


def write_unpaired_dnac(ws, unpaired: list[dict]) -> None:
    ws["A1"] = (
        "Monitor APs not hard-paired to Visio (includes soft Path A hints). "
        "ap_sources / in_* show DNAC, LLDP, NCE, PortConfig presence."
    )
    ws["A1"].font = BOLD
    ws["A2"] = f"Count: {len(unpaired)}"
    ws["A2"].fill = FILL_DIFF
    write_detail_sheet(
        ws,
        ws["A1"].value,
        unpaired,
        header_row=4,
        cols=UNPAIRED_MONITOR_COLS,
    )


def _save_wb(wb: Workbook, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(path.stem + "_new" + path.suffix)
        wb.save(alt)
        print(f"Original file locked; wrote {alt}")
        return alt


def write_workbook(path: Path, result: dict) -> tuple[dict[str, dict], Path]:
    if str(HERE) not in sys.path:
        sys.path.insert(0, str(HERE))
    from align_worklist import enrich_compare_result

    enrich_compare_result(result)
    stats = {sheet: sheet_summary(result["by_sheet"][sheet]) for sheet in COMPARE_SHEETS}
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary count"
    write_summary(ws, result, stats)
    # Alignment counts on summary
    counts = result.get("alignment_counts") or {}
    base_row = 20
    ws.cell(base_row, 1, "Alignment buckets").font = BOLD
    for i, (name, count) in enumerate(sorted(counts.items()), base_row + 1):
        ws.cell(i, 1, name)
        ws.cell(i, 2, count)
    write_detail_sheet(
        wb.create_sheet("All results"),
        "All FINAL rows — hard >=4/5; unpaired soft Path A + alignment",
        result["all_results"],
    )
    write_soft_sheet(wb.create_sheet("Soft Path A hints"), result["all_results"])
    for sheet in COMPARE_SHEETS:
        write_detail_sheet(
            wb.create_sheet(_short_sheet_title(sheet)),
            f"{sheet} — hard pair + soft Path A",
            result["by_sheet"][sheet],
        )
    write_unpaired_visio(wb.create_sheet("Visio unpaired"), result["unpaired_visio"])
    write_unpaired_dnac(wb.create_sheet("DNAC unpaired"), result["unpaired_dnac"])
    return stats, _save_wb(wb, path)


def self_check() -> int:
    print("canonicalize:", canonicalize_ap_name("LGM_2F_C4/R2/AP19"))
    assert canonicalize_ap_name("LGM_2F_C4/R2/AP19") == "LGM/2F/C4-R2/AP19"

    cases = [
        # Path B removed: exact desc but AP# differs → no soft match
        ("SSP_2F_DC-R2509/AP5-Near_SP0719", "SSP/2F/IDF-R3/AP4-Near_SP0719", None),
        # Same AP# but unrelated desc / no closet family → no soft match
        ("SSP_2F_DC-R2509/AP5-Near_SP0719", "SSP/2F/IDF-R3/AP5-Near_SPB05_02", None),
        # Path A: site similar + AP# + related Coal_* / closet
        ("CPS-COP/2F/CN-R1/AP1-Coal_Plant", "CPA-COP/2F/CN-R1/AP1-Coal_Control", "A"),
        # Path A after canonicalize: closet family C4
        ("LGM/2F/C4-R1/AP19", "LGM_2F_C4/R2/AP19", "A"),
        # Path A: site prefix PBY + AP# + desc prefix
        ("PBY-CTR/3F/PA-R1/AP1-1F_Con_Rm", "PBY-PhaseA_EqptRm-118/AP1-1F_Co", "A"),
        # Reject campus mismatch
        ("YLCSC/GF/C1-R1/AP1", "BPS-CCGT/GF/C1-R1/AP1-CCGT_H1_1F", None),
        # Reject floor mismatch with unrelated desc
        ("SSP/4F/C1-R1/AP3-DSB_Test_Rm_1", "SSP/GF/C1-R1/AP3-PQ_WS_3", None),
    ]
    for dnac, visio, expect in cases:
        info = evaluate_soft_match(dnac, visio)
        got = info["path"] if info else None
        print(f"  Path {got!s:4} expect {expect!s:4} | {dnac} <-> {visio}")
        assert got == expect, (dnac, visio, got, expect, info)

    visio = [
        {
            "visio_ap_name": "CPA-COP/2F/CN-R1/AP1-Coal_Control",
            "visio_key": B.normalize_name("CPA-COP/2F/CN-R1/AP1-Coal_Control"),
            "visio_port": "Gi1/0/46",
            "visio_switch": "",
        },
    ]
    items = [{"_uid": 1, "dnac_ap_name": "CPS-COP/2F/CN-R1/AP1-Coal_Plant", "dnac_port": ""}]
    soft = _assign_soft_hints(visio, items, used_visio=set())
    assert 1 in soft and soft[1]["path"] == "A"
    rec = recommend_ap_for_soft(items[0]["dnac_ap_name"], soft[1]["ap"]["visio_ap_name"])
    assert rec.startswith(REC_AP_PREFIX), rec
    print("Path A soft assign + AP recommend OK")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--visio", default="", help="Visio Excel path")
    parser.add_argument(
        "--monitor",
        "--final",
        dest="monitor",
        default="",
        help="AP_Source_Monitor.xlsx path (--final accepted for compatibility)",
    )
    parser.add_argument("--out", default="", help="Compare output Excel")
    parser.add_argument("--self-check", action="store_true")
    args = parser.parse_args(argv)

    if args.self_check:
        return self_check()

    visio_path = Path(args.visio) if args.visio else default_visio_xlsx()
    monitor_path = Path(args.monitor) if args.monitor else default_monitor_xlsx()
    out_path = Path(args.out) if args.out else default_out_xlsx()
    if not visio_path.is_absolute():
        visio_path = HERE / visio_path
    if not monitor_path.is_absolute():
        monitor_path = HERE / monitor_path
    if not out_path.is_absolute():
        out_path = HERE / out_path

    if not visio_path.exists():
        raise SystemExit(f"Visio workbook not found: {visio_path}")
    if not monitor_path.exists():
        raise SystemExit(f"AP Source Monitor workbook not found: {monitor_path}")

    print(f"Folder: {HERE}")
    print(f"Visio Excel:   {visio_path.name}")
    print(f"Monitor Excel: {monitor_path}")
    print(
        "Compare_DNAC_VISIO_Monitor: standalone; hard pair >=4/5; "
        "unpaired soft Path A; switch/port when neighbor_valid=yes"
    )

    visio_aps = B.load_visio_rows(visio_path)
    final_by_sheet = load_monitor_rows(monitor_path)
    result = compare_all_with_soft_ports(visio_aps, final_by_sheet)
    result["visio_file"] = str(visio_path)
    result["final_file"] = str(monitor_path)
    result["monitor_file"] = str(monitor_path)
    stats, written = write_workbook(out_path, result)
    print(f"Wrote: {written}")
    # Dedicated alignment worklist + JSON/TXT record next to compare Excel
    if str(HERE) not in sys.path:
        sys.path.insert(0, str(HERE))
    from align_worklist import write_alignment_logs, write_alignment_workbook

    align_xlsx = out_path.parent / "03_Alignment_Worklist.xlsx"
    align_stem = out_path.parent / "03_Alignment_Worklist"
    meta = {"stamp": datetime.now().strftime("%Y%m%d_%H%M%S"), "notes": [
        "Step 03 alignment record (no Visio edits).",
        f"Compare: {written}",
    ]}
    align_written = write_alignment_workbook(align_xlsx, result, meta)
    aj, at = write_alignment_logs(align_stem, result, meta)
    print(f"Alignment Excel: {align_written}")
    print(f"Alignment JSON:  {aj}")
    print(f"Alignment TXT:   {at}")
    print(f"Monitor APs: {len(final_by_sheet[MONITOR_SHEET_NAME])}")
    print(f"Hard paired Visio: {len(result['used_visio'])}")
    print(f"Soft Path A hints: {result['soft_hint_count']}")
    print(f"Monitor unpaired rows: {len(result['unpaired_dnac'])}")
    print(f"Alignment buckets: {result.get('alignment_counts')}")
    for sheet in COMPARE_SHEETS:
        item = stats[sheet]
        print(
            f"  {sheet}: paired={item['paired']}/{item['dnac_names']} "
            f"soft={item['soft_hints']} ap_rec={item['soft_ap_rec']} "
            f"port_rec={item['soft_port_rec']}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
