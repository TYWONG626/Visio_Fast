# -*- coding: utf-8 -*-
# =============================================================================
# PORTABLE PATHS — edit these if you move this Test folder to another PC/path
# =============================================================================
# Most paths are relative to HERE (this file's folder = the Test folder).
# After copying the whole Test folder elsewhere, keep this layout beside this .py:
#   Visio.xlsx                              ← from Visio.py
#   AP_Source_Monitor.xlsx                  ← from Monitor_AP_Sources.py
#   CDN(all have vsdx)/                     ← Visio drawings (optional apply path)
#   Aspose.License.txt      ← Aspose license (DEFAULT_LICENSE)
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
from functools import lru_cache
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
_SCRIPTS = ROOT / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import (  # noqa: E402
    apply_visio_ip_geom_grades,
    arbitrate_mac,
    assign_visio_ap_ips,
    canonical_visio_ip,
    classify_reach_state,
    collapse_port_typos,
    grade_visio_ip_for_edit,
    is_lifecycle_tainted,
    normalize_ip,
    normalize_mac,
    pick_controller_reachability,
    pick_live_uplink,
    port_exact_match as _common_port_exact_match,
    sources_present_slug,
    catalog_identity_key,
    trusted_ap_ip_live,
)
import common as _common  # noqa: E402

# Shared site alias map (approved exception: ST1 and SWS are old/new names of
# the same site — see common.SITE_ALIASES). compare_core and common share the
# SAME dict so every downstream module sees it.
SITE_ALIASES = _common.SITE_ALIASES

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
# Exact / 5-of-5 → 1.0. The one approved exception: ST1 and SWS are the old
# and new names of the same site, so a pair that differs only by that alias
# scores 0.99 (0.01 deducted). 4-of-5 → PAIR_LIKELY_SCORE (yellow). Below 4
# matching elements → no pair.
PAIR_MIN = 0.90
PAIR_LIKELY_SCORE = 0.95
PAIR_SITE_ALIAS_SCORE = 0.99
SWITCH_LIKELY_MIN = 0.92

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

REC_AP_PREFIX = "Update Visio AP name to match catalog: "
REC_PORT_UPDATE_PREFIX = "Update Visio port to: "
REC_PORT_ADD_PREFIX = "Add Visio port: "

# Same-place Visio rename.
# True: when exactly two catalog names share closet, room text, and IP, the AP
# numbers differ, one side is up and the other is down, and only the down name
# is already on a Visio shape, that shape's recommend becomes the up hostname.
# The up name is not added as a second shape. The existing label writer
# (format_ap_name_like_old) still lays the text out.
# False: leave recommends as they are today (separator fixes only; AP2 stays AP2).
# Flipping this does not undo a drawing already saved. Restore the previous
# work\CDN\Vn folder for that.
SAME_PLACE_VISIO_RENAME = True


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


def _first_ipv4(text: str) -> str:
    match = re.search(r"\d{1,3}(?:\.\d{1,3}){3}", clean(text))
    return match.group(0) if match else ""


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
    text = collapse_port_typos(port).upper().replace(" ", "")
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


def _compare_parsed_parts(
    left_parts: dict[str, str],
    right_parts: dict[str, str],
) -> tuple[int, int, dict[str, bool | str], bool]:
    """Same element compare as compare_ap_elements, using already parsed names."""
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


def compare_ap_elements(left: str, right: str) -> tuple[int, int, dict[str, bool | str], bool]:
    """Return (matched, considered, per-field detail, st1_sws_alias_only_site).

    Each of the 5 elements is compared when at least one side has a value.
    ST1 and SWS count as the same site.
    """
    return _compare_parsed_parts(parse_ap_elements(left), parse_ap_elements(right))


@lru_cache(maxsize=200_000)
def _normalize_name_cached(name: str) -> str:
    return normalize_name(name)


@lru_cache(maxsize=200_000)
def _parse_ap_elements_cached(name: str) -> tuple[str, str, str, str, str]:
    parts = parse_ap_elements(name)
    return (parts["site"], parts["floor"], parts["closet"], parts["ap_num"], parts["desc"])


def _parts_dict(parts: tuple[str, str, str, str, str]) -> dict[str, str]:
    return {
        "site": parts[0],
        "floor": parts[1],
        "closet": parts[2],
        "ap_num": parts[3],
        "desc": parts[4],
    }


@lru_cache(maxsize=500_000)
def _ap_similarity_cached(left: str, right: str) -> float:
    """Identical to the old ap_similarity body; cache is speed only."""
    a = _normalize_name_cached(left)
    b = _normalize_name_cached(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    matched, considered, _detail, site_alias_only = _compare_parsed_parts(
        _parts_dict(_parse_ap_elements_cached(left)),
        _parts_dict(_parse_ap_elements_cached(right)),
    )
    if considered >= 5 and matched >= 4:
        if matched >= 5:
            return PAIR_SITE_ALIAS_SCORE if site_alias_only else 1.0
        return PAIR_LIKELY_SCORE
    if considered < 5 and considered >= 3 and matched == considered:
        return PAIR_SITE_ALIAS_SCORE if site_alias_only else 1.0
    return 0.0


def ap_similarity(left: str, right: str) -> float:
    """Structured AP similarity for pairing.

    - Identical normalised name → 1.0
    - 5 comparable elements all match → 1.0 (0.99 if only ST1↔SWS differs)
    - Exactly 4 of 5 match → PAIR_LIKELY_SCORE (yellow)
    - Short names: every present element matches (≥3) → 1.0 / 0.99
    - Otherwise → 0.0 (do not pair; avoids SequenceMatcher false positives)
    """
    return _ap_similarity_cached(str(left or ""), str(right or ""))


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
    return _common_port_exact_match(left, right)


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
    *,
    pair_method: str = "",
    port_linkage_tier: str = "",
    pair_confidence: str = "",
) -> str:
    if not paired:
        return ""
    try:
        from common import visio_pair_detect_only
    except ImportError:
        visio_pair_detect_only = None  # type: ignore
    if visio_pair_detect_only and visio_pair_detect_only(
        pair_method, port_linkage_tier, pair_confidence
    ):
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

def _is_potential_high_flag(value) -> bool:
    text = clean(value).casefold()
    return text in {"high", "yes", "y", "true", "1"}


def _copy_link_fields(src: dict, dst: dict) -> None:
    """Keep Links-sheet IP/glue when Shapes row wins merge (conflict-safe compare)."""
    if not canonical_visio_ip(clean(src.get("visio_ip")), clean(src.get("visio_ip_canon"))):
        return
    dst["visio_ip_link"] = clean(src.get("visio_ip"))
    dst["visio_ip_link_canon"] = clean(src.get("visio_ip_canon"))
    dst["visio_ip_link_from"] = clean(src.get("visio_ip_from"))
    dst["visio_ip_link_glue_audit"] = clean(src.get("glue_audit") or src.get("visio_ip_link_glue_audit"))
    dst["visio_ip_link_tripod_ok"] = clean(src.get("tripod_ok") or src.get("visio_ip_link_tripod_ok"))
    dst["visio_ip_pairing_status"] = clean(src.get("visio_ip_pairing_status")) or dst.get(
        "visio_ip_pairing_status"
    )
    dst["visio_ip_pairing_detail"] = clean(src.get("visio_ip_pairing_detail")) or dst.get(
        "visio_ip_pairing_detail"
    )
    dst["visio_pair_method"] = dst.get("visio_pair_method") or clean(src.get("pair_method"))


def reconcile_visio_ip_conflicts(rows: list[dict]) -> None:
    """If Links and Shapes disagree on IP, compare using the drawing IP that mismatches catalog."""
    for row in rows or []:
        main = canonical_visio_ip(clean(row.get("visio_ip")), clean(row.get("visio_ip_canon")))
        link = canonical_visio_ip(
            clean(row.get("visio_ip_link")),
            clean(row.get("visio_ip_link_canon")),
        )
        if not main or not link or main == link:
            row.pop("visio_ip_conflict", None)
            continue
        row["visio_ip_conflict"] = "yes"
        row["visio_ip_alt"] = link
        glue = clean(row.get("visio_ip_link_glue_audit"))
        from_link = clean(row.get("visio_ip_link_from"))
        weak_glue = "glue_reglue" in from_link or "ip_far" in glue or clean(row.get("visio_ip_link_tripod_ok")) in {
            "no",
            "partial",
        }
        row["visio_ip"] = link if weak_glue else main
        if weak_glue:
            row["visio_ip_from"] = from_link or row.get("visio_ip_from")
        if not clean(row.get("visio_ip_read")):
            row["visio_ip_read"] = "exact"


def load_visio_rows(
    path: Path,
    *,
    include_potential_high: bool = False,
    trust_soft_port_links: bool = False,
    progress: str = "02a",
) -> list[dict]:
    """Unique Visio APs with switch/port + shape ids (from Links when present).

    Confirmed ``kind=ap`` rows always load. High potential APs (missing APn on
    the Visio name) load only when ``include_potential_high`` is True — used by
    the 05 report. Low potential stays out. 03 / 04 keep the default False
    so those names are not soft-paired or rewritten.

    Sheet ``Soft port links`` (02a) is always read for metadata. Ports from that
    sheet affect compare only when ``trust_soft_port_links`` is True (pipeline ``--soft``).
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    by_key: dict[str, dict] = {}

    def _add(
        ap_name: str,
        switch: str,
        port: str,
        page: str,
        source: str,
        extra: dict | None = None,
        *,
        potential_high: bool = False,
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
            "potential_high": "yes" if potential_high else "",
            "visio_kind": "potential-ap" if potential_high else "ap",
        }
        if extra:
            row.update(extra)
            if potential_high:
                row["potential_high"] = "yes"
                row["visio_kind"] = "potential-ap"
        if key in by_key:
            cur = by_key[key]
            # A confirmed AP wins over a high-potential plate with the same key.
            if cur.get("potential_high") == "yes" and not potential_high:
                row["visio_count"] = cur["visio_count"] + 1
                by_key[key] = row
                return
            if potential_high and cur.get("potential_high") != "yes":
                cur["visio_count"] += 1
                return
            cur["visio_count"] += 1
            richer = (row["visio_port"] and not cur["visio_port"]) or (
                row["visio_switch"] and not cur["visio_switch"]
            ) or (row.get("ap_shape_id") and not cur.get("ap_shape_id"))
            if richer:
                _copy_link_fields(cur, row)
                row["visio_count"] = cur["visio_count"]
                by_key[key] = row
                return
            alt = normalize_ip(clean(row.get("visio_ip")))
            main = normalize_ip(clean(cur.get("visio_ip")))
            if alt and main and alt != main:
                cur["visio_ip_alt"] = clean(row.get("visio_ip"))
                cur["visio_ip_conflict"] = "yes"
            return
        by_key[key] = row

    if "Links" in wb.sheetnames:
        ws = wb["Links"]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        readiness_tier_i = header.get("readiness_tier")
        for row in rows:
            rt = clean(_cell(row, readiness_tier_i)) if readiness_tier_i is not None else ""
            # A name and an AP icon are a Visio record even with no address
            # and no port. Other ignore rows stay out of 03.
            icon = clean(_cell(row, header.get("ap_icon"))).casefold()
            if rt == "ignore" and icon != "yes":
                continue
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
                    "visio_ip": _cell(row, header.get("visio_ip")),
                    "visio_ip_drawn": _cell(row, header.get("visio_ip_drawn")),
                    "visio_ip_canon": _cell(row, header.get("visio_ip_canon")),
                    "visio_ip_read": _cell(row, header.get("visio_ip_read")),
                    "visio_ip_shape_id": _cell(row, header.get("visio_ip_shape_id")),
                    "visio_ip_from": _cell(row, header.get("visio_ip_from")),
                    "visio_ip_geom": _cell(row, header.get("visio_ip_geom")),
                    "port_linkage_tier": _cell(row, header.get("port_linkage_tier")),
                    "pair_confidence": _cell(row, header.get("pair_confidence")),
                    "readiness_tier": rt,
                    "readiness_score": _cell(row, header.get("readiness_score")),
                    "readiness_detail": _cell(row, header.get("readiness_detail")),
                    "glue_audit": _cell(row, header.get("glue_audit")),
                    "tripod_ok": _cell(row, header.get("tripod_ok")),
                    "visio_ip_flags": _cell(row, header.get("visio_ip_flags")),
                    "ip_pair_tier": _cell(row, header.get("ip_pair_tier")),
                    "ap_icon": _cell(row, header.get("ap_icon")),
                    "visio_layout": _cell(row, header.get("visio_layout")),
                    "visio_ip_pairing_status": _cell(row, header.get("visio_ip_pairing_status")),
                    "visio_ip_pairing_detail": _cell(row, header.get("visio_ip_pairing_detail")),
                },
            )

    if "Soft port links" in wb.sheetnames:
        ws = wb["Soft port links"]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        for row in rows:
            ap_name = _cell(row, header.get("ap_name"))
            if not ap_name:
                continue
            key = normalize_name(display_name(ap_name))
            port = clean(_cell(row, header.get("port")))
            switch = clean(_cell(row, header.get("switch_name")))
            why = clean(_cell(row, header.get("why_not_certified")))
            pm = clean(_cell(row, header.get("pair_method"))) or "soft_port_link"
            soft_extra = {
                "visio_soft_port_link": "yes",
                "visio_port_candidate": port,
                "visio_port_candidate_switch": switch,
                "soft_port_reason": why,
                "pair_method": pm,
                "pair_confidence": clean(_cell(row, header.get("pair_confidence"))),
                "port_linkage_tier": "soft_port_link",
                "ap_shape_id": _cell(row, header.get("ap_shape_id")),
                "interface_shape_id": _cell(row, header.get("interface_shape_id")),
                "ap_text": _cell(row, header.get("ap_text")),
                "interface_text": _cell(row, header.get("interface_text")),
                "visio_ip": _cell(row, header.get("visio_ip")),
                "visio_ip_read": _cell(row, header.get("visio_ip_read")),
                "page_index": _cell(row, header.get("page_index")),
            }
            if trust_soft_port_links and port:
                soft_extra["visio_soft_port_link"] = "promoted"
                soft_extra["port_linkage_tier"] = "soft_promoted"
                _add(
                    ap_name,
                    switch,
                    port,
                    _cell(row, header.get("page")),
                    _cell(row, header.get("source_file")),
                    soft_extra,
                )
            elif key in by_key:
                cur = by_key[key]
                for k, v in soft_extra.items():
                    if v:
                        cur[k] = v
            else:
                _add(
                    ap_name,
                    "",
                    "",
                    _cell(row, header.get("page")),
                    _cell(row, header.get("source_file")),
                    soft_extra,
                )

    if "Shapes" in wb.sheetnames:
        ws = wb["Shapes"]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        kind_i = header.get("kind")
        tier_i = header.get("potential_tier")
        readiness_tier_i = header.get("readiness_tier")
        for row in rows:
            kind = _cell(row, kind_i).lower()
            if kind == "ap":
                rt = clean(_cell(row, readiness_tier_i)) if readiness_tier_i is not None else ""
                if rt in {"ignore", "high"}:
                    continue
                potential_high = False
            elif include_potential_high and kind == "potential-ap":
                # Shapes often has no potential_tier column. Do not default that
                # missing cell to high — that would pull Potential APs (low) in.
                # High plates are loaded from the Potential APs sheet below.
                if tier_i is None:
                    continue
                if not _is_potential_high_flag(_cell(row, tier_i)):
                    continue
                potential_high = True
            else:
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
                    "visio_ip": _cell(row, header.get("visio_ip")),
                    "visio_ip_read": _cell(row, header.get("visio_ip_read")),
                    "visio_ip_shape_id": _cell(row, header.get("visio_ip_shape_id")),
                    "visio_ip_from": _cell(row, header.get("visio_ip_from")),
                    "visio_ip_geom": _cell(row, header.get("visio_ip_geom")),
                    "port_linkage_tier": _cell(row, header.get("port_linkage_tier")),
                    "pair_method": _cell(row, header.get("pair_method")),
                    "pair_confidence": _cell(row, header.get("pair_confidence")),
                    "potential_tier": _cell(row, tier_i) if potential_high else "",
                },
                potential_high=potential_high,
            )

    if include_potential_high and "Potential APs" in wb.sheetnames:
        ws = wb["Potential APs"]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        for row in rows:
            tier = _cell(row, header.get("potential_tier")) or "high"
            if not _is_potential_high_flag(tier):
                continue
            _add(
                _cell(row, header.get("ap_name")) or _cell(row, header.get("text")),
                _cell(row, header.get("switch_name")),
                _cell(row, header.get("port")),
                _cell(row, header.get("page")),
                _cell(row, header.get("source_file")),
                {
                    "ap_shape_id": _cell(row, header.get("shape_id") or header.get("ap_shape_id")),
                    "ap_text": _cell(row, header.get("text")),
                    "pair_method": _cell(row, header.get("pair_method")),
                    "pair_confidence": _cell(row, header.get("pair_confidence")),
                    "potential_tier": tier,
                    "visio_ip": _cell(row, header.get("visio_ip")),
                    "visio_ip_read": _cell(row, header.get("visio_ip_read")),
                    "visio_ip_from": _cell(row, header.get("visio_ip_from")),
                    "visio_ip_geom": _cell(row, header.get("visio_ip_geom")),
                    "port_linkage_tier": _cell(row, header.get("port_linkage_tier")),
                },
                potential_high=True,
            )

    wb.close()
    if not by_key:
        raise SystemExit(f"No Visio AP rows found in {path}")
    rows = list(by_key.values())
    assign_visio_ap_ips(rows, progress=progress)
    reconcile_visio_ip_conflicts(rows)
    apply_visio_ip_geom_grades(rows)
    return rows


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


def _catalog_uplink_trust_label(item: dict) -> str:
    src = clean(item.get("catalog_uplink_source") or item.get("monitor_switch_source"))
    if not src:
        return ""
    if src.upper() == "DNAC":
        return "dnac"
    return src


def load_export_policy(manifest_path: Path | None) -> dict:
    """Mixed-age / stale LLDP policy for catalog uplink pick (compare only)."""
    policy: dict = {
        "mixed_export_sources": False,
        "prefer_dnac_over_lldp": False,
        "lldp_older_than_controller": False,
        "controller_day": "",
        "lldp_day": "",
    }
    if not manifest_path or not manifest_path.is_file():
        return policy
    try:
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return policy
    policy["mixed_export_sources"] = bool(manifest.get("mixed_export_sources"))
    dates = manifest.get("export_dates") or {}
    ctrl = clean(dates.get("DNAC") or dates.get("NCE") or "")
    lldp = clean(dates.get("LLDP") or "")
    policy["controller_day"] = ctrl
    policy["lldp_day"] = lldp
    if ctrl and lldp and lldp < ctrl:
        policy["lldp_older_than_controller"] = True
    policy["prefer_dnac_over_lldp"] = bool(
        policy["mixed_export_sources"] or policy["lldp_older_than_controller"]
    )
    return policy


def _item_monitor_catalog_ip(item: dict) -> str:
    """Normalized catalog IP for duplicate name+IP grouping (monitor row fields)."""
    tip, _ = trusted_ap_ip_live(
        clean(item.get("ap_vendor") or ""),
        clean(item.get("switch_vendor") or ""),
        item.get("DNAC_ip") or "",
        item.get("NCE_ip") or "",
        item.get("LLDP_ip") or "",
        item.get("DNAC_reachability") or "",
        item.get("NCE_reachability") or "",
        item.get("LLDP_reachability") or "",
    )
    if tip:
        return normalize_ip(tip)
    return normalize_ip(item.get("ip") or "") or normalize_ip(item.get("DNAC_ip") or "")


def _same_name_ip_dup_key_suffix(mac: str, excel_row: int) -> str:
    if mac:
        return f"|dup:{mac}"
    return f"|row:{excel_row}"


def _keep_same_name_same_ip_duplicate(
    ap: str,
    ip_n: str,
    mac: str,
    identity_class: str,
    base_uniq: str,
    siblings: list[dict],
    excel_row: int,
) -> str | None:
    """When identity key collides but MAC differs, keep twin rows (same name + IP)."""
    if not ip_n or not base_uniq:
        return None
    if clean(identity_class).casefold() != "same_source_name_conflict":
        return None
    nm = normalize_name(ap)
    if not nm:
        return None
    for ex in siblings:
        if normalize_name(ex.get("dnac_ap_name") or "") != nm:
            continue
        ex_ip = _item_monitor_catalog_ip(ex)
        if ex_ip != ip_n:
            continue
        ex_mac = normalize_mac(ex.get("DNAC_mac") or "")
        if mac and ex_mac and mac == ex_mac:
            return None
        return _same_name_ip_dup_key_suffix(mac, excel_row)
    return None


def load_monitor_rows(
    path: Path,
    *,
    export_policy: dict | None = None,
) -> dict[str, list[dict]]:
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
    ip_col = _col(header, "ip", "ip_candidates")

    is_presence = _col(header, "DNAC_switch", "in_DNAC") is not None
    items: list[dict] = []
    seen_keys: set[str] = set()
    siblings_by_base: dict[str, list[dict]] = {}
    policy = export_policy or {}
    skip_stale_lldp_neighbor = bool(
        policy.get("prefer_dnac_over_lldp")
        and policy.get("lldp_older_than_controller")
    )

    for excel_row, row in enumerate(rows, start=2):
        ap = display_name(_cell(row, ap_col))
        if not ap:
            continue
        key = normalize_name(ap)
        if not key:
            continue
        row_vendor = clean(_cell(row, _col(header, "ap_vendor")))
        sp_text = clean(_cell(row, _col(header, "sources_present")))

        dnac_sw = ""
        dnac_port = ""
        switch_source = ""
        sources_present: list[str] = []
        # Per-source uplinks (valid neighbors only) — kept separately so a
        # disagreement between sources that are up can block auto-edits later.
        src_uplinks: dict[str, tuple[str, str]] = {}

        if is_presence:
            for flag in SOURCE_FLAGS:
                if _source_yes_no(row, header, flag) == "yes":
                    sources_present.append(flag)
            if _is_yes(_cell(row, _col(header, "DNAC_neighbor_valid"))):
                _sw = display_name(_cell(row, _col(header, "DNAC_switch")))
                _pt = clean(_cell(row, _col(header, "DNAC_port")))
                if _sw or _pt:
                    src_uplinks["DNAC"] = (_sw, _pt)
            if _is_yes(_cell(row, _col(header, "LLDP_neighbor_valid"))):
                lldp_sw = display_name(_cell(row, _col(header, "LLDP_switch")))
                lldp_pt = clean(_cell(row, _col(header, "LLDP_port")))
                use_lldp = bool(lldp_sw or lldp_pt)
                if skip_stale_lldp_neighbor and src_uplinks.get("DNAC"):
                    use_lldp = False
                if use_lldp:
                    src_uplinks["LLDP"] = (lldp_sw, lldp_pt)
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
                    src_uplinks[src] = (dnac_sw, dnac_port)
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

        # Trusted port is an up source. A down CDP neighbor does not win over
        # LLDP, and it is not copied when LLDP has no neighbor.
        dnac_sw, dnac_port, switch_source = pick_live_uplink(
            src_uplinks,
            dnac_status=dnac_reach,
            nce_status=nce_reach,
            lldp_status=lldp_reach,
            prefer_dnac_over_lldp=bool(policy.get("prefer_dnac_over_lldp")),
        )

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
        dnac_tags = clean(_cell(row, _col(header, "DNAC_tags"))) if is_presence else ""
        dnac_name_alt = clean(_cell(row, _col(header, "DNAC_name"))) if is_presence else ""
        nce_name_alt = clean(_cell(row, _col(header, "NCE_name"))) if is_presence else ""
        lldp_name_alt = clean(_cell(row, _col(header, "LLDP_name"))) if is_presence else ""
        lifecycle_raw = (
            clean(_cell(row, _col(header, "lifecycle_tainted"))) if is_presence else ""
        )
        dnac_life = (
            clean(_cell(row, _col(header, "DNAC_lifecycle_tainted")))
            if is_presence
            else ""
        )
        nce_life = (
            clean(_cell(row, _col(header, "NCE_lifecycle_tainted")))
            if is_presence
            else ""
        )
        lifecycle_tainted = (
            "yes"
            if _is_yes(lifecycle_raw)
            or _is_yes(dnac_life)
            or _is_yes(nce_life)
            or is_lifecycle_tainted(dnac_tags, ap)
            else "no"
        )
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
            dnac_tainted=_is_yes(dnac_life) or is_lifecycle_tainted(dnac_tags, ap),
            nce_tainted=_is_yes(nce_life),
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

        identity_slug = sources_present_slug(
            sp_text or ("; ".join(sources_present) if sources_present else ""),
            in_dnac=in_dnac,
            in_nce=in_nce,
            in_lldp=in_lldp,
        )
        identity_class = clean(_cell(row, _col(header, "identity_class")))
        mac = normalize_mac(_cell(row, _col(header, "DNAC_mac")))
        ip_n = (
            normalize_ip(_cell(row, ip_col) if ip_col is not None else "")
            or normalize_ip(_cell(row, _col(header, "DNAC_ip")))
            or normalize_ip(_cell(row, _col(header, "NCE_ip")))
            or normalize_ip(_cell(row, _col(header, "LLDP_ip")))
        )
        base_uniq = catalog_identity_key(
            ap,
            ap_vendor,
            sp_text,
            in_dnac=in_dnac,
            in_nce=in_nce,
            in_lldp=in_lldp,
        )
        if not base_uniq:
            continue
        row_uniq = base_uniq
        keep_dup = False
        if base_uniq in seen_keys:
            suffix = _keep_same_name_same_ip_duplicate(
                ap,
                ip_n,
                mac,
                identity_class,
                base_uniq,
                siblings_by_base.get(base_uniq, []),
                excel_row,
            )
            if not suffix:
                continue
            row_uniq = f"{base_uniq}{suffix}"
            if row_uniq in seen_keys:
                continue
            keep_dup = True
        seen_keys.add(row_uniq)

        item = {
                "final_sheet": MONITOR_SHEET_NAME,
                "final_row": excel_row,
                "dnac_ap_name": ap,
                "dnac_key": key,
                "catalog_identity_key": row_uniq,
                "catalog_identity_base": base_uniq,
                "same_name_ip_duplicate": "yes" if keep_dup else "",
                "identity_sources": identity_slug,
                "map_ap_name": "",
                "solar_ap_name": "",
                "dnac_switch": dnac_sw,
                "dnac_port": dnac_port,
                "dnac_switch_raw": dnac_sw,
                "dnac_port_raw": dnac_port,
                "src_uplinks": src_uplinks,
                "prefer_dnac_over_lldp": bool(policy.get("prefer_dnac_over_lldp")),
                "catalog_uplink_source": switch_source,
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
                "DNAC_tags": dnac_tags,
                "DNAC_name": dnac_name_alt,
                "NCE_name": nce_name_alt,
                "LLDP_name": lldp_name_alt,
                "lifecycle_tainted": lifecycle_tainted,
                "DNAC_lifecycle_tainted": dnac_life or (
                    "yes"
                    if is_lifecycle_tainted(dnac_tags, ap) and in_dnac == "yes"
                    else ("no" if in_dnac == "yes" else "")
                ),
                "NCE_lifecycle_tainted": nce_life
                or ("no" if in_nce == "yes" else ""),
                "ip": _first_ipv4(_cell(row, ip_col) if ip_col is not None else ""),
                "DNAC_ip": normalize_ip(_cell(row, _col(header, "DNAC_ip"))),
                "NCE_ip": normalize_ip(_cell(row, _col(header, "NCE_ip"))),
                "LLDP_ip": normalize_ip(_cell(row, _col(header, "LLDP_ip"))),
                "DNAC_mac": mac or normalize_mac(_cell(row, _col(header, "DNAC_mac"))),
                "NCE_mac": normalize_mac(_cell(row, _col(header, "NCE_mac"))),
                "LLDP_mac": normalize_mac(_cell(row, _col(header, "LLDP_mac"))),
                "mac_verdict": clean(_cell(row, _col(header, "mac_verdict"))),
                "identity_class": identity_class,
                "needs_person": clean(_cell(row, _col(header, "needs_person"))),
                "same_name_group": clean(_cell(row, _col(header, "same_name_group"))),
                "related_ap_names": clean(_cell(row, _col(header, "related_ap_names"))),
                "review_tag": clean(_cell(row, _col(header, "review_tag"))),
            }
        items.append(item)
        siblings = siblings_by_base.setdefault(base_uniq, [])
        if keep_dup:
            for sib in siblings:
                sib["same_name_ip_duplicate"] = "yes"
        siblings.append(item)

    # Presence often has only ip_candidates. Catalog has DNAC_ip / NCE_ip /
    # LLDP_ip, which trusted_ap_ip needs before Visio IP can be edited.
    if "Catalog" in wb.sheetnames:
        cat_ws = wb["Catalog"]
        cat_rows = cat_ws.iter_rows(values_only=True)
        cat_header = _header_map_ci(next(cat_rows))
        cat_ap = _col(cat_header, "ap_name")
        if cat_ap is not None:
            by_key: dict[str, dict] = {}
            for crow in cat_rows:
                name = display_name(_cell(crow, cat_ap))
                key = normalize_name(name)
                if not key:
                    continue
                vendor = clean(_cell(crow, _col(cat_header, "ap_vendor")))
                sp = clean(_cell(crow, _col(cat_header, "sources_present")))
                in_d = _cell(crow, _col(cat_header, "in_DNAC")) or "no"
                in_n = _cell(crow, _col(cat_header, "in_NCE")) or "no"
                in_l = _cell(crow, _col(cat_header, "in_LLDP")) or "no"
                uniq = catalog_identity_key(
                    name, vendor, sp, in_dnac=in_d, in_nce=in_n, in_lldp=in_l
                )
                if not uniq:
                    continue
                by_key[uniq] = {
                    "ip": normalize_ip(
                        _cell(crow, _col(cat_header, "ip", "ip_candidates"))
                    ),
                    "DNAC_ip": normalize_ip(_cell(crow, _col(cat_header, "DNAC_ip"))),
                    "NCE_ip": normalize_ip(_cell(crow, _col(cat_header, "NCE_ip"))),
                    "LLDP_ip": normalize_ip(_cell(crow, _col(cat_header, "LLDP_ip"))),
                    "DNAC_mac": normalize_mac(_cell(crow, _col(cat_header, "DNAC_mac"))),
                    "NCE_mac": normalize_mac(_cell(crow, _col(cat_header, "NCE_mac"))),
                    "LLDP_mac": normalize_mac(_cell(crow, _col(cat_header, "LLDP_mac"))),
                    "mac_verdict": clean(_cell(crow, _col(cat_header, "mac_verdict"))),
                    "identity_class": clean(
                        _cell(crow, _col(cat_header, "identity_class"))
                    ),
                    "needs_person": clean(
                        _cell(crow, _col(cat_header, "needs_person"))
                    ),
                    "same_name_group": clean(
                        _cell(crow, _col(cat_header, "same_name_group"))
                    ),
                    "related_ap_names": clean(
                        _cell(crow, _col(cat_header, "related_ap_names"))
                    ),
                    "review_tag": clean(_cell(crow, _col(cat_header, "review_tag"))),
                    "DNAC_tags": clean(_cell(crow, _col(cat_header, "DNAC_tags"))),
                    "DNAC_name": clean(_cell(crow, _col(cat_header, "DNAC_name"))),
                    "NCE_name": clean(_cell(crow, _col(cat_header, "NCE_name"))),
                    "LLDP_name": clean(_cell(crow, _col(cat_header, "LLDP_name"))),
                    "lifecycle_tainted": clean(
                        _cell(crow, _col(cat_header, "lifecycle_tainted"))
                    ),
                    "DNAC_lifecycle_tainted": clean(
                        _cell(crow, _col(cat_header, "DNAC_lifecycle_tainted"))
                    ),
                    "NCE_lifecycle_tainted": clean(
                        _cell(crow, _col(cat_header, "NCE_lifecycle_tainted"))
                    ),
                }
            for item in items:
                key = item.get("dnac_key") or normalize_name(
                    item.get("dnac_ap_name") or ""
                )
                vendor = clean(item.get("ap_vendor") or "")
                uniq = item.get("catalog_identity_key") or catalog_identity_key(
                    item.get("dnac_ap_name") or "",
                    vendor,
                    item.get("identity_sources") or item.get("ap_sources") or "",
                    in_dnac=item.get("in_DNAC"),
                    in_nce=item.get("in_NCE"),
                    in_lldp=item.get("in_LLDP"),
                )
                base = item.get("catalog_identity_base") or uniq
                # Never fall back to bare hostname when this row has a vendor —
                # twins share a name and must not borrow the sibling's IP/MAC.
                cat = (
                    by_key.get(uniq)
                    or by_key.get(base)
                    or ({} if vendor else (by_key.get(key) or {}))
                )
                in_dnac = _is_yes(item.get("in_DNAC"))
                in_nce = _is_yes(item.get("in_NCE"))
                in_lldp = _is_yes(item.get("in_LLDP"))
                if in_dnac and not item.get("DNAC_ip") and cat.get("DNAC_ip"):
                    item["DNAC_ip"] = cat["DNAC_ip"]
                if in_nce and not item.get("NCE_ip") and cat.get("NCE_ip"):
                    item["NCE_ip"] = cat["NCE_ip"]
                if in_lldp and not item.get("LLDP_ip") and cat.get("LLDP_ip"):
                    item["LLDP_ip"] = cat["LLDP_ip"]
                if not item.get("ip") and cat.get("ip"):
                    item["ip"] = cat["ip"]
                if in_dnac and not item.get("DNAC_mac") and cat.get("DNAC_mac"):
                    item["DNAC_mac"] = cat["DNAC_mac"]
                if in_nce and not item.get("NCE_mac") and cat.get("NCE_mac"):
                    item["NCE_mac"] = cat["NCE_mac"]
                if in_lldp and not item.get("LLDP_mac") and cat.get("LLDP_mac"):
                    item["LLDP_mac"] = cat["LLDP_mac"]
                if cat.get("mac_verdict"):
                    item["mac_verdict"] = cat["mac_verdict"]
                for id_col in (
                    "identity_class",
                    "needs_person",
                    "same_name_group",
                    "related_ap_names",
                    "review_tag",
                ):
                    if cat.get(id_col) and (
                        not item.get(id_col) or item.get(id_col) in {"", "ok", "no"}
                    ):
                        item[id_col] = cat[id_col]
                if not item.get("DNAC_tags") and cat.get("DNAC_tags"):
                    item["DNAC_tags"] = cat["DNAC_tags"]
                for alias_col in ("DNAC_name", "NCE_name", "LLDP_name"):
                    if not item.get(alias_col) and cat.get(alias_col):
                        item[alias_col] = cat[alias_col]
                if (
                    not _is_yes(item.get("lifecycle_tainted"))
                    and cat.get("lifecycle_tainted")
                ):
                    item["lifecycle_tainted"] = cat["lifecycle_tainted"]
                if not item.get("DNAC_lifecycle_tainted") and cat.get(
                    "DNAC_lifecycle_tainted"
                ):
                    item["DNAC_lifecycle_tainted"] = cat["DNAC_lifecycle_tainted"]
                if not item.get("NCE_lifecycle_tainted") and cat.get(
                    "NCE_lifecycle_tainted"
                ):
                    item["NCE_lifecycle_tainted"] = cat["NCE_lifecycle_tainted"]
                if not _is_yes(item.get("lifecycle_tainted")) and (
                    _is_yes(item.get("DNAC_lifecycle_tainted"))
                    or _is_yes(item.get("NCE_lifecycle_tainted"))
                    or is_lifecycle_tainted(
                        item.get("DNAC_tags") or "",
                        item.get("dnac_ap_name") or "",
                    )
                ):
                    item["lifecycle_tainted"] = "yes"
                # Presence-only workbook: one candidate, no per-source columns.
                if not (item.get("DNAC_ip") or item.get("NCE_ip") or item.get("LLDP_ip")):
                    one = item.get("ip") or cat.get("ip") or ""
                    if one:
                        topo = (item.get("topology_class") or "").strip().lower()
                        if topo == "same_cisco":
                            item["DNAC_ip"] = one
                        elif topo == "same_huawei":
                            item["NCE_ip"] = one
                        else:
                            if clean(item.get("in_DNAC") or "").lower() in {
                                "yes", "y", "true", "1",
                            }:
                                item["DNAC_ip"] = one
                            if clean(item.get("in_NCE") or "").lower() in {
                                "yes", "y", "true", "1",
                            }:
                                item["NCE_ip"] = one
                            if clean(item.get("in_LLDP") or "").lower() in {
                                "yes", "y", "true", "1",
                            }:
                                item["LLDP_ip"] = one
                            if not (
                                item.get("DNAC_ip")
                                or item.get("NCE_ip")
                                or item.get("LLDP_ip")
                            ):
                                item["LLDP_ip"] = one

    wb.close()
    if not items:
        raise SystemExit(f"No AP rows found in {path} ({sheet_name})")
    return {MONITOR_SHEET_NAME: items}


# ---------------------------------------------------------------------------
# Pairing / compare
# ---------------------------------------------------------------------------

def _visio_vendor_confirmed(ap: dict) -> str:
    """Return Cisco/Huawei when Visio vendor is confirmed; else blank."""
    vendor = clean(ap.get("visio_vendor") or "")
    conf = clean(ap.get("visio_vendor_confidence") or "").casefold()
    legend = clean(ap.get("visio_page_legend") or "").casefold()
    if vendor not in {"Cisco", "Huawei"}:
        return ""
    if conf == "confirmed" or legend in {"huawei_only", "cisco_only"}:
        return vendor
    return ""


def _catalog_vendor_fit(visio_vendor: str, item: dict) -> int:
    """1 = same vendor, 0 = unknown / dual-homed, -1 = opposite vendor."""
    if not visio_vendor:
        return 0
    cat = clean(item.get("ap_vendor") or "")
    in_dnac = clean(item.get("in_DNAC") or "").casefold() in {"yes", "y", "true", "1"}
    in_nce = clean(item.get("in_NCE") or "").casefold() in {"yes", "y", "true", "1"}
    if cat == visio_vendor:
        return 1
    if visio_vendor == "Huawei":
        if in_nce and not in_dnac:
            return 1
        if in_dnac and not in_nce:
            return -1
        # Dual-homed same hostname (merged catalog): do not punish; name wins.
        return 0
    if visio_vendor == "Cisco":
        if in_dnac and not in_nce:
            return 1
        if in_nce and not in_dnac:
            return -1
        return 0
    return 0


def _item_lifecycle_clean(item: dict) -> int:
    """1 = prefer for Visio ownership; 0 = Under Maintenance / decom (loses contests).

    Up-rescue: a tainted row that any source proves alive is NOT demoted.
    A stale "Under Maintenance" / decom tag can sit on one controller's old
    record (e.g. a leftover DNAC entry) while the same physical AP is
    Normal/Up in NCE or LLDP. The tag belongs to the stale record, not to
    the AP, so a live AP keeps the right to own its Visio shape. Only rows
    that are tainted AND down (or unknown) on every source lose contests.
    """
    tainted = _is_yes(item.get("lifecycle_tainted")) or is_lifecycle_tainted(
        clean(item.get("DNAC_tags") or ""),
        clean(item.get("dnac_ap_name") or ""),
    )
    if not tainted:
        # Safety net: also test every per-source alias name, so a stale record
        # like "AP2-Admin_Office_2(OLD)" on one controller still taints the row
        # even when the merged taint flags were not carried through.
        for alias in _item_names(item)[1:]:
            if is_lifecycle_tainted("", alias):
                tainted = True
                break
    if not tainted:
        return 1
    return 1 if _item_up(item) else 0


def _item_up(item: dict) -> bool:
    """True when any controller/source proves this AP alive (Normal/Up/...)."""
    for field in (
        "reachability",
        "NCE_reachability",
        "LLDP_reachability",
        "DNAC_reachability",
        "NCE_status",
        "LLDP_status",
        "DNAC_status",
    ):
        if classify_reach_state(clean(str(item.get(field) or ""))) == "up":
            return True
    return False


def _item_has_lldp(item: dict) -> bool:
    """True when this catalog row is seen on LLDP (wire evidence)."""
    flag = clean(str(item.get("in_LLDP") or "")).casefold()
    if flag in {"yes", "y", "true", "1"}:
        return True
    sources = clean(str(item.get("sources_present") or item.get("ap_sources") or "")).upper()
    if "LLDP" in sources:
        return True
    if clean(str(item.get("LLDP_name") or item.get("LLDP_mac") or item.get("LLDP_ip") or "")):
        return True
    return False


def _item_names(item: dict) -> list[str]:
    """Primary catalog name plus any differing per-source names (aliases).

    Step 01 emits DNAC_name / NCE_name / LLDP_name, so a merged dual-homed row
    still knows every name the physical AP was recorded under — exactly the
    same, nearly the same, or only partly the same across DNAC and NCE.
    Pairing scores against all of them; normalised duplicates collapse and
    the primary name stays first so it wins ties.
    """
    names: list[str] = []
    seen: set[str] = set()
    for value in (
        item.get("dnac_ap_name"),
        item.get("DNAC_name"),
        item.get("NCE_name"),
        item.get("LLDP_name"),
    ):
        text = clean(str(value or ""))
        if not text:
            continue
        key = normalize_name(text) or text.casefold()
        if key in seen:
            continue
        seen.add(key)
        names.append(text)
    return names


def _contest_key(
    dnac: str,
    visio_name: str,
    score: float,
    *,
    vendor_fit: int = 0,
    lifecycle_clean: int = 1,
    lldp_present: int = 0,
    catalog_alive: int = 0,
) -> tuple:
    """Higher rank wins.

    When several catalog rows look similar to one Visio shape:
    1) prefer a row that appears in LLDP (wire truth for Cisco and Huawei),
    2) then prefer catalog reachability up over down (same name+IP twins),
    3) then prefer confirmed Visio AP vendor fit (Cisco→DNAC side, Huawei→NCE),
    4) then lifecycle-clean over Under Maintenance/decom,
    5) then higher name score / element matches.

    A single eligible candidate still wins as before.
    """
    matched, considered, detail, site_alias_only = compare_ap_elements(dnac, visio_name)
    literal_site = 1 if detail.get("site") is True and not site_alias_only else 0
    ap_num_ok = 1 if detail.get("ap_num") is True else 0
    return (
        int(lldp_present),
        int(catalog_alive),
        vendor_fit,
        int(lifecycle_clean),
        score,
        matched,
        ap_num_ok,
        literal_site,
        considered,
    )


def _stale_label_rename_ok(
    item: dict,
    ap: dict,
    score: float,
    rivals: list[dict],
    visio_aps: list[dict],
) -> bool:
    """Evidence gate for renaming a Visio shape across the AP number.

    ``recommend_visio_ap_name`` deliberately never auto-recommends a rename
    when a <100% pair disagrees on AP# (that is exactly how shapes got
    renamed onto the wrong office in the past). This gate lifts that veto
    ONLY when independent, non-name evidence says the Visio label is a stale
    previous-generation name and the catalog row is the AP now sitting there:

    1. the pair is sub-100% AND disagrees on AP# (else the normal path
       already handles it);
    2. the winning catalog row is proven alive by some controller/LLDP source;
    3. every other catalog row that scored >=PAIR_MIN against this shape is
       tainted AND down on every source (dead previous-generation record) —
       any alive/clean rival means genuine ambiguity, no auto rename;
    4. the catalog row's vendor does not conflict with a confirmed Visio
       vendor (unconfirmed/ambiguous is acceptable — it is not evidence);
    5. the drawn uplink is the same physical attachment: port identical after
       notation normalisation (MultiGE<->MU etc.) and switch identical after
       normalisation, or one normalised switch name is a (>=10 char) prefix
       of the other — NCE truncates model suffixes, e.g.
       SSP-1F-C1-R1-ST1 vs SSP-1F-C1-R1-ST1-S5755-H48UM-1;
    6. renaming creates no duplicate label: no other shape on the same page
       already carries the target name.
    """
    dnac = item.get("dnac_ap_name") or ""
    visio_name = ap.get("visio_ap_name") or ""
    if not dnac or not visio_name:
        return False
    # (1) only sub-100% pairs that disagree on AP# need this gate at all
    if score >= 0.999:
        return False
    if _ap_numbers_agree(visio_name, dnac):
        return False
    # (2) winner must be provably alive
    if not _item_up(item):
        return False
    # (3) rivals must all be dead records
    for rival in rivals:
        if _item_lifecycle_clean(rival) != 0:
            return False
    # (4) vendor must not conflict
    if _catalog_vendor_fit(_visio_vendor_confirmed(ap), item) < 0:
        return False
    # (5) same physical uplink after notation normalisation
    if _port_status(clean(ap.get("visio_port") or ""), clean(item.get("dnac_port") or "")) != "exact":
        return False
    sw_cat = normalize_switch(item.get("dnac_switch") or "")
    sw_vis = normalize_switch(ap.get("visio_switch") or "")
    if not sw_cat or not sw_vis:
        return False
    if sw_cat != sw_vis:
        short, long = (sw_cat, sw_vis) if len(sw_cat) <= len(sw_vis) else (sw_vis, sw_cat)
        if len(short) < 10 or not long.startswith(short):
            return False
    # (6) no duplicate label on the page after rename
    target_raw = normalize_name(dnac)
    target_disp = normalize_name(display_name(dnac))
    for other in visio_aps:
        if other is ap:
            continue
        if other.get("source_file") != ap.get("source_file") or other.get("page") != ap.get("page"):
            continue
        other_name = clean(other.get("visio_ap_name") or "")
        if not other_name:
            continue
        if normalize_name(other_name) in {target_raw, target_disp}:
            return False
        if normalize_name(display_name(other_name)) in {target_raw, target_disp}:
            return False
    return True


def _source_uplink_conflicts(item: dict, exclude: str = "") -> list[str]:
    """Disagreements on the physical uplink between catalog sources that are UP.

    A source only takes part when it (a) carries this AP, (b) classifies "up"
    (reachable/up — blank or unknown is neutral; a down source is stale
    evidence, not a conflict) and (c) reports a valid CDP/LLDP neighbor
    switch/port. Two such sources conflict when their neighbor ports differ
    after notation normalisation, or — when ports match or one side has no
    port — their switches are not the same switch after normalisation
    (>=10-char prefix allowed, NCE truncates model suffixes).

    ``exclude`` drops one controller (e.g. the one the wire MAC disproved —
    its neighbor claims are old hardware, not a live conflict).

    Example it catches: DNAC reachable + LLDP up, same AP IP on both, but the
    interface port does not match -> nobody may rewrite Visio automatically.
    """
    try:
        from accuracy_glue import lldp_counts_in_uplink_conflict
    except ImportError:
        lldp_counts_in_uplink_conflict = lambda _item: True  # type: ignore
    uplinks = item.get("src_uplinks") or {}
    reach_by = {
        "DNAC": item.get("DNAC_reachability"),
        "LLDP": item.get("LLDP_reachability"),
        "NCE": item.get("NCE_reachability"),
    }
    entries: list[tuple[str, str, str]] = []
    for src in ("DNAC", "LLDP", "NCE"):
        if src == exclude:
            continue
        if src == "LLDP" and not lldp_counts_in_uplink_conflict(item):
            continue
        if clean(item.get(f"in_{src}") or "") != "yes":
            continue
        sw, port = uplinks.get(src) or ("", "")
        sw, port = clean(sw), clean(port)
        if not (sw or port):
            continue
        if classify_reach_state(clean(reach_by.get(src) or "")) != "up":
            continue
        entries.append((src, sw, port))
    conflicts: list[str] = []
    for i in range(len(entries)):
        for j in range(i + 1, len(entries)):
            s1, sw1, p1 = entries[i]
            s2, sw2, p2 = entries[j]
            if p1 and p2 and _port_status(p1, p2) != "exact":
                conflicts.append(
                    f"{s1} port {p1} (switch {sw1 or '?'}) vs "
                    f"{s2} port {p2} (switch {sw2 or '?'})"
                )
                continue
            n1, n2 = normalize_switch(sw1), normalize_switch(sw2)
            if n1 and n2 and n1 != n2:
                short, long = (n1, n2) if len(n1) <= len(n2) else (n2, n1)
                if len(short) < 10 or not long.startswith(short):
                    conflicts.append(f"{s1} switch {sw1} vs {s2} switch {sw2}")
    return conflicts


def _reach_split_note(item: dict, exclude: str = "") -> str:
    """Flag when present sources disagree on up/down for the same AP identity.

    A source is counted only when it actually has a status for this row.
    ``exclude`` drops the controller the wire MAC disproved (stale hardware).
    Returns a short note like "DNAC/LLDP up vs DNAC down" or empty.
    """
    states: list[tuple[str, str]] = []
    for src in ("DNAC", "NCE", "LLDP"):
        if src == exclude:
            continue
        present = (
            clean(item.get(f"in_{src}") or "") == "yes"
            or bool(item.get(f"{src}_reachability"))
        )
        if not present:
            continue
        st = classify_reach_state(clean(item.get(f"{src}_reachability") or ""))
        if st in {"up", "down"}:
            states.append((src, st))
    ups = sorted({src for src, st in states if st == "up"})
    downs = sorted({src for src, st in states if st == "down"})
    if ups and downs:
        return f"{'/'.join(ups)} up vs {'/'.join(downs)} down"
    return ""


def _ap_num_index_key(ap_num: str) -> str:
    text = str(ap_num or "")
    if not text:
        return ""
    return text.lstrip("0") or "0"


def _hard_pair_keys(name: str) -> tuple[str, ...]:
    """Index keys for a name that can still reach a hard-pair score.

    A hard pair needs either the same normalised name, or at least 4 matching
    elements (or every present element when the name is short). Any such pair
    shares at least one of these keys, including ST1/SWS and AP# leading zeros.
    """
    keys: list[str] = []
    text = str(name or "")
    norm = _normalize_name_cached(text)
    if norm:
        keys.append("n:" + norm)
    site, floor, closet, ap_num, desc = _parse_ap_elements_cached(text)
    site_key = _site_key(site)
    if site_key:
        keys.append("s:" + site_key)
    floor_key = _norm_token(floor)
    if floor_key:
        keys.append("f:" + floor_key)
    closet_key = _norm_token(closet)
    if closet_key:
        keys.append("c:" + closet_key)
    num_key = _ap_num_index_key(ap_num)
    if num_key:
        keys.append("a:" + num_key)
    desc_key = _norm_token(desc)
    if desc_key:
        keys.append("d:" + desc_key)
    return tuple(keys)


def _build_visio_hard_index(visio_aps: list[dict]) -> dict[str, list[int]]:
    index: dict[str, list[int]] = {}
    for i, ap in enumerate(visio_aps):
        for key in _hard_pair_keys(ap.get("visio_ap_name") or ""):
            index.setdefault(key, []).append(i)
    return index


def _hard_pair_candidate_indices(names: list[str], index: dict[str, list[int]]) -> list[int]:
    found: set[int] = set()
    for name in names:
        for key in _hard_pair_keys(name):
            found.update(index.get(key, ()))
    return sorted(found)


def _assign_ap_pairs(
    visio_aps: list[dict],
    final_items: list[dict],
    *,
    vendor_aware: bool = True,
) -> tuple[dict[int, tuple[dict, float]], dict[int, bool]]:
    """Exclusive 1:1 pairing — each Visio AP and each catalog row used at most once.

    Candidates are ranked by structured element score (5/5 before 4/5). When
    vendor_aware is on and Visio vendor is confirmed, same-vendor catalog rows
    are preferred. Lifecycle-tainted rows lose to a clean competitor at >=4/5.
    Pass vendor_aware=False for the legacy name-only behaviour.
    """
    candidates: list[tuple[tuple, int, dict, float]] = []
    named_items = [item for item in final_items if item.get("dnac_ap_name")]
    total = len(named_items)
    print(
        f"03 matching {total} catalog APs against {len(visio_aps)} Visio APs",
        flush=True,
    )
    try:
        from progress import emit as _progress_emit, heartbeat
    except Exception:
        def _progress_emit(step, message, **kwargs):
            return None

        class heartbeat:  # type: ignore
            def __init__(self, *a, **k):
                pass

            def __enter__(self):
                return self

            def __exit__(self, *a):
                return False

    done = 0
    visio_index = _build_visio_hard_index(visio_aps)
    with heartbeat("03", "03 matching catalog to Visio", 15):
        for item in final_items:
            dnac = item["dnac_ap_name"]
            if not dnac:
                continue
            done += 1
            clean_flag = _item_lifecycle_clean(item)
            names = _item_names(item)
            best_visio = ""
            best_score = 0.0
            # Only names that share a hard-pair key can score >= PAIR_MIN.
            # Scores and contest order stay the same as a full scan.
            for visio_i in _hard_pair_candidate_indices(names, visio_index):
                ap = visio_aps[visio_i]
                # Score against every recorded name of this AP (primary + per-source
                # aliases); the strongest name evidence speaks for the row.
                best_name, score = dnac, 0.0
                for cand_name in names:
                    s = ap_similarity(cand_name, ap["visio_ap_name"])
                    if s > score:
                        best_name, score = cand_name, s
                if score > best_score:
                    best_score = score
                    best_visio = ap["visio_ap_name"]
                if score < PAIR_MIN:
                    continue
                fit = 0
                if vendor_aware:
                    fit = _catalog_vendor_fit(_visio_vendor_confirmed(ap), item)
                rank = _contest_key(
                    best_name,
                    ap["visio_ap_name"],
                    score,
                    vendor_fit=fit,
                    lifecycle_clean=clean_flag,
                    lldp_present=1 if _item_has_lldp(item) else 0,
                    catalog_alive=1 if _item_up(item) else 0,
                )
                candidates.append((rank, item["_uid"], ap, score))
            # Print every 50th row (and the last). Full per-row spam made the
            # API log page look stuck and slowed the step.
            if done == 1 or done % 50 == 0 or done == total:
                if best_score >= PAIR_MIN and best_visio:
                    print(
                        f"03 scoring {done}/{total}: {dnac} — closest Visio {best_visio} "
                        f"({round(best_score * 100)}%)",
                        flush=True,
                    )
                else:
                    print(
                        f"03 scoring {done}/{total}: {dnac} — no Visio name close enough",
                        flush=True,
                    )
                _progress_emit(
                    "03",
                    f"scoring {done}/{total}",
                    done=done,
                    total=total,
                )
    print("03 exclusive 1:1 assignment", flush=True)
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

    # Evidence-gated stale-label renames: for each won pair, check whether a
    # rename across AP# is proven safe by non-name evidence (dead rivals,
    # alive winner, same uplink, no vendor conflict, no page collision).
    by_uid = {item["_uid"]: item for item in final_items}
    rename_ok: dict[int, bool] = {}
    for uid, (ap, score) in paired.items():
        rivals = [
            by_uid[c_uid]
            for _r, c_uid, c_ap, _s in candidates
            if c_ap["visio_key"] == ap["visio_key"] and c_uid != uid and c_uid in by_uid
        ]
        if _stale_label_rename_ok(by_uid[uid], ap, score, rivals, visio_aps):
            rename_ok[uid] = True
    return paired, rename_ok


def load_visio_vendor_rows(path: Path) -> dict[str, dict]:
    """Map normalized Visio AP name → vendor fields from 02b_Visio_AP_Vendor.xlsx."""
    if not path or not Path(path).is_file():
        return {}
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet = "AP vendors" if "AP vendors" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet]
    rows = ws.iter_rows(values_only=True)
    header = next(rows, None)
    if not header:
        wb.close()
        return {}
    cols = {clean(h).casefold(): i for i, h in enumerate(header) if h is not None}
    name_i = cols.get("ap_name")
    if name_i is None:
        wb.close()
        return {}
    out: dict[str, dict] = {}
    for row in rows:
        if not row or name_i >= len(row):
            continue
        name = display_name(row[name_i])
        key = normalize_name(name)
        if not key:
            continue
        def _cell(key_name: str) -> str:
            i = cols.get(key_name)
            if i is None or i >= len(row) or row[i] is None:
                return ""
            return clean(row[i])

        out[key] = {
            "visio_vendor": _cell("vendor"),
            "visio_vendor_confidence": _cell("vendor_confidence"),
            "visio_page_legend": _cell("page_legend"),
        }
    wb.close()
    return out


def attach_visio_vendors(visio_aps: list[dict], vendor_map: dict[str, dict]) -> None:
    """Copy confirmed/likely vendor fields onto Visio inventory rows."""
    for ap in visio_aps:
        hit = vendor_map.get(ap.get("visio_key") or "") or vendor_map.get(
            normalize_name(ap.get("visio_ap_name") or "")
        )
        if not hit:
            ap.setdefault("visio_vendor", "")
            ap.setdefault("visio_vendor_confidence", "")
            ap.setdefault("visio_page_legend", "")
            continue
        ap["visio_vendor"] = hit.get("visio_vendor") or ""
        ap["visio_vendor_confidence"] = hit.get("visio_vendor_confidence") or ""
        ap["visio_page_legend"] = hit.get("visio_page_legend") or ""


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


def _soft_pair_ip(item: dict, ap: dict) -> bool:
    """Soft name pair needs the same catalog IP and Visio IP."""
    catalog_ip = _item_monitor_catalog_ip(item)
    visio_ip = canonical_visio_ip(
        clean(ap.get("visio_ip")), clean(ap.get("visio_ip_canon"))
    )
    visio_ip = normalize_ip(visio_ip) or normalize_ip(clean(ap.get("visio_ip")))
    return bool(catalog_ip and visio_ip and catalog_ip == visio_ip)


def _assign_soft_hints(
    visio_aps: list[dict],
    unpaired_items: list[dict],
    used_visio: set[str],
    *,
    vendor_aware: bool = True,
) -> dict[int, dict]:
    """Exclusive Path A soft hints for unpaired DNAC rows.

    A name near-miss is not enough. The catalog IP and the Visio IP must match.
    """
    blocked = set(used_visio)
    free_visio = [ap for ap in visio_aps if ap["visio_key"] not in blocked]
    # Path A requires the same AP#. Looking up that number cannot drop a soft hit.
    free_by_ap_num: dict[str, list[dict]] = {}
    for ap in free_visio:
        num_key = _ap_num_index_key(parse_parts(ap.get("visio_ap_name") or "")["ap_num"])
        if num_key:
            free_by_ap_num.setdefault(num_key, []).append(ap)

    candidates: list[tuple[tuple, int, dict, dict]] = []
    for item in unpaired_items:
        dnac = item.get("dnac_ap_name") or ""
        if not dnac:
            continue
        names = _item_names(item)
        seen_ap: set[int] = set()
        soft_aps: list[dict] = []
        for cand_name in names:
            num_key = _ap_num_index_key(parse_parts(cand_name)["ap_num"])
            if not num_key:
                continue
            for ap in free_by_ap_num.get(num_key, ()):
                marker = id(ap)
                if marker in seen_ap:
                    continue
                seen_ap.add(marker)
                soft_aps.append(ap)
        for ap in soft_aps:
            # Soft hints also respect per-source aliases: keep the best match
            # any recorded name of this AP achieves against the shape.
            info = None
            for cand_name in names:
                cand = evaluate_soft_match(cand_name, ap["visio_ap_name"])
                if cand and (info is None or cand["score"] > info["score"]):
                    info = cand
            if not info:
                continue
            if not _soft_pair_ip(item, ap):
                continue
            fit = 0
            if vendor_aware:
                fit = _catalog_vendor_fit(_visio_vendor_confirmed(ap), item)
            rank = (
                fit,
                _item_lifecycle_clean(item),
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


def _place_parts(name: str) -> tuple[str, str, str]:
    """Closet path, room text, and AP number. Same split as the 05_1 tag."""
    text = clean(name)
    closet_parts: list[str] = []
    ap_number = ""
    for part in text.split("/"):
        match = re.search(r"(?i)^AP(\d{1,3})(?=$|[-_])", part) or re.search(
            r"(?i)[-_]AP(\d{1,3})(?=$|[-_])", part
        )
        if not match:
            # AP-11 on Visio. Ignored when this part already has APn.
            match = re.search(r"(?i)^AP-(\d{1,3})(?=$|[-_])", part) or re.search(
                r"(?i)[-_]AP-(\d{1,3})(?=$|[-_])", part
            )
        if match:
            ap_number = match.group(1)
            break
        closet_parts.append(part)
    room_match = re.search(r"(?i)AP\d{1,3}(.*)$", text)
    hyphen_room = False
    if not room_match:
        room_match = re.search(r"(?i)AP-\d{1,3}(.*)$", text)
        hyphen_room = bool(room_match)
    room = re.sub(r"[-_]+", " ", room_match.group(1) if room_match else "")
    if hyphen_room:
        room = re.sub(r"\s+", " ", room)
    return "/".join(closet_parts).casefold(), room.casefold().strip(), ap_number


def _source_yes(row: dict, key: str) -> bool:
    return clean(row.get(key) or "").casefold() in {"yes", "y", "true", "1"}


def _uplink_text(item: dict, source: str) -> str:
    ups = item.get("src_uplinks") or {}
    pair = ups.get(source) if isinstance(ups, dict) else None
    if isinstance(pair, (list, tuple)) and len(pair) >= 2:
        return f"{clean(pair[0])} {clean(pair[1])}".strip()
    return ""


def apply_same_place_visio_rename(all_results: list[dict]) -> int:
    """Point the one existing shape at the up hostname.

    Fires only for a group of exactly two names: same closet, same room text,
    same IP, different AP numbers, one up and one down. Two shapes are never
    created.

    The usual path is the down name owning the shape and the up name unpaired.
    The Cisco-to-Huawei path is the reverse, which is this drawing: the shape
    is already paired to the up Huawei name, the text is still the down Cisco
    name, and the port already matches. Only that name is rewritten.

    Returns how many shapes were given a rename. Returns 0 when
    SAME_PLACE_VISIO_RENAME is False.
    """
    if not SAME_PLACE_VISIO_RENAME:
        return 0
    groups: dict[tuple[str, str, str], list[dict]] = {}
    for row in all_results or []:
        name = clean(row.get("dnac_ap_name") or "")
        ip = clean(row.get("ip") or "")
        if not name or not ip:
            continue
        closet, room, number = _place_parts(name)
        if not closet or not room or not number:
            continue
        groups.setdefault((closet, room, ip.casefold()), []).append(row)

    changed = 0
    for group in groups.values():
        names = {clean(row.get("dnac_ap_name") or "") for row in group}
        if len(names) != 2 or len(group) != 2:
            continue
        numbers = {
            _place_parts(clean(row.get("dnac_ap_name") or ""))[2] for row in group
        }
        if len(numbers) != 2 or "" in numbers:
            continue
        states = [
            classify_reach_state(clean(row.get("reachability") or "")) for row in group
        ]
        if sorted(states) != ["down", "up"]:
            continue
        up = group[0] if states[0] == "up" else group[1]
        down = group[1] if up is group[0] else group[0]
        up_name = clean(up.get("dnac_ap_name") or "")
        down_name = clean(down.get("dnac_ap_name") or "")
        if not up_name or not down_name:
            continue
        down_owns = bool(down.get("paired")) and bool(clean(str(down.get("ap_shape_id") or "")))
        up_owns = bool(up.get("paired")) and bool(clean(str(up.get("ap_shape_id") or "")))
        target = None
        note = ""
        if down_owns and not up.get("paired"):
            target = down
            note = (
                f"Same place: rename the existing Visio shape to {up_name}. "
                "Do not add a second shape."
            )
        elif up_owns and not down.get("paired"):
            # Shape text is the old Cisco name, but the pair already belongs
            # to the live Huawei AP and the port is the up port.
            down_cisco = _source_yes(down, "in_DNAC") and not _source_yes(down, "in_NCE")
            up_huawei = _source_yes(up, "in_NCE") and not _source_yes(up, "in_DNAC")
            drawn = clean(up.get("visio_ap_name") or "")
            port_ok = _port_status(
                clean(up.get("visio_port") or ""),
                clean(up.get("dnac_port") or ""),
            ) == "exact"
            if (
                down_cisco
                and up_huawei
                and drawn
                and normalize_name(drawn) == normalize_name(down_name)
                and port_ok
            ):
                target = up
                note = (
                    f"Same place: the shape is paired to {up_name}, "
                    f"but the text is still {down_name}. "
                    "Rename that text. Do not add a second shape."
                )
        if target is None:
            continue
        new_rec = f"{REC_AP_PREFIX}{up_name}"
        if normalize_name(clean(target.get("visio_ap_name") or "")) == normalize_name(up_name):
            continue
        if target.get("recommend_visio_ap_name") == new_rec:
            continue
        target["recommend_visio_ap_name"] = new_rec
        target["same_place_visio_rename"] = "yes"
        target["recommended_action"] = "Apply allowed recommend_* edits on Visio drawing"
        reason = clean(target.get("reason") or "")
        target["reason"] = f"{reason}; {note}" if reason else note
        changed += 1
    return changed


def compare_all_with_soft_ports(
    visio_aps: list[dict],
    final_by_sheet: dict[str, list[dict]],
    *,
    vendor_aware: bool = True,
) -> dict:
    final_items: list[dict] = []
    uid = 0
    for sheet in COMPARE_SHEETS:
        for item in final_by_sheet[sheet]:
            row = dict(item)
            row["_uid"] = uid
            final_items.append(row)
            uid += 1

    assigned, rename_ok = B._assign_ap_pairs(
        visio_aps, final_items, vendor_aware=vendor_aware
    )
    used_visio = {ap["visio_key"] for ap, _ in assigned.values()}

    unpaired_items = [
        item for item in final_items
        if item["_uid"] not in assigned and item.get("dnac_ap_name")
    ]
    # Phase 1 always marks same-IP name near-misses as Review [soft name pair].
    # Phase 2 --soft decides whether step 04 writes those planned rows.
    soft_hints = _assign_soft_hints(
        visio_aps, unpaired_items, used_visio, vendor_aware=vendor_aware
    )
    soft_used_visio = {h["ap"]["visio_key"] for h in soft_hints.values()}

    # Trusted IP → AP name for split detection (Visio IP owned by another AP).
    other_trusted_by_ip: dict[str, str] = {}
    for item in final_items:
        verdict = clean(item.get("mac_verdict") or "") or arbitrate_mac(
            item.get("DNAC_mac") or "",
            item.get("NCE_mac") or "",
            item.get("LLDP_mac") or "",
        )
        stale = {"NCE": "DNAC", "DNAC": "NCE"}.get(verdict, "")
        tip, _src = trusted_ap_ip_live(
            item.get("ap_vendor") or "",
            item.get("switch_vendor") or "",
            "" if stale == "DNAC" else (item.get("DNAC_ip") or ""),
            "" if stale == "NCE" else (item.get("NCE_ip") or ""),
            item.get("LLDP_ip") or "",
            "" if stale == "DNAC" else (item.get("DNAC_reachability") or ""),
            "" if stale == "NCE" else (item.get("NCE_reachability") or ""),
            item.get("LLDP_reachability") or "",
        )
        tip_n = normalize_ip(tip)
        name = clean(item.get("dnac_ap_name") or "")
        if tip_n and name:
            # First owner wins; collisions are still "some other AP".
            other_trusted_by_ip.setdefault(tip_n, name)

    all_results: list[dict] = []
    by_sheet: dict[str, list[dict]] = {name: [] for name in COMPARE_SHEETS}
    unpaired_dnac: list[dict] = []
    decision_total = len(final_items)

    for decision_index, item in enumerate(final_items, 1):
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

        if visio and paired:
            visio_ap = visio["visio_ap_name"]
            nearest = ""
        elif soft and visio:
            # Soft name pair: show catalog + suggested Visio name on the same row.
            nearest = visio["visio_ap_name"]
            visio_ap = nearest
        else:
            visio_ap = ""
            nearest = ""
        visio_sw = visio["visio_switch"] if visio and (paired or soft) else ""
        visio_port = visio["visio_port"] if visio and (paired or soft) else ""

        dnac_sw = item["dnac_switch"]
        dnac_port = item["dnac_port"]

        # MAC arbitration: the wire (LLDP chassis) MAC proves which controller
        # owns the physical AP. A verdict of NCE or DNAC makes the other
        # controller's record old hardware — its IP and neighbor claims are
        # excluded from trust and from conflict detection. MISMATCH means the
        # device on the wire is not what any controller claims: block edits.
        mac_verdict = clean(item.get("mac_verdict") or "") or arbitrate_mac(
            item.get("DNAC_mac") or "",
            item.get("NCE_mac") or "",
            item.get("LLDP_mac") or "",
        )
        stale_src = {"NCE": "DNAC", "DNAC": "NCE"}.get(mac_verdict, "")
        mac_conflict = ""
        if mac_verdict == "MISMATCH":
            seen = [
                f"{src} {normalize_mac(item.get(src + '_mac') or '') or '(none)'}"
                for src in ("DNAC", "NCE", "LLDP")
                if clean(item.get(f"in_{src}") or "") == "yes" or item.get(f"{src}_mac")
            ]
            mac_conflict = "wire MAC matches no controller MAC (" + "; ".join(seen) + ")"

        # Two sources that are both up but disagree on the physical uplink:
        # nothing on Visio may be auto-edited. A source that is down does not
        # veto the up side. The trusted port and IP already ignore that down
        # value when an up source has one (see pick_live_uplink).
        src_conflict = "; ".join(_source_uplink_conflicts(item, exclude=stale_src))
        reach_split = _reach_split_note(item, exclude=stale_src)

        if paired:
            sw_score = B.switch_similarity(visio_sw, dnac_sw)
            port_score = B.port_similarity(visio_port, dnac_port)
            sw_status = B._switch_status(sw_score, visio_sw, dnac_sw)
            port_status = B._port_status(visio_port, dnac_port)
            rec_ap = B.recommend_visio_ap_name(True, visio_ap, dnac)
            _pm = clean(visio.get("pair_method") or "")
            _plt = clean(visio.get("port_linkage_tier") or "")
            _pc = clean(visio.get("pair_confidence") or "")
            rec_port = B.recommend_visio_port(
                True,
                port_status,
                dnac_port,
                visio_port,
                visio_ap=visio_ap,
                dnac_ap=dnac,
                pair_method=_pm,
                port_linkage_tier=_plt,
                pair_confidence=_pc,
            )
            if rename_ok.get(item["_uid"]):
                # Evidence-gated stale label (see _stale_label_rename_ok): the
                # drawn name is a previous-generation label, so the AP# veto
                # inside recommend_* is lifted for this proven pair.
                if not rec_ap:
                    rec_ap = f"{REC_AP_PREFIX}{display_name(dnac)}"
                if not rec_port:
                    rec_port = B.recommend_visio_port(
                        True,
                        port_status,
                        dnac_port,
                        visio_port,
                        pair_method=_pm,
                        port_linkage_tier=_plt,
                        pair_confidence=_pc,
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

        if src_conflict or mac_conflict:
            # No trusted single answer among the up sources — suppress every
            # automatic recommend. A down source is not this case.
            rec_ap = ""
            rec_port = ""

        if not dnac:
            reason = "FINAL row has no DNAC AP name"
            action = "Fill DNAC device name before comparing switch/port"
        elif paired and match == ALL_SAME:
            reason = "AP, switch and port all match after normalising"
            if (
                port_status == "exact"
                and clean(visio_port)
                and clean(dnac_port)
                and clean(visio_port) != clean(dnac_port)
            ):
                reason += " (port typography normalized for compare; Visio text unchanged)"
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
            if rename_ok.get(item["_uid"]):
                reason += (
                    "; stale-label evidence: rival catalog record tainted+down "
                    "on every source, this AP alive, same switch/port after "
                    "notation normalisation — cross-AP# rename auto-allowed"
                )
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
                "AP not paired — no unused Visio soft name pair "
                "(same AP IP, plus a name near-miss). "
                "Hard pair still needs >=4/5."
            )
            action = "Leave unpaired or fix AP naming on Visio / DNAC"

        if src_conflict:
            reason = (
                (reason + "; " if reason else "")
                + "sources disagree on uplink ("
                + src_conflict
                + ") — Visio left untouched on purpose"
            )
            action = (
                "Do not modify Visio — DNAC/LLDP/NCE disagree on the uplink; "
                "keep the original Visio name/port and verify on-site first"
            )
        if mac_conflict:
            reason = (
                (reason + "; " if reason else "")
                + mac_conflict
                + " — Visio left untouched on purpose"
            )
            action = (
                "Do not modify Visio — the AP on the wire is not the AP any "
                "controller recorded (MAC differs); check on-site which AP "
                "this is before any change"
            )
        dnac_ip = item.get("DNAC_ip") or ""
        nce_ip = item.get("NCE_ip") or ""
        lldp_ip = item.get("LLDP_ip") or ""
        # The controller the wire MAC disproved has no say in the trusted IP,
        # even when it is up — its record belongs to old hardware.
        eff_dnac_ip = "" if stale_src == "DNAC" else dnac_ip
        eff_nce_ip = "" if stale_src == "NCE" else nce_ip
        eff_dnac_st = "" if stale_src == "DNAC" else (item.get("DNAC_reachability") or "")
        eff_nce_st = "" if stale_src == "NCE" else (item.get("NCE_reachability") or "")
        trusted_ip, trusted_ip_source = trusted_ap_ip_live(
            item.get("ap_vendor") or "",
            item.get("switch_vendor") or "",
            eff_dnac_ip,
            eff_nce_ip,
            lldp_ip,
            eff_dnac_st,
            eff_nce_st,
            item.get("LLDP_reachability") or "",
        )
        seen = visio and (paired or soft)
        visio_ip_val = visio.get("visio_ip", "") if seen else ""
        visio_ip_drawn_val = visio.get("visio_ip_drawn", "") if seen else ""
        visio_ip_canon_val = visio.get("visio_ip_canon", "") if seen else ""
        visio_ip_read_val = visio.get("visio_ip_read", "") if seen else ""
        pair_method_val = (
            (visio.get("pair_method") or visio.get("visio_pair_method") or "")
            if seen
            else ""
        )
        # Exclude this AP from "other owner" when checking split.
        split_map = {
            ip: owner
            for ip, owner in other_trusted_by_ip.items()
            if clean(owner).casefold() != clean(dnac).casefold()
        }
        ip_grade, ip_auto_ok = grade_visio_ip_for_edit(
            pair_method=pair_method_val,
            visio_ip=visio_ip_val,
            visio_ip_read=visio_ip_read_val,
            trusted_ip=trusted_ip,
            visio_ip_from=(visio.get("visio_ip_from") or "") if seen else "",
            other_trusted_by_ip=split_map,
        )
        if src_conflict or mac_conflict:
            # IPs may agree while ports disagree — still no auto IP write.
            ip_auto_ok = False
        catalog_name = dnac or "(no catalog name)"
        if paired and visio_ap:
            decision = f"paired to {visio_ap}"
            if pair_method_val:
                decision += f" by {pair_method_val}"
        elif soft and visio_ap:
            decision = f"soft pair to {visio_ap}"
            if soft_path:
                decision += f" path {soft_path}"
        else:
            decision = "not paired"
        print(
            f"03 comparing {decision_index}/{decision_total}: {catalog_name} — "
            f"{decision}. {action}",
            flush=True,
        )
        row = {
            "match": match,
            "final_sheet": item["final_sheet"],
            "final_row": item["final_row"],
            "dnac_ap_name": dnac,
            "DNAC_name": clean(item.get("DNAC_name") or ""),
            "NCE_name": clean(item.get("NCE_name") or ""),
            "LLDP_name": clean(item.get("LLDP_name") or ""),
            "ip": trusted_ip or item.get("ip") or "",
            "DNAC_ip": dnac_ip,
            "NCE_ip": nce_ip,
            "LLDP_ip": lldp_ip,
            "DNAC_mac": normalize_mac(item.get("DNAC_mac") or ""),
            "NCE_mac": normalize_mac(item.get("NCE_mac") or ""),
            "LLDP_mac": normalize_mac(item.get("LLDP_mac") or ""),
            "trusted_ip": trusted_ip,
            "trusted_ip_source": trusted_ip_source,
            "visio_ip": visio_ip_val,
            "visio_ip_read": visio_ip_read_val,
            "visio_ip_shape_id": visio.get("visio_ip_shape_id", "") if seen else "",
            "visio_ip_from": (visio.get("visio_ip_from") or "") if seen else "",
            "visio_ip_geom": (visio.get("visio_ip_geom") or "") if seen else "",
            "visio_ip_conflict": (visio.get("visio_ip_conflict") or "") if seen else "",
            "visio_ip_alt": (visio.get("visio_ip_alt") or "") if seen else "",
            "port_linkage_tier": (visio.get("port_linkage_tier") or "") if seen else "",
            "visio_ip_grade": ip_grade if seen else "",
            "visio_ip_auto_ok": "yes" if (seen and ip_auto_ok) else ("no" if seen else ""),
            "ap_sources": item.get("ap_sources") or "",
            "in_DNAC": item.get("in_DNAC") or "",
            "in_LLDP": item.get("in_LLDP") or "",
            "in_NCE": item.get("in_NCE") or "",
            "DNAC_tags": clean(item.get("DNAC_tags") or ""),
            "NCE_tags": clean(item.get("NCE_tags") or ""),
            "LLDP_tags": clean(item.get("LLDP_tags") or ""),
            "lifecycle_tainted": clean(item.get("lifecycle_tainted") or ""),
            "DNAC_lifecycle_tainted": clean(item.get("DNAC_lifecycle_tainted") or ""),
            "NCE_lifecycle_tainted": clean(item.get("NCE_lifecycle_tainted") or ""),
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
            "DNAC_uplink": _uplink_text(item, "DNAC"),
            "LLDP_uplink": _uplink_text(item, "LLDP"),
            "NCE_uplink": _uplink_text(item, "NCE"),
            "visio_port": visio_port if (paired or soft) else "",
            "port_status": port_status,
            "port_similarity_pct": (
                round(port_score * 100, 2)
                if (paired or soft) and (visio_port or dnac_port)
                else ""
            ),
            "recommend_visio_ap_name": rec_ap,
            "recommend_visio_port": rec_port,
            "source_conflict": src_conflict,
            "reach_split": reach_split,
            "mac_verdict": mac_verdict,
            "mac_conflict": mac_conflict,
            "identity_class": clean(item.get("identity_class") or ""),
            "needs_person": clean(item.get("needs_person") or ""),
            "same_name_group": clean(item.get("same_name_group") or ""),
            "related_ap_names": clean(item.get("related_ap_names") or ""),
            "review_tag": clean(item.get("review_tag") or ""),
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
            "visio_pair_confidence": (
                visio.get("pair_confidence", "") if visio and paired else ""
            ),
            "catalog_uplink_trust": (
                "prefer_dnac_over_lldp"
                if item.get("prefer_dnac_over_lldp")
                else _catalog_uplink_trust_label(item)
            ),
            "visio_vendor": (
                visio.get("visio_vendor", "") if visio and (paired or soft) else ""
            ),
            "visio_vendor_confidence": (
                visio.get("visio_vendor_confidence", "")
                if visio and (paired or soft)
                else ""
            ),
            "visio_page_legend": (
                visio.get("visio_page_legend", "") if visio and (paired or soft) else ""
            ),
            "ap_icon": (visio.get("ap_icon") or "") if seen else "",
            "visio_layout": (visio.get("visio_layout") or "") if seen else "",
            "visio_port_candidate": (
                clean(visio.get("visio_port_candidate") or "") if visio and seen else ""
            ),
            "visio_port_candidate_switch": (
                clean(visio.get("visio_port_candidate_switch") or "") if visio and seen else ""
            ),
            "visio_soft_port_link": (
                clean(visio.get("visio_soft_port_link") or "") if visio and seen else ""
            ),
            "soft_port_reason": (
                clean(visio.get("soft_port_reason") or "") if visio and seen else ""
            ),
            "tripod_ok": (visio.get("tripod_ok") or "") if visio and seen else "",
            "glue_audit": (visio.get("glue_audit") or "") if visio and seen else "",
            "visio_ip_flags": (visio.get("visio_ip_flags") or "") if visio and seen else "",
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
    apply_same_place_visio_rename(all_results)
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
    "story_bucket",
    "migration_confidence",
    "visio_fix_ready",
    "visio_problem_types",
    "visio_fix_ap_name",
    "visio_fix_ip",
    "visio_fix_port",
    "visio_fix_note",
    "story_detail",
    "migration_with",
    "place_match",
    "description_note",
    "lldp_contradiction",
    "source_identity_mismatch",
    "visio_inventory_delta",
    "prior_run_at",
    "catalog_delta",
    "delta_status",
    "delta_ap_name",
    "delta_ip",
    "delta_port",
    "dnac_export_day",
    "nce_export_day",
    "lldp_export_day",
    "alignment_bucket",
    "human_action",
    "final_sheet",
    "final_row",
    "dnac_ap_name",
    "DNAC_name",
    "NCE_name",
    "LLDP_name",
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
    "source_conflict",
    "reach_split",
    "mac_verdict",
    "mac_conflict",
    "identity_class",
    "needs_person",
    "same_name_group",
    "related_ap_names",
    "review_tag",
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
    "DNAC_uplink",
    "LLDP_uplink",
    "NCE_uplink",
    "visio_port",
    "visio_ip",
    "ap_icon",
    "visio_layout",
    "visio_ip_read",
    "visio_ip_shape_id",
    "visio_ip_from",
    "visio_ip_geom",
    "visio_ip_pairing_status",
    "visio_ip_pairing_detail",
    "port_linkage_tier",
    "visio_ip_grade",
    "visio_ip_auto_ok",
    "DNAC_ip",
    "NCE_ip",
    "LLDP_ip",
    "DNAC_mac",
    "NCE_mac",
    "LLDP_mac",
    "trusted_ip",
    "trusted_ip_source",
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
    "source_conflict",
    "reach_split",
    "mac_verdict",
    "mac_conflict",
    "identity_class",
    "needs_person",
    "same_name_group",
    "related_ap_names",
    "review_tag",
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
    from datetime import datetime

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidates = [
        path,
        path.with_name(f"{path.stem}_{stamp}{path.suffix}"),
        path.with_name(path.stem + "_new" + path.suffix),
    ]
    seen: set[str] = set()
    last_err: PermissionError | None = None
    for target in candidates:
        key = str(target).casefold()
        if key in seen:
            continue
        seen.add(key)
        try:
            wb.save(target)
            if target != path:
                print(
                    "NOTE: Could not overwrite "
                    f"{path.name} (close it in Excel if open). Wrote: {target.name}"
                )
            return target
        except PermissionError as exc:
            last_err = exc
    msg = (
        f"Cannot save 03 report — Windows denied write access. "
        f"Close {path.name} and any *_new / timestamped copy in Excel, then re-run 03."
    )
    raise PermissionError(msg) from last_err


def write_workbook(path: Path, result: dict) -> tuple[dict[str, dict], Path]:
    if str(HERE) not in sys.path:
        sys.path.insert(0, str(HERE))
    from align_worklist import enrich_compare_result, write_03_report

    enrich_compare_result(result)
    stats = {sheet: sheet_summary(result["by_sheet"][sheet]) for sheet in COMPARE_SHEETS}
    written = write_03_report(path, result, stats, _save_wb)
    return stats, written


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
            "visio_ip": "10.251.36.117",
        },
    ]
    items = [
        {
            "_uid": 1,
            "dnac_ap_name": "CPS-COP/2F/CN-R1/AP1-Coal_Plant",
            "dnac_port": "",
            "DNAC_ip": "10.251.36.117",
        }
    ]
    soft = _assign_soft_hints(visio, items, used_visio=set())
    assert 1 in soft and soft[1]["path"] == "A"
    rec = recommend_ap_for_soft(items[0]["dnac_ap_name"], soft[1]["ap"]["visio_ap_name"])
    assert rec.startswith(REC_AP_PREFIX), rec
    items_diff_ip = [
        {
            "_uid": 1,
            "dnac_ap_name": "CPS-COP/2F/CN-R1/AP1-Coal_Plant",
            "dnac_port": "",
            "DNAC_ip": "10.251.36.118",
        }
    ]
    soft_diff = _assign_soft_hints(visio, items_diff_ip, used_visio=set())
    assert 1 not in soft_diff
    print("Path A soft assign + same IP + AP recommend OK")
    return 0


def default_visio_vendor_xlsx() -> Path:
    """02b Visio AP vendor workbook next to Results / lib."""
    for path in (
        ROOT / "Results" / "02b_Visio_AP_Vendor.xlsx",
        HERE / "02b_Visio_AP_Vendor.xlsx",
        ROOT / "output" / "02b_Visio_AP_Vendor.xlsx",
    ):
        if path.is_file():
            return path
    return ROOT / "Results" / "02b_Visio_AP_Vendor.xlsx"


def _drawing_folder_warnings(visio_path: Path) -> list[str]:
    """Read 02a notes that name a site folder with more than one unmarked drawing."""
    if not visio_path.is_file():
        return []
    try:
        wb = load_workbook(visio_path, read_only=True, data_only=True)
    except Exception:
        return []
    try:
        if "Read notes" not in wb.sheetnames:
            return []
        sheet = wb["Read notes"]
        found: list[str] = []
        for row in sheet.iter_rows(min_col=1, max_col=1, values_only=True):
            text = str(row[0] or "").strip()
            if "more than one unmarked drawing" in text.casefold():
                found.append(text)
        return found
    finally:
        wb.close()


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
    parser.add_argument(
        "--visio-vendor",
        default="",
        help="02b_Visio_AP_Vendor.xlsx (confirmed Visio Cisco/Huawei). "
        "Empty = auto-detect; pass a missing path to skip.",
    )
    parser.add_argument(
        "--legacy-name-pair",
        action="store_true",
        help="Use pre-vendor-aware name-only pairing (ignore Visio vendor).",
    )
    parser.add_argument("--self-check", action="store_true")
    parser.add_argument(
        "--allow-mixed-exports",
        action="store_true",
        help="Treat DNAC/NCE/LLDP from different days as a normal compare.",
    )
    parser.add_argument(
        "--trust-soft-port-links",
        action="store_true",
        help="Treat 02a Soft port links as certified Visio ports (same as pipeline --soft).",
    )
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

    vendor_aware = not args.legacy_name_pair
    vendor_path: Path | None = None
    if args.visio_vendor:
        vendor_path = Path(args.visio_vendor)
        if not vendor_path.is_absolute():
            vendor_path = HERE / vendor_path
    elif vendor_aware:
        vendor_path = default_visio_vendor_xlsx()

    print(f"Folder: {HERE}")
    print(f"Visio Excel:   {visio_path.name}")
    print(f"Monitor Excel: {monitor_path}")
    if vendor_aware and vendor_path and vendor_path.is_file():
        print(f"Visio vendor:  {vendor_path}")
        print(
            "Pairing: vendor-aware (confirmed Visio Cisco/Huawei prefers "
            "same-vendor catalog). Pass --legacy-name-pair for name-only."
        )
    elif vendor_aware:
        print(
            "Pairing: vendor-aware requested but 02b vendor file missing — "
            "falling back to name-only ranks (vendor_fit=0)."
        )
    else:
        print("Pairing: LEGACY name-only (--legacy-name-pair)")

    trust_soft = bool(getattr(args, "trust_soft_port_links", False))
    visio_aps = B.load_visio_rows(visio_path, trust_soft_port_links=trust_soft)
    if trust_soft:
        print("  02a: trusting Soft port links sheet for Visio ports")
    print("  Soft name pair: Review in step 03 when AP IP matches and the name is a near-miss")
    if vendor_aware and vendor_path and vendor_path.is_file():
        attach_visio_vendors(visio_aps, load_visio_vendor_rows(vendor_path))
    manifest_path = out_path.parent / "source_manifest.json"
    if not manifest_path.is_file():
        manifest_path = ROOT / "Results" / "source_manifest.json"
    export_policy = load_export_policy(manifest_path)
    if export_policy.get("prefer_dnac_over_lldp"):
        print(
            "Catalog uplink: prefer DNAC over stale/mixed-age LLDP "
            f"(controller={export_policy.get('controller_day') or '?'}, "
            f"LLDP={export_policy.get('lldp_day') or '?'})."
        )
    final_by_sheet = load_monitor_rows(monitor_path, export_policy=export_policy)
    result = compare_all_with_soft_ports(
        visio_aps,
        final_by_sheet,
        vendor_aware=vendor_aware,
    )
    if manifest_path.is_file():
        try:
            result["source_manifest"] = json.loads(manifest_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            result["source_manifest"] = {}
    result["allow_mixed_exports"] = bool(getattr(args, "allow_mixed_exports", False))
    from story_03 import (
        latest_record_visio_names,
        load_visio_snapshot,
        save_run_record,
        save_visio_snapshot,
    )

    prior_names = latest_record_visio_names(ROOT)
    if not prior_names:
        prior_names = load_visio_snapshot(out_path.parent)
    result["prior_visio_names"] = prior_names
    result["current_visio_names"] = {
        clean(ap.get("visio_ap_name") or "")
        for ap in visio_aps
        if clean(ap.get("visio_ap_name") or "")
    }
    result["visio_file"] = str(visio_path)
    result["drawing_folder_warnings"] = _drawing_folder_warnings(visio_path)
    result["final_file"] = str(monitor_path)
    result["monitor_file"] = str(monitor_path)
    result["vendor_aware"] = vendor_aware
    result["fast_root"] = str(ROOT)
    print("03 writing the compare workbook", flush=True)
    stats, written = write_workbook(out_path, result)
    print(f"Wrote: {written}")
    current_names = result.get("current_visio_names") or set()
    snap = save_visio_snapshot(out_path.parent, current_names)
    record_dir = save_run_record(
        ROOT,
        out_path.parent,
        names=current_names,
        compare_path=Path(written),
    )
    print(f"Visio name snapshot: {snap.name}")
    print(f"Record folder: {record_dir}")
    print(f"Story counts: {result.get('story_counts')}")
    cd = result.get("catalog_delta_counts") or {}
    if cd:
        print(f"Vs prior run ({result.get('prior_run_at') or '?'}): {cd}")
    else:
        print("Vs prior run: no Record baseline yet (second 03 run will compare).")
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
