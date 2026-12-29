# -*- coding: utf-8 -*-
# =============================================================================
# PORTABLE PATHS — edit these if you move this Test folder to another PC/path
# =============================================================================
# Most paths are relative to HERE (this file's folder = the Test folder).
# After copying the whole Test folder elsewhere, keep this layout beside Visio.py:
#   CDN(all have vsdx)/     ← Visio drawings (DEFAULT_FOLDER below)
#   Visio.xlsx        ← output of this script
# Then re-run. If you change folder names, update DEFAULT_FOLDER (and --folder).
# Visio.py is left unchanged — this file is the experimental/debug linker.
# =============================================================================
"""Visio AP ↔ interface extract / linker (used by scripts/02a).

Golden rule inside a dashed/dotted rectangle: read AP name, switch port, and IP
from shapes in that box before any page-level nearest / under-AP glue.

Confirmed AP↔port pairing tier order (high → low):
  1. dotted_box_*       - same dashed/dotted rectangle (1x1, column, match;
                          equal leftovers zip by Y/X order when USE_BOX_ORDER_PAIRING;
                          never nearest-in-box)
  2. four_line_frame_*  - visual box made of 4 dashed 1D lines (same leftover rule)
  3. same_label         - AP text already contains its port
  4. connector_arrow_*  - arrow from AP toward a port (skipped for unpaired multi-AP box members)
  5. connector_line_*   - plain / elbow connector chains (same multi-AP skip)
  6. nearest_location   - last-resort unique nearest (skipped for APs inside multi-AP boxes)

Rollback: copy lib/visio_extract_core.py.bak_before_order_demote over this file,
or set USE_BOX_ORDER_PAIRING = True below (old zip-by-Y/X leftover behaviour).

Real AP extract rules:
  - Strip switch / port / IP / ETH-trunk lines before AP name extract.
  - Veto ST/SW / R#/ST# switch fragments; prefer SITE/FLOOR/CLOSET-Rn/APn.
"""

from __future__ import annotations

import argparse
import os
import re
import struct
import sys
import threading
import time
import zipfile
from collections import Counter
from concurrent.futures import ProcessPoolExecutor, as_completed
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET

import olefile
from libvisio_ng._vsd_parser import (
    VSD_NAME2,
    VSD_NAME_LIST2,
    VSD_NAMEIDX,
    VSD_PAGE,
    VSD_PAGES,
    VsdParser,
    _read_pointer,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
# Visio drawings root (change if you rename/move the CDN folder)
ROOT = HERE.parent
DEFAULT_FOLDER = ROOT / "drawings"

# Universal pairing policy (no site/AP hardcoding).
# True (default): zip equal leftover AP/port counts in a box by Y/X order so the
# report still shows the Visio port text (SWH/Workshop). Those *_order links are
# weak — swap-guard + weak-link gates block auto port/IP writes and Finished.
# False: leave leftovers unpaired (no order, no nearest-in-box); connectors also
# skip unpaired multi-AP box members.
# Rollback file: lib/visio_extract_core.py.bak_before_order_demote
USE_BOX_ORDER_PAIRING = True
# Dotted / 4-line enclosures per (source_file, page) — filled during read (not on Shapes sheet).
PAGE_ENCLOSURE_BOXES: dict[tuple[str, str], list[dict]] = {}
# Device symbols (AP icons) cached at read time. Inventory rows do not keep them.
PAGE_DEVICE_SYMBOLS: dict[tuple[str, str], list[dict]] = {}


def _relax_ip_fill_for_row(row: dict) -> bool:
    """Relaxed geometry / subnet fill on ordinary pages. Strict pages
    (crowded multi-subnet signature, any site) prefer blank over a wrong
    guess — wrong IP is worse than blank there."""
    return not _is_strict_page_row(row)

ARCHIVE_NAME = re.compile(
    r"^(old|outdated|obsolete|obsolate|obselete|archive|backup|history)$",
    re.I,
)
OLD_WORD = re.compile(r"(?i)(?:^|[^A-Za-z0-9])(?:old|archive|backup)(?:[^A-Za-z0-9]|$)")
DECOM_PAGE = re.compile(r"decom|discom", re.I)
# A bracket the user typed on a file or a sheet: (old), (decom), (discom), (Decommissioned).
MARKED = re.compile(
    r"\([^)]*(?<![A-Za-z])(?:old|decom\w*|discom\w*)(?![A-Za-z])[^)]*\)",
    re.I,
)
# Floor-plan sheets only show short AP labels; the wireless pages have the real names.
FLOOR_PAGE = re.compile(
    r"floor\s*-?\s*plan|floorplan|physical\s+location|ap\s+physical",
    re.I,
)
# Allow AP11, AP 11, AP-11, AP_11 (hyphen form was previously missed).
AP_BODY = (
    r"(?:[-_\s]*\d{1,3}(?!\d)[A-Za-z0-9_&-]*|"
    r"\s*[_-][A-Za-z][A-Za-z0-9_&-]*)"
)
HOST = re.compile(
    rf"(?<![A-Za-z0-9])([A-Za-z][A-Za-z0-9]{{1,12}}(?:[_/\s-][A-Za-z0-9&]+){{1,12}}[_/\s-]\s*AP{AP_BODY})",
    re.I,
)
AP_TOKEN = re.compile(rf"(?<![A-Za-z0-9])AP{AP_BODY}", re.I)
PREFIX = re.compile(
    r"([A-Za-z][A-Za-z0-9]{1,12}(?:\s*[_/\-]\s*[A-Za-z0-9&]+){0,12}\s*[_/\-]\s*)$",
    re.I,
)
LABEL_AP = re.compile(r"^AP[-_\s]*\d{1,3}(?:[-_][A-Za-z0-9_.&-]+)?$", re.I)
FLOOR_AP = re.compile(r"^(?:G|\d{1,2})\s*/\s*F\s*AP$", re.I)
GENERIC = re.compile(r"^(?:AP[-_\s]*\d{0,3}|(?:G|\d{1,2})/FAP)$", re.I)
MODEL = re.compile(r"(?:cisco|aironet|huawei)\s+ap|\bAP\s*\d{4}\b", re.I)
NOTE = re.compile(r"\b(owned|maintained|decommission|remark)\b", re.I)
AP_NAME = re.compile(
    r"(?i)^[A-Za-z][A-Za-z0-9]{1,12}(?:\s*[/_-]\s*[A-Za-z0-9&]+)*"
    r"\s*[/_-]\s*AP(?:[-_\s]*\d{1,3}(?!\d)|_[A-Za-z])[A-Za-z0-9_&-]*$"
)
DR_NAME = re.compile(r"(?i)^(?P<name>[A-Za-z]{2,10}-DR\d{1,2})\b")
SWITCH_HOST = re.compile(r"(?i)[-_/](?:ST|SW)\d")
# Cisco / catalyst model token used as a weak switch id (YLON-style labels).
SWITCH_MODEL = re.compile(r"(?i)\b(C\d{4}[A-Z0-9-]*)\b")
PORT_TYPE = (
    r"(?:MultiGE|TenGigabitEthernet|XGigabitEthernet|FiveGigabitEthernet|TwoGigabitEthernet|"
    r"GigabitEthernet|FastEthernet|100GE|40GE|25GE|10GE|XGE|GE|Gi|Te|Ten|Fi|Fa|MU|TW|TWE)"
)
PORT = re.compile(
    rf"(?i)(?<![A-Za-z0-9])(?P<port>"
    rf"TWE\s*\d{{1,2}}(?:/\d+){{0,3}}"
    rf"|"
    rf"{PORT_TYPE}"
    rf"\s*/?\s*\d+(?:/\d+){{1,3}})"
    rf"(?:\s*(?P<paren>\([^)]*\)))?"
)
# Insert a space when port type is glued after a digit/letter: …H48UM-1MU1/0/1
GLUED_PORT = re.compile(rf"(?i)(?<=[A-Za-z0-9])(?=(?:{PORT_TYPE})\s*/?\s*\d+(?:/\d+){{1,3}})")
# Softened connector attach (YLON long green lines to inventory boxes).
CONNECTOR_ATTACH = 1.40
CONNECTOR_TIP_LIMIT = 1.60
CONNECTOR_SEG_PAD = 0.55
# A real AP label is a small shape. A roster or title block is larger.
LIST_WIDTH = 6.0
LIST_HEIGHT = 1.6

COLUMNS = [
    "source_file", "page", "page_index", "shape_id", "kind", "text",
    "ap_name", "switch_name", "port", "bracket", "has_interface",
    "pair_method", "pair_confidence", "pair_score", "repeat", "follow_up", "reader",
]
# The Shapes sheet keeps the label and the kind. The matched name, switch,
# port, and bracket stay inside the pairing and are not written out.
SHEET_COLUMNS = [
    "source_file", "page", "page_index", "shape_id", "kind", "text",
    "ap_name", "switch_name", "port", "bracket", "has_interface",
    "pair_method", "pair_confidence", "pair_score", "repeat", "follow_up", "reader",
    "readiness_score", "readiness_tier", "readiness_detail",
    "visio_ip", "visio_ip_drawn", "visio_ip_read", "visio_ip_shape_id", "visio_ip_from", "visio_ip_geom",
    "ip_sandwich_margin", "ip_shape_id_gap",
    "ip_vote_pass", "ip_vote_detail", "ip_pair_tier",
    "port_vote_pass", "port_vote_detail",
    "shape_x", "shape_y",
    "audit_shape_signed_delta", "audit_nearest_abs_gap", "audit_column_under_ap",
    "audit_heatmap_cell", "audit_heatmap_same_cell", "audit_box_inversions",
    "audit_h_reconcile_skip", "audit_election_effective",
    "glue_audit", "tripod_ok",
    "soft_port", "soft_switch", "soft_bracket", "soft_pair_method",
    "soft_pair_confidence", "soft_pair_score", "soft_port_reason", "soft_interface_shape_id",
]

# Plain-language reasons on sheet ``Soft port links`` (first-time readers).
SOFT_PORT_REASON_TEXT = {
    "port_far_from_ap": "Port text is far from the AP icon — check on the drawing",
    "port_closer_other_ap": "Another AP on this page is closer to this port label",
    "port_label_other_ap_name": "Port label text names a different AP",
    "loose_harvest_only": "Port read from loose switch text (weak geometry)",
}

SOFT_PORT_LINKS_COLS = [
    "source_file",
    "page",
    "page_index",
    "ap_name",
    "switch_name",
    "port",
    "port_compare_key",
    "bracket",
    "pair_method",
    "pair_confidence",
    "pair_score",
    "why_not_certified",
    "glue_audit",
    "ap_shape_id",
    "interface_shape_id",
    "ap_text",
    "interface_text",
    "visio_ip",
    "visio_ip_read",
    "readiness_tier",
    "readiness_detail",
    "used_in_step_03",
]
FILE_COLUMNS = [
    "source_file",
    "aps",
    "potential_aps",
    "interfaces",
    "potential_interfaces",
    "shapes",
    "reader",
]
KINDS = (
    "ap",
    "potential-ap",
    "dr-switch",
    "switch",
    "interface",
    "potential-interface",
    "switch-port",
    "switch-link",
    "other",
)
SITE_ORDER = (
    "ap",
    "potential-ap",
    "interface",
    "potential-interface",
    "switch",
    "dr-switch",
    "switch-port",
    "switch-link",
    "other",
)
SITE_LABEL = {
    "ap": "APs",
    "potential-ap": "Potential-APs",
    "interface": "Interfaces",
    "potential-interface": "Potential-Interfaces",
    "switch": "Switch",
    "dr-switch": "DR-switch",
    "switch-port": "Switch-port",
    "switch-link": "Switch-link",
    "other": "Other",
}

# IPv4 often drawn under AP icons / name plates
IP_ADDR_RE = re.compile(r"\b\d{1,3}(?:\.\d{1,3}){3}\b")
# Optional master/name hints across vendors (bonus only — never required)
AP_ICON_NAME_HINT = re.compile(
    r"(?i)\b(?:access\s*point|wireless\s*ap|\bap\b|aironet|air-cap|air-lap|"
    r"cisco.?ap|huawei|aruba|ruckus|meraki|unifi|ubiquiti|extreme|fortinet|"
    r"cambium|mikrotik|engeniust|c9115|c9120|c9130|c2802|c3802|ap\d{3,4})\b"
)
# Loose path (legacy extract helper); potential-AP now requires AP_LOCATION_PATH_RE.
PATH_NO_AP_RE = re.compile(
    r"(?i)^[A-Za-z][A-Za-z0-9]{1,14}"
    r"(?:[/_-][A-Za-z0-9& ]+){1,10}$"
)
# Straight AP naming: SITE / FLOOR / CLOSET-Rn / LOCATION...
# Closet may be C1, TB, Testroom, etc. — not only C#. Matches confirmed AP paths.
AP_LOCATION_PATH_RE = re.compile(
    r"(?i)^"
    r"(?P<site>[A-Za-z][A-Za-z0-9]{1,14})"
    r"[/_]"
    r"(?P<floor>(?:G|M|B|\d{1,2})\s*/?\s*F|GF|MF|BF)"
    r"[/_]"
    r"(?P<closet>[A-Za-z][A-Za-z0-9]{0,24})"
    r"[-_]"
    r"(?P<rack>R\d{1,2})"
    r"[/_]"
    r"(?P<rest>.+)$"
)
# Confirmed AP path: SITE/FLOOR/CLOSET-Rn/APn… (AP-11 allowed)
AP_CONFIRMED_PATH_RE = re.compile(
    r"(?i)^"
    r"(?P<site>[A-Za-z][A-Za-z0-9]{1,14})"
    r"[/_]"
    r"(?P<floor>(?:G|M|B|\d{1,2})\s*/?\s*F|GF|MF|BF)"
    r"[/_]"
    r"(?P<closet>[A-Za-z][A-Za-z0-9]{0,24})"
    r"[-_]"
    r"(?P<rack>R\d{1,2})"
    r"[/_]"
    r"(?P<rest>AP(?:[-_\s]*\d{1,3}(?!\d)|_[A-Za-z]).*)"
    r"$"
)
AP_TOKEN_IN_TEXT = re.compile(r"(?i)\bAP[-_\s]*\d{1,3}\b")
# Switch chassis inside a name (…_ST1-C9200…), NOT site codes like ST1/1F/…
AP_SWITCH_CHASSIS_RE = re.compile(r"(?i)[-_/](?:ST|SWS?)\d+-")
# Same-box PREFIX junk: R1/ST1-… (rack/switch, no floor)
AP_PREFIX_JUNK_RE = re.compile(r"(?i)^R\d{1,2}[-_/](?:ST|SWS?)\d")
SWITCH_PATH_RE = re.compile(r"(?i)(?:^|/)(?:ST\d+|SWS?\d*)-")
# Floor token — used to tell real AP paths from switch-fragment "APs"
AP_FLOOR_TOKEN_RE = re.compile(
    r"(?i)(?:^|[_/])(?:\d{1,2}F|GF|MF|BF|RF|UG)(?:[_/]|$)"
)
# Roster / power-schedule ranges: "AP11-20", "AP 31-40 71-80" (not AP-11-Corridor)
AP_NUMERIC_RANGE_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])AP[-_\s]*\d{1,3}\s*-\s*\d{1,3}\b"
)
# Inventory / title blurbs: "AP16 pcs", "… Model 9136I, Switchport …"
AP_INVENTORY_BLURB_RE = re.compile(
    r"(?i)\b(?:pcs|pieces|nos\.?|qty)\b|\bmodels?\b|\bswitch\s*ports?\b"
)
# Closet / AP-cabinet switches (APCSW1 etc.) — not wireless APs.
# Existing SWITCH_HOST misses these because there is no separator before SW.
SWITCH_CLOSET_RE = re.compile(
    r"(?i)(?:^|[-_/])(?:APCSW|ACSW|APSW|ASW|SWC|SWA)\d*\b"
)
# Non-AP equipment last segments (optional hygiene; low FP risk for AP labels)
EQUIP_LAST_RE = re.compile(
    r"(?i)(?:^|[-_/])(?:UPS|PDU|CCTV|NVR)\d*\b"
)
ETH_TRUNK_RE = re.compile(r"(?i)\beth[\s_-]*trunk\b")
STACK_WORD_RE = re.compile(r"(?i)(?:^|[^A-Za-z0-9])stacks?(?:[^A-Za-z0-9]|$)")
# Site code or path segment that is only CR / DR (core/DR drawings — not AP plates)
CR_DR_SITE_RE = re.compile(r"(?i)^(?:CR|DR)$")
CR_DR_SEGMENT_RE = re.compile(r"(?i)(?:^|/)(?:CR|DR)(?:/|$)")
BARE_IFACE_LINE_RE = re.compile(
    rf"(?i)^(?:(?:{PORT_TYPE})|G)\s*/?\s*\d+(?:/\d+){{1,3}}$"
)


def decompress_visio(self, data, offset, length):
    end = min(offset + length, len(data))
    src = data[offset:end]
    out = bytearray()
    ring = bytearray(4096)
    pos = 0
    index = 0
    size = len(src)
    while index < size:
        flag = src[index]
        index += 1
        if index >= size:
            break
        mask = 1
        for _bit in range(8):
            if index >= size:
                break
            if flag & mask:
                value = src[index]
                index += 1
                ring[pos & 4095] = value
                out.append(value)
                pos += 1
            else:
                if index > size - 2:
                    break
                addr1 = src[index]
                addr2 = src[index + 1]
                index += 2
                copy_length = (addr2 & 15) + 3
                pointer = ((addr2 & 0xF0) << 4) | addr1
                pointer = pointer - 4078 if pointer > 4078 else pointer + 18
                for step in range(copy_length):
                    value = ring[(pointer + step) & 4095]
                    ring[(pos + step) & 4095] = value
                    out.append(value)
                pos += copy_length
            mask <<= 1
    return bytes(out)


VsdParser._decompress_stream = decompress_visio


def clean(value) -> str:
    if value is None:
        return ""
    return " ".join(str(value).replace("\r", " ").replace("\n", " ").split())


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def display_name(name: str) -> str:
    text = clean(name)
    text = re.sub(r"\s*([/_-])\s*", r"\1", text)
    text = re.sub(r"(?i)AP\s+(\d)", r"AP\1", text)
    # Visio sometimes pads a space before APn: YTB_4F_C1-R1 AP1-Office → _
    text = re.sub(r"(?i)(?<=[A-Za-z0-9])\s+(?=AP[-_\s]*\d{1,3}\b)", "_", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_name(name: str) -> str:
    return display_name(name).upper().replace(" ", "")


def join_ap_spaces(text: str) -> str:
    """Join Visio padding spaces / quotes that sit inside one AP hostname."""
    if not text:
        return ""
    t = " ".join(str(text).replace("\r", "\n").replace("\n", " ").split())
    t = (
        t.replace("\u2018", "")
        .replace("\u2019", "")
        .replace("\u201c", "")
        .replace("\u201d", "")
        .replace("'", "")
        .replace('"', "")
    )
    t = re.sub(r"\s*([/_])\s*", r"\1", t)
    t = re.sub(r"(?i)\bAP\s+(\d{1,3})(?!\d)", r"AP\1", t)
    t = re.sub(r"(?i)\bAP\s*[-_]\s*(\d{1,3})(?!\d)", r"AP-\1", t)
    # Path padding before APn / AP_Letter forms
    t = re.sub(r"(?i)(?<=[A-Za-z0-9])\s+(?=AP(?:[-_\s]*\d{1,3}|_[A-Za-z]))", "_", t)
    t = re.sub(r"(?i)\b(AP\d{1,3})\s*-\s*", r"\1-", t)
    t = re.sub(r"(?i)\b(AP[-_]?\d{1,3}-)\s+(?=[A-Za-z0-9])", r"\1", t)
    t = re.sub(r"(?i)\b(AP\d{1,3})\s*_\s*", r"\1_", t)
    return t.strip()


def strip_trailing_junk(name: str) -> str:
    if not name:
        return ""
    cut = re.split(r"\b\d{1,3}(?:\.\d{1,3}){3}\b", name, maxsplit=1)[0]
    cut = re.split(r"\b[0-9a-f]{4}(?:\.[0-9a-f]{4}){2}\b", cut, maxsplit=1, flags=re.I)[0]
    cut = re.split(r"\b[0-9a-f]{2}(?::[0-9a-f]{2}){5}\b", cut, maxsplit=1, flags=re.I)[0]
    cut = re.split(
        r"\b(?:C\d{4}\w*|AIR-\w+|AP\d{4}\w*|C9130\w*|C9120\w*|C9115\w*|C2802\w*|C3802\w*)\b",
        cut,
        maxsplit=1,
        flags=re.I,
    )[0]
    cut = re.split(r"(?i)\s+(?:GE|Gi|Te|Ten|MultiGE|GigabitEthernet)\b", cut, maxsplit=1)[0]
    return cut.strip(" ,;>|")


def _extend_trailing_desc(name: str, source: str) -> str:
    """Keep room words that sit after a space, such as ``Plant Branch``.

    Stops before an IP, a port, or another AP number, so those stay off the name.
    A name with nothing after it is returned unchanged.
    """
    src = join_ap_spaces(source or "")
    base = display_name(name or "")
    if not src or not base:
        return name
    idx = src.lower().find(base.lower())
    if idx < 0:
        return name
    rest = src[idx + len(base) :]
    words: list[str] = []
    while len(words) < 6:
        match = re.match(r"\s+([A-Za-z][A-Za-z0-9_&.'’()-]*)", rest)
        if not match:
            break
        word = match.group(1).strip(".-_")
        if not word:
            break
        # A slash after this word starts another path, such as the next AP.
        if rest[match.end() :].lstrip().startswith("/"):
            break
        if re.match(r"(?i)^AP[-_]?\d", word):
            break
        if re.match(rf"(?i)^(?:{PORT_TYPE})\d*", word):
            break
        if re.fullmatch(r"\d+(?:/\d+)*", word):
            break
        # Hardware model, for example C9130AXI, is not part of the AP name.
        if re.fullmatch(r"[A-Za-z]{1,4}\d{3,}[A-Za-z0-9]*", word):
            break
        words.append(match.group(1))
        rest = rest[match.end() :]
    if not words:
        return name
    extended = f"{base} {' '.join(words)}".strip()
    if not _is_valid_confirmed_ap_name(extended):
        return name
    return extended


def _drop_combined_ap_labels(names: list[str]) -> list[str]:
    """Keep the AP hostname. Drop a switch+port+AP label that repeats that hostname."""
    cleaned: list[str] = []
    for name in names:
        if name and name not in cleaned:
            cleaned.append(name)
    keep: list[str] = []
    for name in cleaned:
        folded = name.casefold()
        combined = False
        for other in cleaned:
            if other == name:
                continue
            other_folded = other.casefold()
            if folded.endswith(other_folded) and len(name) > len(other) + 1:
                combined = True
                break
            if other_folded in folded and (" " in name or PORT.search(name)):
                combined = True
                break
        if not combined:
            keep.append(name)
    return keep or cleaned


def full_ap_names(text: str) -> list[str]:
    """AP hostnames with spaces joined first so room parts are not chopped."""
    raw = _ap_extract_text(text) or (text or "")
    tight = join_ap_spaces(raw)
    found: list[str] = []
    for source in (tight, join_ap_spaces(strip_trailing_junk(raw)), raw):
        if not source:
            continue
        for name in candidate_names(source):
            fixed = display_name(join_ap_spaces(name))
            fixed = display_name(join_ap_spaces(strip_trailing_junk(fixed)))
            fixed = _extend_trailing_desc(fixed, source)
            if not fixed or re.search(r"(?i)AP[-_\s]*\d{1,3}-$", fixed):
                continue
            if not _is_valid_confirmed_ap_name(fixed):
                continue
            if fixed not in found:
                found.append(fixed)
        found = _drop_combined_ap_labels(found)
        if found:
            return found
    whole = display_name(join_ap_spaces(strip_trailing_junk(raw)))
    if whole and _is_valid_confirmed_ap_name(whole):
        return [whole]
    m = re.search(
        r"(?i)([A-Za-z][A-Za-z0-9]{1,12}(?:[/_-][A-Za-z0-9&]+){0,12}"
        r"[/_-]AP[-_\s]*\d{1,3}[A-Za-z0-9_&-]*)",
        join_ap_spaces(raw),
    )
    if m:
        name = _extend_trailing_desc(display_name(m.group(1)), join_ap_spaces(raw))
        return [name] if _is_valid_confirmed_ap_name(name) else []
    return []


def best_ap_name(text: str, preferred: str = "") -> str:
    names = full_ap_names(text)
    pref = display_name(join_ap_spaces(preferred or ""))
    if pref and not re.search(r"(?i)AP\d{1,3}-$", pref):
        if not names:
            return pref
        key = normalize_name(pref)
        for name in names:
            if normalize_name(name) == key:
                return name
    if not names:
        return "" if re.search(r"(?i)AP\d{1,3}-$", pref or "") else pref

    def rank(name: str) -> tuple:
        return (
            0 if AP_NAME.match(name) else 1,
            0 if ("/" in name or name.count("-") >= 2) else 1,
            -len(name),
        )

    return sorted(names, key=rank)[0]




def retired_reason(text: str) -> str:
    name = (text or "").strip()
    if not name:
        return ""
    if MARKED.search(name):
        return "marked (old) or (decom)/(discom)"
    if re.search(r"decom|discom", name, re.I):
        return "decommissioned"
    if ARCHIVE_NAME.match(name) or re.search(r"obsolete|outdated", name, re.I) or OLD_WORD.search(name):
        return "old"
    return ""


def _skip_reason(path: Path, folder: Path) -> str:
    try:
        parts = path.relative_to(folder).parts
    except ValueError:
        parts = path.parts
    for part in parts:
        reason = retired_reason(part)
        if reason:
            return reason
    return ""


def _collapse(text: str) -> str:
    return re.sub(r"\s+", "", text).strip("/* ")


def _port_text(match: re.Match) -> str:
    return re.sub(r"\s+", "", match.group("port"))


def _bracket(match: re.Match) -> str:
    paren = match.group("paren") or ""
    return paren[1:-1].strip() if paren.startswith("(") and paren.endswith(")") else ""


def _switch_host(text: str) -> str:
    """Hostname in front of a port. A space before ST/SW is joined, so brackets are not required."""
    raw = clean(text).lstrip("*").strip()
    if not raw:
        return ""
    token = re.sub(r"\s+", "", raw).strip("/")
    if len(token) < 6 or AP_NAME.match(token):
        return ""
    if re.fullmatch(r"(?i)[A-Za-z]{2,10}-DR\d{1,2}", token):
        return ""
    if not SWITCH_HOST.search(token):
        return ""
    if not re.match(r"(?i)[A-Za-z]", token):
        return ""
    return token


def _unglue_port_text(text: str) -> tuple[str, bool]:
    """Insert a space before a glued port token. Returns (fixed_text, missing_space)."""
    raw = text or ""
    if not GLUED_PORT.search(raw):
        return raw, False
    return GLUED_PORT.sub(" ", raw, count=1), True


def _is_switch_model(name: str) -> bool:
    return bool(re.fullmatch(r"(?i)C\d{4}[A-Z0-9-]*", (name or "").strip()))


def _switch_model_host(text: str) -> str:
    """Weak switch id from a model token (C9300, C9200L-24UXG-4X, …)."""
    raw = clean(text)
    if not raw:
        return ""
    # Prefer a short lone model in front of the port (YLON: "C9300 TEN1/0/18").
    compact = re.sub(r"\s+", "", raw)
    if re.fullmatch(r"(?i)C\d{4}[A-Z0-9-]*", compact):
        return compact.upper()
    match = SWITCH_MODEL.search(raw)
    if not match:
        return ""
    # Do not treat a long hostname that merely contains C9xxx as a model label.
    if SWITCH_HOST.search(compact) or len(compact) > 24:
        return ""
    return match.group(1).upper()


def _port_only(text: str) -> bool:
    stripped = PORT.sub(" ", text)
    stripped = re.sub(r"\(([^)]{0,16})\)", " ", stripped)
    return not re.search(r"[A-Za-z]", stripped)


def hostnames(raw: str) -> list[str]:
    """One hostname per AP token, the same way the full-name workbook reads a label."""
    found = []
    for match in AP_TOKEN.finditer(raw):
        prefix = PREFIX.search(raw[: match.start()])
        if prefix:
            name = display_name(prefix.group(1) + match.group(0))
        else:
            bare = display_name(match.group(0))
            stripped = raw.strip().lstrip("/-_ ")
            if stripped != match.group(0).strip() and stripped != bare:
                continue
            if not (
                LABEL_AP.match(bare)
                or re.fullmatch(r"(?i)AP[-_\s]*\d{1,3}[-_][A-Za-z0-9_.&-]+", bare)
            ):
                continue
            name = bare
        if re.fullmatch(r"(?i)(?:cisco|aironet|huawei|wireless)[-_/ ]*AP\d.*", name):
            continue
        if not _is_valid_confirmed_ap_name(name):
            continue
        if name not in found:
            found.append(name)
    return found


def candidate_names(text: str) -> list[str]:
    """AP hostnames written in this label. Several names means the label is a list."""
    # Debug: strip switch/port/IP lines first so PREFIX cannot attach ST1- to APn.
    stripped = _ap_extract_text(text)
    raw = clean(stripped if stripped.strip() else text)
    if not raw or raw.startswith("*"):
        return []
    if NOTE.search(raw) and len(raw.split()) > 6:
        return []
    if MODEL.search(raw) and "/" not in raw:
        return []
    found = []
    for name in hostnames(raw):
        if name not in found:
            found.append(name)
    if not (NOTE.search(raw) and len(raw.split()) > 8 and found):
        for item in HOST.findall(raw):
            name = display_name(item)
            if len(AP_TOKEN.findall(name)) != 1:
                continue
            if not _is_valid_confirmed_ap_name(name):
                continue
            if name not in found:
                found.append(name)
    found = _drop_combined_ap_labels(found)
    if found:
        return found
    if FLOOR_AP.match(raw) or LABEL_AP.match(raw):
        name = display_name(raw)
        return [name] if _is_valid_confirmed_ap_name(name) else []
    return []


def _blank() -> dict:
    return {
        "kind": "other",
        "ap_name": "",
        "switch_name": "",
        "port": "",
        "bracket": "",
        "missing_space": False,
        "model_only": False,
    }


def classify(text: str) -> dict:
    """Kind from the words on the label, before the list and size checks."""
    raw = text or ""
    fixed, missing_space = _unglue_port_text(raw)
    label = clean(fixed)
    found = _blank()
    found["missing_space"] = missing_space
    found["model_only"] = False
    if not label:
        return found
    if AP_NAME.match(label):
        found["kind"] = "ap"
        found["ap_name"] = display_name(label)
        return found
    ports = list(PORT.finditer(label))
    if not ports and DR_NAME.match(label):
        found["kind"] = "dr-switch"
        found["switch_name"] = DR_NAME.match(label).group("name").upper()
        return found
    if ports:
        first = ports[0]
        host = _switch_host(label[: first.start()])
        model = "" if host else _switch_model_host(label[: first.start()])
        port = _port_text(first)
        bracket = _bracket(first)
        # Brackets do not decide the kind. A hostname plus a port, and a port
        # with no hostname, are both port sources. Pairing with an AP later
        # promotes the one that sits with that AP to an interface.
        if host:
            found["kind"] = "switch-port"
            found["switch_name"] = host
            found["port"] = port
            found["bracket"] = bracket
            return found
        if model:
            # YLON-style: "C9300 TEN1/0/18" — accepted, low score later.
            found["kind"] = "switch-port"
            found["switch_name"] = model
            found["port"] = port
            found["bracket"] = bracket
            found["model_only"] = True
            return found
        if _port_only(label):
            found["kind"] = "switch-link"
            found["port"] = port
            found["bracket"] = bracket
            return found
        return found
    host = _switch_host(label)
    if host:
        found["kind"] = "switch"
        found["switch_name"] = host
    return found


def _ap_labels(text: str) -> list[str]:
    """AP names on this label. A second match that is really a port line is not another AP."""
    found = []
    for name in candidate_names(text):
        if PORT.search(name):
            continue
        if name not in found:
            found.append(name)
    return found


def is_list_shape(text: str, width: float, height: float) -> bool:
    """A wide roster is not a set of access points. A narrow stack of full names is.

    A tall callout that is still one access-point path keeps that access point.
    """
    names = _ap_labels(text)
    if not names:
        return False
    if (width or 0) > LIST_WIDTH:
        return True
    if len(names) > 1:
        return False
    if (height or 0) > LIST_HEIGHT:
        name = names[0]
        if "/" in name or name.count("-") >= 2 or AP_NAME.match(clean(name)):
            return False
        return True
    return False


def describe(text: str, width: float = 0, height: float = 0) -> dict:
    """Final kind. A list of AP names stays other. One AP name stays an AP even when the line also contains a port."""
    names = [n for n in _ap_labels(text) if _is_valid_confirmed_ap_name(n)]
    kind = classify(text)
    if is_list_shape(text, width, height):
        if kind["kind"] in {"ap", "dr-switch"}:
            return _blank()
        return kind
    if len(names) == 1:
        found = _blank()
        found["kind"] = "ap"
        found["ap_name"] = names[0]
        host, port, bracket, missing = _port_on_text(text)
        found["switch_name"] = host
        found["port"] = port
        found["bracket"] = bracket
        found["missing_space"] = missing
        found["model_only"] = _is_switch_model(host)
        return found
    # Debug: never keep classify() kind=ap when name failed the stricter gates
    if kind.get("kind") == "ap" and not _is_valid_confirmed_ap_name(kind.get("ap_name") or ""):
        kind = dict(kind)
        kind["kind"] = "other"
        kind["ap_name"] = ""
    return kind


def _distance(left, right) -> float:
    return ((left[0] - right[0]) ** 2 + (left[1] - right[1]) ** 2) ** 0.5


def _outside(point, center, width: float, height: float) -> float:
    dx = max(abs(point[0] - center[0]) - max(width, 0.0) / 2, 0.0)
    dy = max(abs(point[1] - center[1]) - max(height, 0.0) / 2, 0.0)
    return (dx * dx + dy * dy) ** 0.5


def _is_icon(shape: dict) -> bool:
    width, height = shape.get("w") or 0, shape.get("h") or 0
    if height <= 0 or not (0.15 <= width <= 0.90 and 0.15 <= height <= 0.90):
        return False
    return 0.55 <= (width / height) <= 1.80


def _icon_name_hint_score(shape: dict) -> int:
    """Bonus when Visio Name/NameU suggests an AP stencil (any vendor/model)."""
    blob = f"{shape.get('nameu') or ''} {shape.get('type') or ''}"
    if AP_ICON_NAME_HINT.search(blob):
        return 3
    return 0


def _is_device_symbol(shape: dict) -> bool:
    """Vendor/model-agnostic AP device symbol (not only small Foreign icons).

    SSP / Huawei pages often use tall Visio Shape masters (~1.7 x 2.8) rather than
    compact Foreign images. Some of those masters also have dashed LinePattern and
    were previously mis-tagged as dotted_box — tall dashed shapes are still allowed.
    """
    if shape.get("text") or shape.get("begin") or not shape.get("center"):
        return False
    if shape.get("four_line_frame"):
        return False
    w = abs(shape.get("w") or 0)
    h = abs(shape.get("h") or 0)
    if w <= 0 or h <= 0:
        return False
    # Wide/square dashed rectangles are grouping frames, not AP appliances
    if shape.get("dotted_box") and w >= h * 0.95:
        return False
    # Classic compact icon / photo
    if _is_icon(shape):
        return True
    if (shape.get("type") or "").casefold() == "foreign" and 0.10 <= w <= 3.2 and 0.10 <= h <= 3.8:
        return True
    if _icon_name_hint_score(shape) > 0 and 0.20 <= w <= 3.2 and 0.20 <= h <= 3.8:
        return True
    # Tall/wide appliance symbols used on wireless pages
    if 0.35 <= w <= 2.9 and 0.35 <= h <= 3.8:
        ratio = max(w, h) / min(w, h)
        if ratio <= 5.5:
            return True
    return False


def _is_ap_like_icon(shape: dict) -> bool:
    """Backward-compatible name: any AP-like device symbol."""
    return _is_device_symbol(shape)


def _symbol_size_key(shape: dict) -> tuple[float, float]:
    return (round(abs(shape.get("w") or 0), 2), round(abs(shape.get("h") or 0), 2))


def _learn_ap_symbol_sizes(confirmed_aps: list[dict], shapes: list[dict]) -> set[tuple[float, float]]:
    """Sizes of no-text symbols that sit next to confirmed APs on this page."""
    learned: set[tuple[float, float]] = set()
    for ap in confirmed_aps:
        if ap.get("x") is None:
            continue
        best = None
        for shape in shapes:
            if not _is_device_symbol(shape):
                continue
            dx = abs(shape["center"][0] - ap["x"])
            dy = abs(shape["center"][1] - ap["y"])
            if dx > 1.20 or dy > 1.60:
                continue
            dist = (dx * dx + dy * dy) ** 0.5
            rank = (dist, dx, dy)
            if best is None or rank < best[0]:
                best = (rank, shape)
        if best is not None:
            learned.add(_symbol_size_key(best[1]))
    return learned


def _matches_learned_symbol(shape: dict, learned: set[tuple[float, float]], tol: float = 0.35) -> bool:
    if not learned:
        return False
    w, h = abs(shape.get("w") or 0), abs(shape.get("h") or 0)
    for lw, lh in learned:
        if abs(w - lw) <= tol and abs(h - lh) <= tol:
            return True
    return False


def _image_center(ap: dict, shapes: list[dict]):
    """AP icon/symbol center above or below the AP text label (fallback: label center)."""
    ax, ay = ap["x"], ap["y"]
    best = None
    for shape in shapes:
        if not _is_device_symbol(shape):
            continue
        dx = abs(shape["center"][0] - ax)
        dy = abs(shape["center"][1] - ay)
        # Compact icons are close; tall appliance symbols can share nearly the same pin.
        if dx > 1.20 or not (0.0 <= dy <= 1.60):
            continue
        rank = (
            0 if (shape.get("type") or "").casefold() == "foreign" else 1,
            -_icon_name_hint_score(shape),
            dy,
            dx,
        )
        if best is None or rank < best[0]:
            best = (rank, shape["center"])
    return best[1] if best else None


def _text_lines(text: str) -> list[str]:
    return [ln.strip() for ln in re.split(r"\r\n|\n|\r", text or "") if ln.strip()]


def _is_bogus_ap_name(name: str) -> bool:
    """True when an extracted 'AP' is a switch/port fragment — not a site like ST1/1F/…

    Rejects same-box PREFIX junk (R1/ST1-…) and embedded chassis (…_ST1-C9200…).
    Does NOT reject site codes that start with ST1/ or SW1/ (no trailing hyphen after id).
    Also rejects roster ranges (AP11-20) and inventory blurbs (…AP16 pcs…).
    """
    s = (name or "").strip()
    if not s:
        return True
    compact = re.sub(r"\s+", "", s)
    # Title / note shapes often wrapped in parentheses
    if s.lstrip().startswith("("):
        return True
    # "AP11-20", "AP 31-40 71-80" — roster numeric ranges, NOT hostnames.
    # Exception: real DNAC short names embedded in a floor path, e.g.
    #   BPS-MGT/2F/TE-R2/AP2-2   or   …/ AP2-2  (space before APx is OK).
    # Still reject path-looking roster spans like SITE/5F/…/AP11-20.
    if AP_NUMERIC_RANGE_RE.search(s) or AP_NUMERIC_RANGE_RE.search(compact):
        path_short_ap = False
        m_short = re.search(r"(?i)[/_]AP(\d{1,3})-(\d{1,3})\b", compact)
        if m_short and AP_FLOOR_TOKEN_RE.search(compact):
            left_n, right_n = int(m_short.group(1)), int(m_short.group(2))
            # Ascending multi-digit spans remain roster-like even on a path.
            if not (left_n >= 10 and right_n > left_n):
                path_short_ap = True
        if not path_short_ap:
            return True
    if AP_INVENTORY_BLURB_RE.search(s):
        return True
    # R1/ST1-… or R1/ST1-AP2 (no real floor) — classic same-box false AP
    if AP_PREFIX_JUNK_RE.match(compact):
        return True
    # Chassis id always written ST1- / SWS1- with a hyphen after the number
    if AP_SWITCH_CHASSIS_RE.search(compact):
        return True
    if SWITCH_CLOSET_RE.search(compact) or EQUIP_LAST_RE.search(compact):
        return True
    # Switch path segment …/ST1-… without a floor token anywhere
    if SWITCH_PATH_RE.search(compact) and not AP_FLOOR_TOKEN_RE.search(compact):
        return True
    return False


def _is_valid_confirmed_ap_name(name: str) -> bool:
    """Confirmed AP: has one APn/AP_Letter token, path-like, not a switch fragment.

    Accepts AP11, AP-11, AP_A203, SITE_FLOOR_Cx-Ry_APn, and slash forms.
    Does not hardcode site names (ST1, GBG, BPS, … all OK when path is real).
    Rejects roster ranges and inventory title text.
    """
    if not (name or "").strip():
        return False
    joined = join_ap_spaces(name)
    s = display_name(joined)
    if _is_bogus_ap_name(s) or _is_bogus_ap_name(name):
        return False
    candidates = [s, re.sub(r"\s+", "", s)]
    # Underscore-normalize residual "…R1 AP1…"
    spaced = re.sub(r"(?i)(?<=[A-Za-z0-9])\s+(?=AP(?:[-_\s]*\d|_[A-Za-z]))", "_", s)
    if spaced not in candidates:
        candidates.append(display_name(spaced))

    for cand in candidates:
        if not cand or _is_bogus_ap_name(cand):
            continue
        # Bare LABEL_AP must not be a numeric range (AP11-20).
        # Bare AP2-2 alone stays rejected; path forms are handled below.
        if LABEL_AP.match(cand):
            if AP_NUMERIC_RANGE_RE.search(cand):
                # Allow only when this "LABEL" is actually a full floor path
                # (LABEL_AP is ^AP…$ so this branch is bare tokens only)
                continue
            return True
        if FLOOR_AP.match(cand):
            return True
        if AP_NAME.match(cand) or AP_CONFIRMED_PATH_RE.match(cand):
            return True
        # General path + exactly one AP token (AP_A203, AP-11, AP12-Room, …)
        ap_hits = list(AP_TOKEN.finditer(cand))
        if len(ap_hits) != 1:
            continue
        if not re.search(r"[/_]", cand):
            continue
        # Prefer names that include a floor token (site/floor/…/APn)
        if AP_FLOOR_TOKEN_RE.search(cand):
            return True
        # Or classic AP_NAME-like structure with ≥2 separators before AP
        if cand.upper().count("/") + cand.upper().count("_") >= 2:
            return True
    return False


def _ap_extract_text(text: str) -> str:
    """Drop pure switch/port/IP lines; never drop a line that already contains APn."""
    lines = _text_lines(text)
    if not lines:
        return text or ""
    kept: list[str] = []
    for ln in lines:
        # Keep any line that already carries an AP token (same-box safe)
        if AP_TOKEN.search(ln) or AP_TOKEN_IN_TEXT.search(ln):
            kept.append(ln)
            continue
        if _is_ip_line(ln) or _is_portish_line(ln) or _is_switch_name_line(ln):
            continue
        if ETH_TRUNK_RE.search(ln) or STACK_WORD_RE.search(ln):
            continue
        compact = re.sub(r"\s+", "", ln)
        if AP_SWITCH_CHASSIS_RE.search(compact) and PORT.search(ln):
            continue
        if SWITCH_PATH_RE.search(ln) or SWITCH_CLOSET_RE.search(compact):
            continue
        kept.append(ln)
    return "\n".join(kept) if kept else ""


def _potential_rest_ok(name: str) -> bool:
    """Reject potential location tails that look like equipment / empty junk."""
    match = _ap_location_path_match(name)
    if not match:
        return False
    rest = (match.group("rest") or "").strip()
    if len(rest) < 3:
        return False
    if re.fullmatch(r"\d+", rest):
        return False
    if _is_bogus_ap_name(rest) or _name_has_switch_equip(rest):
        return False
    if ETH_TRUNK_RE.search(rest) or STACK_WORD_RE.search(rest):
        return False
    return True


def _is_ip_line(line: str) -> bool:
    return bool(IP_ADDR_RE.fullmatch((line or "").strip()))


def _is_valid_interface_port(port: str, text: str = "") -> bool:
    """Reject dotted-box IP callouts masquerading as switch ports."""
    p = clean(port or "")
    if not p or _is_ip_line(p):
        return False
    if IP_ADDR_RE.fullmatch(re.sub(r"\s+", "", p)):
        return False
    if not PORT.search(p) and not re.search(
        r"(?i)^(?:MU|GI|GE|TE|FA|TEN|TW|TWE|XGE|MultiGE)", p
    ):
        return False
    blob = clean(text or p)
    if _is_ip_line(blob):
        return False
    stripped_lines = [
        ln.strip()
        for ln in blob.replace("\r", "\n").split("\n")
        if ln.strip()
    ]
    if stripped_lines and all(_is_ip_line(ln) for ln in stripped_lines):
        return False
    return True


def _resolve_interface_shape_id(
    ap: dict, iface: dict | None, ordered: list[dict]
) -> str:
    """Prefer switch-port shapes over duplicate Visio IDs that are IP callouts."""
    if iface and _is_valid_interface_port(
        str(iface.get("port") or ap.get("port") or ""),
        str(iface.get("text") or ""),
    ):
        return str(iface.get("shape_id") or "")
    scripts = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from common import normalize_port

    port_key = normalize_port(str(ap.get("port") or ""))
    if not port_key:
        return ""
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    for row in ordered:
        if row.get("kind") != "switch-port":
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        if normalize_port(str(row.get("port") or "")) != port_key:
            continue
        if _is_valid_interface_port(str(row.get("port") or ""), str(row.get("text") or "")):
            return str(row.get("shape_id") or "")
    return ""


def _interface_label_text(iface: dict | None, ap: dict | None) -> str:
    """Links export: never show a lone IP as the interface line."""
    text = str((iface or {}).get("text") or "").strip()
    port = str((iface or {}).get("port") or (ap or {}).get("port") or "")
    if text and _is_valid_interface_port(port, text):
        return text
    if not ap:
        return ""
    parts = (ap.get("switch_name"), ap.get("port"), ap.get("bracket"))
    synth = " ".join(str(p).strip() for p in parts if clean(str(p or "")))
    if synth and _is_valid_interface_port(str(ap.get("port") or ""), synth):
        return synth
    return ""


def _is_switch_name_line(line: str) -> bool:
    s = (line or "").strip()
    if not s:
        return False
    compact = re.sub(r"\s+", "", s)
    if SWITCH_PATH_RE.search(s) or SWITCH_HOST.search(compact):
        return True
    if SWITCH_CLOSET_RE.search(s) or SWITCH_CLOSET_RE.search(compact):
        return True
    if EQUIP_LAST_RE.search(s) or EQUIP_LAST_RE.search(compact):
        return True
    if SWITCH_MODEL.search(s) and PORT.search(s):
        return True
    return False


def _name_has_switch_equip(name: str) -> bool:
    """True when a path/token is clearly switch/equipment, not a misnamed AP."""
    s = (name or "").strip()
    if not s:
        return False
    compact = re.sub(r"\s+", "", s)
    if _is_switch_name_line(s):
        return True
    # Also veto when closet-switch token appears mid-path after normalize
    if SWITCH_CLOSET_RE.search(compact) or EQUIP_LAST_RE.search(compact):
        return True
    return False


def _is_ap_location_path(name: str) -> bool:
    """True for SITE/FLOOR/CLOSET-Rn/location (confirmed AP naming shape, no APn required)."""
    s = (name or "").strip()
    if not s:
        return False
    # Normalize "G/F" style floors already inside the regex; also try space-stripped.
    if AP_LOCATION_PATH_RE.match(s):
        return True
    compact = re.sub(r"\s+", "", s)
    return bool(AP_LOCATION_PATH_RE.match(compact))


def _ap_location_path_match(name: str):
    s = (name or "").strip()
    m = AP_LOCATION_PATH_RE.match(s)
    if m:
        return m
    return AP_LOCATION_PATH_RE.match(re.sub(r"\s+", "", s))


def _is_bare_interface_text(text: str) -> bool:
    """True when the box is only interface / ETH-trunk / stack / IP lines — no device name."""
    lines = _text_lines(text)
    if not lines:
        return False
    meaningful = 0
    for ln in lines:
        if _is_ip_line(ln):
            continue
        if ETH_TRUNK_RE.search(ln) or STACK_WORD_RE.search(ln):
            continue
        if BARE_IFACE_LINE_RE.match(ln.strip()) or _is_portish_line(ln):
            continue
        # leftover non-noise text → not bare interface
        meaningful += 1
    return meaningful == 0 and any(
        BARE_IFACE_LINE_RE.match(ln.strip()) or _is_portish_line(ln) or ETH_TRUNK_RE.search(ln)
        for ln in lines
    )


def _is_potential_ap_noise(raw: str, name: str) -> bool:
    """Hard vetoes for labels that are never wireless AP name plates."""
    if _is_bare_interface_text(raw):
        return True
    blob = f"{raw or ''}\n{name or ''}"
    if ETH_TRUNK_RE.search(blob):
        return True
    if STACK_WORD_RE.search(blob):
        return True
    m = _ap_location_path_match(name)
    if m and CR_DR_SITE_RE.match(m.group("site") or ""):
        return True
    # CR/DR as a path segment (not substring of Corridor etc.)
    norm = (name or "").replace("\\", "/")
    if CR_DR_SEGMENT_RE.search(norm):
        return True
    return False


def _is_portish_line(line: str) -> bool:
    s = (line or "").strip()
    if not s:
        return False
    if PORT.search(s):
        return True
    host, port, _bracket, _missing = _port_on_text(s)
    return bool(port)


def _extract_potential_ap_name(text: str) -> str:
    """Pick SITE/FLOOR/CLOSET-Rn/location line missing an APn token."""
    lines = _text_lines(text)
    if not lines:
        return ""
    candidates = []
    for ln in lines:
        if _is_ip_line(ln) or _is_portish_line(ln) or _is_switch_name_line(ln):
            continue
        if ETH_TRUNK_RE.search(ln) or STACK_WORD_RE.search(ln):
            continue
        if AP_TOKEN_IN_TEXT.search(ln) or AP_NAME.match(display_name(ln)):
            return ""  # confirmed-AP territory
        if MODEL.search(ln) or NOTE.search(ln):
            continue
        name = display_name(ln)
        if not name or len(name) < 8:
            continue
        # Straight rule: must already look like AP location path
        if not _is_ap_location_path(name):
            continue
        score = (0 if "/" in name else 1, -len(name))
        candidates.append((score, name))
    if not candidates:
        whole = display_name(join_ap_spaces(text))
        if (
            whole
            and not AP_TOKEN_IN_TEXT.search(whole)
            and not PORT.search(whole)
            and not _is_switch_name_line(whole)
            and _is_ap_location_path(whole)
            and not IP_ADDR_RE.search(whole)
            and not ETH_TRUNK_RE.search(whole)
            and not STACK_WORD_RE.search(whole)
        ):
            return whole
        return ""
    candidates.sort(key=lambda item: item[0])
    return candidates[0][1]


def _nearby_ip(center, shapes: list[dict], limit: float = 1.35) -> bool:
    if not center:
        return False
    cx, cy = center
    for shape in shapes:
        text = shape.get("text") or ""
        if not text or not shape.get("center"):
            continue
        if not IP_ADDR_RE.search(text):
            continue
        # Prefer short IP-only callouts under the device
        if _distance((cx, cy), shape["center"]) <= limit:
            return True
    return False


def _icon_near_point(
    point,
    shapes: list[dict],
    claimed_ids: set[str],
    limit_dx: float = 1.20,
    limit_dy: float = 1.60,
    learned_sizes: set[tuple[float, float]] | None = None,
):
    if not point:
        return None
    px, py = point
    best = None
    for shape in shapes:
        sid = str(shape.get("id") or "")
        if sid and sid in claimed_ids:
            continue
        if not _is_device_symbol(shape):
            continue
        dx = abs(shape["center"][0] - px)
        dy = abs(shape["center"][1] - py)
        if dx > limit_dx or dy > limit_dy:
            continue
        learned = _matches_learned_symbol(shape, learned_sizes or set())
        rank = (
            0 if learned else 1,
            0 if (shape.get("type") or "").casefold() == "foreign" else 1,
            -_icon_name_hint_score(shape),
            dy,
            dx,
        )
        if best is None or rank < best[0]:
            best = (rank, shape)
    return best[1] if best else None


def _in_same_dotted_box(a: dict, b: dict, boxes: list[dict]) -> bool:
    if a.get("x") is None or b.get("x") is None:
        return False
    for box in boxes:
        if _point_in_box(a["x"], a["y"], box) and _point_in_box(b["x"], b["y"], box):
            return True
    return False


def _collect_dotted_boxes(shapes: list[dict]) -> list[dict]:
    boxes = []
    for shape in shapes:
        if shape.get("dotted_box") and shape.get("center") is not None:
            boxes.append(
                {
                    "left": shape.get("left"),
                    "bottom": shape.get("bottom"),
                    "w": shape.get("w") or 0,
                    "h": shape.get("h") or 0,
                    "center": shape["center"],
                }
            )
    boxes.extend(_build_four_line_frames(shapes))
    return boxes


def _claim_icons_for_confirmed_aps(aps: list[dict], shapes: list[dict]) -> set[str]:
    claimed: set[str] = set()
    for ap in aps:
        if ap.get("x") is None:
            continue
        icon = _icon_near_point((ap["x"], ap["y"]), shapes, claimed)
        if icon is not None:
            claimed.add(str(icon.get("id") or ""))
            ap["_icon_id"] = str(icon.get("id") or "")
    return claimed


def detect_potential_aps(page_rows: list[dict], shapes: list[dict]) -> list[dict]:
    """Promote Visio-only suspect AP name plates (missing APn) for human review.

    Straight rule: SITE/FLOOR/CLOSET-Rn/location + stack evidence; hard-veto ETH-trunk /
    stack / CR|DR / bare iface / APCSW. High = IP+port; Low = weaker keepers.
    """
    confirmed = [r for r in page_rows if r.get("kind") == "ap" and r.get("x") is not None]
    claimed_icons = _claim_icons_for_confirmed_aps(confirmed, shapes)
    learned_sizes = _learn_ap_symbol_sizes(confirmed, shapes)
    boxes = _collect_dotted_boxes(shapes)
    port_labels = [
        r for r in page_rows
        if r.get("kind") in {"switch-port", "switch-link", "interface"} and r.get("x") is not None
    ]
    created: list[dict] = []

    for row in page_rows:
        # Name-only plates are usually kind=other. Combined switch+port+name(+IP)
        # boxes are often kind=switch-port — still allow extracting the name line.
        if row.get("kind") not in {"other", "switch-port", "switch-link"}:
            continue
        if row.get("x") is None:
            continue
        raw = row.get("text") or ""
        if not raw.strip():
            continue
        # Skip large roster / title blocks
        if (row.get("w") or 0) > LIST_WIDTH or (row.get("h") or 0) > 3.5:
            continue
        if is_list_shape(join_ap_spaces(raw), row.get("w") or 0, row.get("h") or 0):
            continue
        if _is_bare_interface_text(raw):
            continue

        name = _extract_potential_ap_name(raw)
        if not name:
            continue
        # Straight path gate (site / floor / closet-rack / location)
        if not _is_ap_location_path(name):
            continue
        if not _potential_rest_ok(name):
            continue
        # Extra vetoes on the chosen name (incl. APCSW1 / UPS / PDU / ETH-trunk / CR|DR)
        if AP_TOKEN_IN_TEXT.search(name) or PORT.search(name) or _name_has_switch_equip(name):
            continue
        if _is_bogus_ap_name(name):
            continue
        if _is_potential_ap_noise(raw, name):
            continue
        if GENERIC.match(normalize_name(name)):
            continue
        # Pure port/switch labels (no separate device-name line) stay ports
        if row.get("kind") in {"switch-port", "switch-link"}:
            if display_name(raw) == name or normalize_name(raw) == normalize_name(name):
                continue

        reasons: list[str] = ["missing APn token", "site/floor/closet-rack path"]
        score = 8  # path-structure bonus for meeting the straight naming rule

        embedded_port = bool(row.get("port")) or bool(_port_on_text(raw)[1])

        icon = _icon_near_point(
            (row["x"], row["y"]), shapes, claimed_icons, learned_sizes=learned_sizes
        )
        if icon is not None:
            score += 40
            reasons.append("near AP-like device symbol")
            if _matches_learned_symbol(icon, learned_sizes):
                score += 12
                reasons.append("symbol size matches confirmed AP on page")
            if (icon.get("type") or "").casefold() == "foreign":
                score += 8
                reasons.append("foreign/image icon")
            if _icon_name_hint_score(icon) > 0:
                score += 6
                reasons.append("icon name hint")
        else:
            score -= 8

        has_ip = bool(IP_ADDR_RE.search(raw)) or _nearby_ip((row["x"], row["y"]), shapes)
        if has_ip:
            score += 18
            reasons.append("nearby/self IP")

        in_box = False
        for box in boxes:
            if _point_in_box(row["x"], row["y"], box):
                in_box = True
                break
        if in_box:
            score += 12
            reasons.append("inside dashed/grouped box")

        # Free port label in same column / box (stack with interface above)
        near_port = embedded_port
        if embedded_port:
            reasons.append("embedded port on same label")
            score += 10
        for lab in port_labels:
            if lab is row or lab.get("kind") == "interface":
                continue  # already taken by a confirmed AP
            if abs((lab["x"] or 0) - row["x"]) <= 0.70 and 0.05 <= abs((lab["y"] or 0) - row["y"]) <= 1.8:
                near_port = True
                break
            if in_box and _in_same_dotted_box(row, lab, boxes):
                near_port = True
                break
        if near_port and not embedded_port:
            score += 14
            reasons.append("near unused port label")

        if has_ip and near_port:
            score += 16
            reasons.append("AP stack: IP + port")

        # Sibling bonus only (not required): confirmed AP on same page with similar path prefix
        name_key = normalize_name(name)
        prefix = re.split(r"(?i)AP\d", name_key)[0].rstrip("/-_")
        sibling = False
        if len(prefix) >= 6:
            for ap in confirmed:
                other = normalize_name(ap.get("ap_name") or "")
                if other.startswith(prefix[: min(12, len(prefix))]) or prefix[:8] in other:
                    score += 8
                    sibling = True
                    reasons.append("sibling confirmed AP path")
                    if abs((ap.get("y") or 0) - row["y"]) <= 0.25:
                        score += 8
                        reasons.append("same-row sibling AP layout")
                    break

        # Debug High gate: path + IP + port + (icon OR sibling).
        # Weaker keepers → Low only (never High).
        high_ok = bool(has_ip and near_port and (icon is not None or sibling))
        low_ok = bool(
            (has_ip and near_port)
            or (icon is not None and has_ip and sibling)
            or (has_ip and in_box and sibling)
        )
        if high_ok:
            tier = "high"
            need = 40
        elif low_ok:
            tier = "low"
            need = 45
        else:
            continue
        if score < need:
            continue

        # If this row was a port label with an embedded device name, keep port fields
        host_e, port_e, bracket_e, missing_e = _port_on_text(raw)
        row["kind"] = "potential-ap"
        row["ap_name"] = name
        row["potential_tier"] = tier
        if port_e and not row.get("port"):
            row["switch_name"] = host_e or row.get("switch_name") or ""
            row["port"] = port_e
            row["bracket"] = bracket_e or row.get("bracket") or ""
            row["missing_space"] = missing_e
            row["model_only"] = _is_switch_model(row["switch_name"])
        if row.get("port"):
            row["has_interface"] = "yes"
            row["pair_method"] = row.get("pair_method") or "potential_embedded"
            row["pair_confidence"] = row.get("pair_confidence") or "medium"
            row["pair_score"] = row.get("pair_score") if row.get("pair_score") != "" else 50
        else:
            row["has_interface"] = "no"
            row["pair_method"] = ""
            row["pair_confidence"] = ""
            row["pair_score"] = ""
        tier_note = (
            "VERIFY potential AP High (human review)"
            if tier == "high"
            else "VERIFY potential AP Low (weaker evidence)"
        )
        row["follow_up"] = _merge_follow_up_bits(
            row.get("follow_up") or "",
            tier_note,
            f"tier={tier}",
            "; ".join(reasons),
            f"score={score}",
        )
        row["potential_score"] = score
        row["potential_reasons"] = "; ".join(reasons)
        if icon is not None:
            claimed_icons.add(str(icon.get("id") or ""))
            row["_icon_id"] = str(icon.get("id") or "")
        created.append(row)
    return created


def _merge_follow_up_bits(*parts: str) -> str:
    seen: list[str] = []
    for part in parts:
        for bit in re.split(r"\s*;\s*", part or ""):
            bit = bit.strip()
            if bit and bit not in seen:
                seen.append(bit)
    return "; ".join(seen)


def _label_format_bonus(label: dict) -> int:
    """Higher when the port label looks like a real AP interface.

    real hostname+port (note) > hostname+port > port only >
    switch-model+port (low) > weak/other
    """
    host = (label.get("switch_name") or "").strip()
    port = (label.get("port") or "").strip()
    bracket = (label.get("bracket") or "").strip()
    if not port:
        return 0
    model_only = bool(label.get("model_only")) or _is_switch_model(host)
    if host and not model_only and bracket:
        return 30
    if host and not model_only:
        return 20
    if bracket and not model_only:
        return 12
    if host and model_only and bracket:
        return 8
    if host and model_only:
        return 5
    if bracket:
        return 10
    return 8


def _score_to_confidence(score: int) -> str:
    if score >= 98:
        return "exact"
    if score >= 90:
        return "very_high"
    if score >= 80:
        return "high"
    if score >= 65:
        return "medium_high"
    if score >= 45:
        return "medium"
    if score >= 30:
        return "low"
    return "very_low"


def _y_overlap_span(y0: float, y1: float, bottom: float, top: float) -> float:
    return max(0.0, min(y1, top) - max(y0, bottom))


def _build_four_line_frames(shapes: list[dict]) -> list[dict]:
    """Rebuild dashed boxes drawn as four separate 1D lines (not a rectangle shape)."""
    segs: list[dict] = []
    for shape in shapes:
        begin, end = shape.get("begin"), shape.get("end")
        if not begin or not end:
            continue
        length = _distance(begin, end)
        if length < 0.40 or length > 12.0:
            continue
        lp = shape.get("line_pattern")
        dashed = lp is not None and lp not in (0, 1)
        # Prefer dashed; allow unknown pattern (common on some exports).
        if lp is not None and not dashed:
            continue
        dx = end[0] - begin[0]
        dy = end[1] - begin[1]
        if abs(dy) <= abs(dx) * 0.35:
            orient = "H"
        elif abs(dx) <= abs(dy) * 0.35:
            orient = "V"
        else:
            continue
        segs.append(
            {
                "orient": orient,
                "length": length,
                "dashed": dashed or lp is None,
                "x0": min(begin[0], end[0]),
                "x1": max(begin[0], end[0]),
                "y0": min(begin[1], end[1]),
                "y1": max(begin[1], end[1]),
                "mx": (begin[0] + end[0]) / 2.0,
                "my": (begin[1] + end[1]) / 2.0,
            }
        )
    hs = [s for s in segs if s["orient"] == "H"]
    vs = [s for s in segs if s["orient"] == "V"]
    raw: list[dict] = []
    for i, h1 in enumerate(hs):
        for h2 in hs[i + 1 :]:
            if abs(h1["my"] - h2["my"]) < 0.30:
                continue
            overlap_x = min(h1["x1"], h2["x1"]) - max(h1["x0"], h2["x0"])
            if overlap_x < 0.35:
                continue
            left = min(h1["x0"], h2["x0"])
            right = max(h1["x1"], h2["x1"])
            bottom = min(h1["my"], h2["my"])
            top = max(h1["my"], h2["my"])
            width = right - left
            height = top - bottom
            if width < 0.55 or height < 0.35 or width > 10.5 or height > 10.5:
                continue
            left_vs = []
            right_vs = []
            for v in vs:
                y_ov = _y_overlap_span(v["y0"], v["y1"], bottom, top)
                if y_ov < min(height, v["length"]) * 0.35:
                    continue
                if abs(v["mx"] - left) <= 0.28:
                    left_vs.append((abs(v["mx"] - left), v))
                if abs(v["mx"] - right) <= 0.28:
                    right_vs.append((abs(v["mx"] - right), v))
            if not left_vs or not right_vs:
                continue
            left_vs.sort(key=lambda item: item[0])
            right_vs.sort(key=lambda item: item[0])
            lv, rv = left_vs[0][1], right_vs[0][1]
            dashed_n = sum(1 for s in (h1, h2, lv, rv) if s.get("dashed"))
            if dashed_n < 2:
                continue
            raw.append(
                {
                    "left": left,
                    "bottom": bottom,
                    "w": width,
                    "h": height,
                    "center": ((left + right) / 2.0, (bottom + top) / 2.0),
                    "four_line_frame": True,
                    "dotted_box": False,
                }
            )
    # Drop near-duplicate frames
    frames: list[dict] = []
    for box in sorted(raw, key=lambda b: (b["w"] * b["h"])):
        dup = False
        for kept in frames:
            if _distance(box["center"], kept["center"]) < 0.25 and abs(box["w"] - kept["w"]) < 0.35:
                dup = True
                break
        if not dup:
            frames.append(box)
    return frames


def _collect_connector_segments(shapes: list[dict]) -> list[dict]:
    """1D lines/arrows used as AP↔port relationship indicators."""
    segments = []
    for shape in shapes:
        begin, end = shape.get("begin"), shape.get("end")
        if not begin or not end:
            continue
        length = _distance(begin, end)
        if length < 0.06 or length > 8.0:
            continue
        # Skip fat boxes mistaken as lines
        if (shape.get("w") or 0) > 0.35 and (shape.get("h") or 0) > 0.35 and length < 0.5:
            continue
        begin_arrow = bool(shape.get("begin_arrow"))
        end_arrow = bool(shape.get("end_arrow"))
        has_arrow = begin_arrow or end_arrow or bool(shape.get("arrow"))
        segments.append(
            {
                "begin": begin,
                "end": end,
                "length": length,
                "has_arrow": has_arrow,
                "begin_arrow": begin_arrow,
                "end_arrow": end_arrow,
                "shape_id": shape.get("id"),
            }
        )
    return segments


def _follow_connector_chain(
    start: dict,
    near_is_begin: bool,
    segments: list[dict],
    join_tol: float = 0.20,
    max_hops: int = 8,
) -> tuple:
    """Walk elbow chains (e.g. 90° = 2 lines) from the AP-near end to the far tip."""
    used = {id(start)}
    tip = start["end"] if near_is_begin else start["begin"]
    has_arrow = bool(start["has_arrow"])
    hops = 1
    for _ in range(max_hops - 1):
        best = None
        for seg in segments:
            if id(seg) in used:
                continue
            d_begin = _distance(tip, seg["begin"])
            d_end = _distance(tip, seg["end"])
            if d_begin <= join_tol and (best is None or d_begin < best[0]):
                best = (d_begin, seg, seg["end"])
            if d_end <= join_tol and (best is None or d_end < best[0]):
                best = (d_end, seg, seg["begin"])
        if best is None:
            break
        _, seg, next_tip = best
        used.add(id(seg))
        has_arrow = has_arrow or bool(seg["has_arrow"])
        tip = next_tip
        hops += 1
    return tip, has_arrow, hops


def _nearest_label_at(
    point,
    labels: list[dict],
    used_labels: set[int],
    limit: float,
) -> tuple[dict | None, float]:
    ranked = []
    for label in labels:
        if id(label) in used_labels or label.get("x") is None:
            continue
        gap = min(
            _distance(point, (label["x"], label["y"])),
            _outside(point, (label["x"], label["y"]), abs(label.get("w") or 0), abs(label.get("h") or 0)),
        )
        if gap <= limit:
            ranked.append((gap, -_label_format_bonus(label), label))
    ranked.sort(key=lambda item: (item[0], item[1]))
    if not ranked:
        return None, 0.0
    if len(ranked) > 1 and ranked[1][0] - ranked[0][0] < 0.10 and ranked[0][1] == ranked[1][1]:
        return None, ranked[0][0]  # ambiguous
    return ranked[0][2], ranked[0][0]


def _point_to_segment(point, a, b) -> float:
    """Distance from point to line segment ab (for port text drawn on a connector)."""
    ax, ay = a
    bx, by = b
    px, py = point
    dx, dy = bx - ax, by - ay
    length2 = dx * dx + dy * dy
    if length2 <= 1e-12:
        return _distance(point, a)
    t = max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy) / length2))
    return _distance(point, (ax + t * dx, ay + t * dy))


def _nearest_label_on_segment(
    begin,
    end,
    labels: list[dict],
    used_labels: set[int],
    pad: float,
) -> tuple[dict | None, float]:
    ranked = []
    for label in labels:
        if id(label) in used_labels or label.get("x") is None:
            continue
        gap = _point_to_segment((label["x"], label["y"]), begin, end)
        if gap <= pad:
            ranked.append((gap, -_label_format_bonus(label), label))
    ranked.sort(key=lambda item: (item[0], item[1]))
    if not ranked:
        return None, 0.0
    if len(ranked) > 1 and ranked[1][0] - ranked[0][0] < 0.08 and ranked[0][1] == ranked[1][1]:
        return None, ranked[0][0]
    return ranked[0][2], ranked[0][0]


def _port_on_text(text: str) -> tuple[str, str, str, bool]:
    """Switch hostname/model, port, bracket, and missing-space flag."""
    fixed, missing = _unglue_port_text(text or "")
    label = clean(fixed)
    ports = list(PORT.finditer(label))
    if not ports:
        return "", "", "", False
    first = ports[0]
    host = _switch_host(label[: first.start()])
    if not host:
        host = _switch_model_host(label[: first.start()])
    return host, _port_text(first), _bracket(first), missing


LOOSE_PORT_CHUNK = re.compile(
    r"(?i)(?:"
    r"MultiGE|TenGigabitEthernet|GigabitEthernet|FastEthernet|"
    r"100GE|40GE|25GE|10GE|XGE|GE|Gi|Te|Ten|Fi|Fa|MU|TW|TWE"
    r")[\s]*[\d/]+(?:[\s/]*[\d/]+)*"
)


def _loose_extract_switch_port_fields(text: str) -> tuple[str, str, str]:
    """Raw switch + port (+ bracket) as drawn — keep typos for 01 / 05_1."""
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return "", "", ""
    host, port, bracket, _ = _port_on_text(raw)
    if port:
        if host:
            return host, port, bracket or ""
        idx = raw.upper().find(re.sub(r"\s+", "", port).upper()[:6])
        if idx < 0:
            idx = raw.upper().find(port.strip().split()[0].upper())
        switch_raw = re.sub(
            r"\s+", " ", (raw[:idx] if idx > 0 else raw).replace("\n", " ")
        ).strip()
        return switch_raw, port, bracket or ""
    match = LOOSE_PORT_CHUNK.search(raw)
    if not match:
        return "", "", ""
    port_raw = match.group(0).strip()
    before = raw[: match.start()]
    switch_raw = re.sub(r"\s+", " ", before.replace("\n", " ")).strip()
    bracket = ""
    after = raw[match.end() :]
    paren = re.search(r"\(([^)]{0,48})\)", after)
    if paren:
        bracket = paren.group(1).strip()
    return switch_raw, port_raw, bracket


def _path_closet_tokens(ap_name: str) -> set[str]:
    tokens: set[str] = set()
    raw = ap_name or ""
    for match in re.finditer(r"(?i)(?:C\d+|DC|SR|TE|GF|BF|RF|UM)-R\d+", raw):
        tok = match.group(0).upper()
        tokens.add(tok)
        tokens.add(tok.replace("-", ""))
        tokens.add(tok.replace("-", "_"))
    for match in re.finditer(r"(?i)/R\d+(?:/|$)", raw):
        tok = match.group(0).strip("/").upper()
        tokens.add(tok)
        tokens.add(tok.replace("-", ""))
    for part in re.split(r"[/_-]+", raw):
        if re.fullmatch(r"(?i)(?:\d{1,2}F|GF|BF|RF|DC)", part):
            tokens.add(part.upper())
    return tokens


def _harvest_loose_switch_port(rows: list[dict], shapes: list[dict]) -> None:
    """Fill switch_name/port on unpaired APs from nearby/box switch wording (unstrict)."""
    boxes = _collect_dotted_boxes(shapes)
    aps = [
        row
        for row in rows
        if row.get("kind") == "ap" and row.get("x") is not None and not clean(row.get("port") or "")
    ]
    if not aps:
        return

    candidates: list[tuple[dict, str, str, str]] = []
    for row in rows:
        if row.get("x") is None:
            continue
        sw, port, br = _loose_extract_switch_port_fields(row.get("text") or "")
        if not port:
            continue
        candidates.append((row, sw, port, br))

    seen_shape: set[str] = {str(r.get("shape_id") or "") for r, *_ in candidates if r.get("shape_id")}
    for shape in shapes:
        sid = str(shape.get("id") or "")
        if not sid or sid in seen_shape:
            continue
        center = shape.get("center")
        if not center:
            continue
        text = shape.get("text") or ""
        sw, port, br = _loose_extract_switch_port_fields(text)
        if not port:
            continue
        pseudo = {
            "x": center[0],
            "y": center[1],
            "text": text,
            "shape_id": sid,
            "kind": "other",
        }
        candidates.append((pseudo, sw, port, br))
        seen_shape.add(sid)

    if not candidates:
        return

    used_sources: set[int] = set()
    used_port_keys: set[str] = set()

    def _box_aps_in(box: dict) -> list[dict]:
        return [
            a
            for a in aps
            if a.get("x") is not None
            and a.get("y") is not None
            and _point_in_box(a["x"], a["y"], box)
            and not clean(a.get("port") or "")
        ]

    def _box_cands_in(box: dict) -> list[tuple[dict, str, str, str]]:
        out: list[tuple[dict, str, str, str]] = []
        for src, sw, port, br in candidates:
            if src.get("x") is None or src.get("y") is None:
                continue
            if _point_in_box(src["x"], src["y"], box):
                out.append((src, sw, port, br))
        return out

    _STRONG_METHOD = re.compile(
        r"(?i)same_label|1x1|dotted_box_match|dotted_box_column|connector_arrow"
    )

    for ap in aps:
        if clean(ap.get("port") or ""):
            continue
        if _STRONG_METHOD.search(clean(ap.get("pair_method") or "")):
            continue
        ap_tokens = _path_closet_tokens(ap.get("ap_name") or ap.get("text") or "")
        best: tuple[dict, str, str, str] | None = None
        best_key: tuple | None = None
        ax, ay = ap.get("x"), ap.get("y")
        for src, sw, port, br in candidates:
            if id(src) in used_sources:
                continue
            port_key = f"{sw}|{port}".upper()
            if port_key in used_port_keys:
                continue
            sx, sy = src.get("x"), src.get("y")
            if sx is None or sy is None or ax is None or ay is None:
                continue
            blob = f"{src.get('text') or ''} {sw}".upper()
            blob_compact = re.sub(r"[\s_\-/]+", "", blob)
            closet_hit = (
                0
                if ap_tokens and any(tok.replace("-", "") in blob_compact for tok in ap_tokens)
                else 1
            )
            in_box = any(
                _point_in_box(ax, ay, box) and _point_in_box(sx, sy, box) for box in boxes
            )
            if in_box:
                for box in boxes:
                    if not (
                        _point_in_box(ax, ay, box) and _point_in_box(sx, sy, box)
                    ):
                        continue
                    n_ap = len(_box_aps_in(box))
                    n_cand = len(_box_cands_in(box))
                    if n_ap > 1 and closet_hit != 0:
                        continue
                    if n_ap > 1 and n_cand > 1 and closet_hit != 0:
                        continue
            else:
                if closet_hit != 0:
                    continue
                dist_preview = _distance((ax, ay), (sx, sy))
                if dist_preview > 2.65:
                    continue
            dist = _distance((ax, ay), (sx, sy))
            rank = (closet_hit, 0 if in_box else 1, dist)
            if best_key is None or rank < best_key:
                best_key = rank
                best = (src, sw, port, br)
        if not best:
            continue
        src, sw, port, br = best
        used_sources.add(id(src))
        used_port_keys.add(f"{sw}|{port}".upper())
        ap["switch_name"] = sw or ap.get("switch_name") or ""
        ap["port"] = port
        ap["bracket"] = br or ap.get("bracket") or ""
        ap["pair_method"] = "loose_harvest"
        ap["pair_confidence"] = "loose"
        ap["pair_score"] = 52
        ap["has_interface"] = "yes"
        ap["port_linkage_tier"] = "loose_drawn"
        ap["follow_up"] = _merge_follow_up_bits(
            ap.get("follow_up") or "", "loose_switch_port (format kept for 01/05_1)"
        )
        if src in rows:
            src["switch_name"] = sw or src.get("switch_name") or ""
            src["port"] = port
            src["bracket"] = br or src.get("bracket") or ""
            src["ap_name"] = ap.get("ap_name") or src.get("ap_name") or ""
            src["kind"] = "interface"
            src["pair_method"] = "loose_harvest"
            src["pair_confidence"] = "loose"
            src["pair_score"] = 52
            src["has_interface"] = "yes"
            src["follow_up"] = ap["follow_up"]

    _pair_model_switch_ports_by_column(aps, candidates, used_sources, used_port_keys, rows)


def _pair_model_switch_ports_by_column(
    aps: list[dict],
    candidates: list[tuple[dict, str, str, str]],
    used_sources: set[int],
    used_port_keys: set[str],
    rows: list[dict],
) -> None:
    """YLON / SSP racks: C9300 TEN1/0/n (or similar) lines aligned in X with AP columns."""
    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in aps:
        if clean(ap.get("port") or ""):
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    for page_key, page_aps in by_page.items():
        src, page = page_key
        ports: list[tuple[dict, str, str, str]] = []
        for cand, sw, port, br in candidates:
            if id(cand) in used_sources:
                continue
            if str(cand.get("page") or "") != page:
                continue
            if src and str(cand.get("source_file") or "") != src:
                continue
            port_key = f"{sw}|{port}".upper()
            if port_key in used_port_keys:
                continue
            if not (_is_switch_model(sw) or re.search(r"(?i)C\d{4}", sw or "")):
                continue
            ports.append((cand, sw, port, br))
        free_aps = [
            ap for ap in page_aps if ap.get("x") is not None and not clean(ap.get("port") or "")
        ]
        if not free_aps or not ports:
            continue
        ten_ports = [p for p in ports if re.search(r"(?i)TEN\d", p[2] or "")]
        if len(free_aps) == len(ten_ports) and ten_ports:
            ports = ten_ports
        if len(free_aps) != len(ports):
            continue
        free_aps.sort(key=lambda a: float(a["x"]))
        ports.sort(
            key=lambda item: (
                float(item[0].get("x") or 0),
                -float(item[0].get("y") or 0),
            )
        )
        ok = True
        pairs: list[tuple[dict, tuple[dict, str, str, str], float]] = []
        for ap, port_row in zip(free_aps, ports):
            cand, sw, port, br = port_row
            dx = abs(float(ap["x"]) - float(cand.get("x") or 0))
            dy = abs(float(ap["y"]) - float(cand.get("y") or 0))
            if dx > 2.25 or dy > 3.5:
                ok = False
                break
            pairs.append((ap, port_row, dx + dy))
        if not ok:
            continue
        for ap, (cand, sw, port, br), _dist in pairs:
            used_sources.add(id(cand))
            used_port_keys.add(f"{sw}|{port}".upper())
            ap["switch_name"] = sw or ap.get("switch_name") or ""
            ap["port"] = port
            ap["bracket"] = br or ap.get("bracket") or ""
            ap["pair_method"] = "loose_harvest"
            ap["pair_confidence"] = "loose"
            ap["pair_score"] = 54
            ap["has_interface"] = "yes"
            ap["port_linkage_tier"] = "loose_drawn"
            ap["follow_up"] = _merge_follow_up_bits(
                ap.get("follow_up") or "",
                "loose_model_port_column",
            )
            if cand in rows:
                cand["switch_name"] = sw
                cand["port"] = port
                cand["bracket"] = br
                cand["ap_name"] = ap.get("ap_name") or ""
                cand["kind"] = "interface"
                cand["pair_method"] = "loose_harvest"
                cand["pair_confidence"] = "loose"
                cand["pair_score"] = 54
                cand["has_interface"] = "yes"
                cand["follow_up"] = ap["follow_up"]


def _path_tokens(text: str) -> set[str]:
    """Closet, rack, and floor words used to match a port line to an access-point name."""
    raw = normalize_name(text or "")
    if not raw:
        return set()
    parts = [part for part in re.split(r"[/_-]+", raw) if part]
    keep = set()
    for part in parts:
        if re.fullmatch(r"AP\d{0,3}[A-Z0-9]*", part):
            continue
        if re.fullmatch(r"(?:ST|SW)\d+[A-Z0-9]*", part):
            continue
        if re.fullmatch(r"(?:GE|GI|TE|MU|TW|TWE|FA|FI|XGE)\d*(?:/\d+){0,3}", part):
            continue
        if len(part) < 2:
            continue
        keep.add(part)
    return keep


def _affinity(ap: dict, label: dict) -> int:
    """Shared path words between the access-point name and the port label."""
    left = _path_tokens(ap.get("ap_name") or ap.get("text") or "")
    right = _path_tokens(" ".join(part for part in (label.get("switch_name"), label.get("text"), label.get("bracket")) if part))
    return len(left & right)


def _row_match(ap: dict, label: dict) -> bool:
    dx = abs(label["x"] - ap["x"])
    dy = abs(label["y"] - ap["y"])
    return 0.30 <= dx <= 1.90 and dy <= 0.60


def _column_match(ap: dict, label: dict) -> bool:
    dx = abs(label["x"] - ap["x"])
    dy = label["y"] - ap["y"]
    return dx <= 0.75 and 0.10 <= dy <= 1.60




def _point_in_box(x: float, y: float, box: dict, pad: float = 0.04) -> bool:
    left = box.get("left")
    bottom = box.get("bottom")
    width = box.get("w") or 0.0
    height = box.get("h") or 0.0
    if left is None or bottom is None:
        cx, cy = box["center"]
        left, bottom = cx - width / 2.0, cy - height / 2.0
    return (left - pad) <= x <= (left + width + pad) and (bottom - pad) <= y <= (bottom + height + pad)


def _members_in_box(box: dict, aps: list[dict], labels: list[dict]) -> tuple[list[dict], list[dict]]:
    box_aps = [ap for ap in aps if ap.get("x") is not None and _point_in_box(ap["x"], ap["y"], box)]
    box_labels = [
        lb for lb in labels
        if lb.get("x") is not None and _point_in_box(lb["x"], lb["y"], box)
    ]
    return box_aps, box_labels


def _ap_in_enclosure(ap: dict, boxes: list[dict]) -> bool:
    x, y = ap.get("x"), ap.get("y")
    if x is None or y is None:
        return False
    return any(_point_in_box(x, y, box) for box in boxes)


def _share_enclosure(a: dict, b: dict, boxes: list[dict]) -> bool:
    ax, ay = a.get("x"), a.get("y")
    bx, by = b.get("x"), b.get("y")
    if ax is None or ay is None or bx is None or by is None:
        return False
    for box in boxes:
        if _point_in_box(ax, ay, box) and _point_in_box(bx, by, box):
            return True
    return False


def _pair_inbox_unique_leftovers(
    boxes: list[dict],
    aps: list[dict],
    labels: list[dict],
    used_aps: set[int],
    used_labels: set[int],
    _give,
    *,
    unique_margin: float = 0.22,
    max_gap: float = 1.25,
) -> None:
    """Pair when exactly one free AP and one free port uniquely match inside a box."""
    for box in sorted(boxes, key=lambda b: (b.get("w") or 0) * (b.get("h") or 0)):
        prefix = "four_line_frame" if box.get("four_line_frame") else "dotted_box"
        base = 81 if box.get("four_line_frame") else 83
        box_aps, box_labels = _members_in_box(box, aps, labels)
        free_aps = [ap for ap in box_aps if id(ap) not in used_aps]
        free_labels = [lb for lb in box_labels if id(lb) not in used_labels]
        if not free_aps or not free_labels:
            continue
        for ap in list(free_aps):
            if id(ap) in used_aps:
                continue
            anchor = ap.get("_anchor") or (ap["x"], ap["y"])
            ranked: list[tuple[float, int, dict]] = []
            for label in free_labels:
                if id(label) in used_labels:
                    continue
                gap = _distance(anchor, (label["x"], label["y"]))
                if gap > max_gap:
                    continue
                ranked.append((gap, -_label_format_bonus(label), label))
            ranked.sort(key=lambda item: (item[0], item[1]))
            if not ranked:
                continue
            if len(ranked) > 1 and ranked[1][0] - ranked[0][0] < unique_margin:
                continue
            label = ranked[0][2]
            ap_rivals = sorted(
                (
                    (
                        _distance(
                            other.get("_anchor") or (other["x"], other["y"]),
                            (label["x"], label["y"]),
                        ),
                        other,
                    )
                    for other in free_aps
                    if id(other) not in used_aps
                ),
                key=lambda item: item[0],
            )
            if not ap_rivals or ap_rivals[0][1] is not ap:
                continue
            if len(ap_rivals) > 1 and ap_rivals[1][0] - ap_rivals[0][0] < unique_margin:
                continue
            fmt = _label_format_bonus(label)
            score = base + min(6, fmt // 5) - min(8, int(ranked[0][0] * 4))
            _give(ap, label, f"{prefix}_inbox", max(72, min(86, score)))


def _all_enclosure_boxes(shapes: list[dict]) -> list[dict]:
    """Dashed rectangle shapes plus 4-line frames (smallest area first)."""
    dotted = [
        shape
        for shape in shapes
        if shape.get("dotted_box") and shape.get("center") and (shape.get("w") or 0) > 0
    ]
    return sorted(
        list(dotted) + list(_build_four_line_frames(shapes)),
        key=lambda b: (b.get("w") or 0) * (b.get("h") or 0),
    )

def _pair_ports(rows: list[dict], shapes: list[dict], require_heads: bool) -> None:
    """Link AP <-> interface with scored tiers (box → 4-line → arrow/line → nearest).

    A port becomes kind=interface only when the relationship is accepted here.
    """
    MARGIN = 0.12
    aps = [row for row in rows if row["kind"] == "ap" and row.get("x") is not None]
    for ap in aps:
        ap.setdefault("pair_method", "")
        ap.setdefault("pair_confidence", "")
        ap.setdefault("pair_score", "")
        ap.setdefault("has_interface", "no")
        ap["_anchor"] = _image_center(ap, shapes) or (ap["x"], ap["y"])

    labels = []
    for row in rows:
        row.setdefault("pair_method", "")
        row.setdefault("pair_confidence", "")
        row.setdefault("pair_score", "")
        row.setdefault("has_interface", "")
        row.setdefault("missing_space", False)
        row.setdefault("model_only", False)
        if row["kind"] not in {"switch-port", "switch-link", "other", "switch"} or row.get("x") is None:
            continue
        aw = abs(row.get("w") or 0)
        ah = abs(row.get("h") or 0)
        host_probe, port_probe, bracket_probe, missing_probe = _port_on_text(row.get("text") or "")
        if port_probe and not _is_valid_interface_port(
            port_probe, row.get("text") or ""
        ):
            continue
        raw_blob = (row.get("text") or "").replace("\r", "\n").strip()
        if raw_blob and all(
            _is_ip_line(ln.strip())
            for ln in raw_blob.split("\n")
            if ln.strip()
        ):
            continue
        # Soft size filter: keep port text on tall/negative-dimension connector lines.
        if port_probe:
            if aw > 10.0 and ah > 8.0:
                continue
        else:
            if aw > 5.5 or ah > 2.0:
                continue
        if row["kind"] in {"other", "switch"} or not row.get("port"):
            if not port_probe:
                continue
            row["switch_name"] = host_probe or row.get("switch_name") or _switch_host(row.get("text") or "")
            row["port"] = port_probe
            row["bracket"] = bracket_probe or row.get("bracket") or ""
            row["missing_space"] = missing_probe
            row["model_only"] = _is_switch_model(row["switch_name"])
            row["kind"] = "switch-port" if row["switch_name"] else "switch-link"
            if missing_probe:
                row["follow_up"] = "missing space before port"
        else:
            row["model_only"] = bool(row.get("model_only")) or _is_switch_model(row.get("switch_name") or "")
            if missing_probe or row.get("missing_space"):
                row["missing_space"] = True
                row["follow_up"] = row.get("follow_up") or "missing space before port"
        labels.append(row)

    # Fill bare port switch names from a uniquely near chassis label.
    chassis = []
    for shape in shapes:
        if not shape.get("center") or not shape.get("text"):
            continue
        host = _switch_host(shape["text"])
        if host and not _port_on_text(shape["text"])[1]:
            chassis.append((host, shape["center"]))
    for label in labels:
        if label.get("switch_name"):
            continue
        near = []
        for name, center in chassis:
            gap = _distance((label["x"], label["y"]), center)
            if gap <= 1.3:
                near.append((gap, name))
        near.sort()
        if len(near) == 1 or (len(near) > 1 and near[1][0] - near[0][0] >= 0.30):
            label["switch_name"] = near[0][1]
            label["model_only"] = False

    used_aps: set[int] = set()
    used_labels: set[int] = set()

    def _merge_follow_up(*parts: str) -> str:
        seen: list[str] = []
        for part in parts:
            for bit in re.split(r"\s*;\s*", part or ""):
                bit = bit.strip()
                if bit and bit not in seen:
                    seen.append(bit)
        return "; ".join(seen)

    def _give(ap: dict, label: dict, method: str, score: int) -> None:
        port_probe = label.get("port") or _port_on_text(label.get("text") or "")[1]
        if not _is_valid_interface_port(str(port_probe or ""), label.get("text") or ""):
            return
        # Cap score for switch-model-only ports (accepted, but low priority).
        if label.get("model_only") or _is_switch_model(label.get("switch_name") or ""):
            score = min(int(score), 48)
            if "model" not in method:
                method = f"{method}_model"
        score = max(0, min(100, int(score)))
        confidence = _score_to_confidence(score)
        used_aps.add(id(ap))
        used_labels.add(id(label))
        ap["switch_name"] = label.get("switch_name") or ap.get("switch_name") or ""
        ap["port"] = label.get("port") or ""
        ap["bracket"] = label.get("bracket") or ""
        ap["pair_method"] = method
        ap["pair_confidence"] = confidence
        ap["pair_score"] = score
        ap["has_interface"] = "yes"
        notes = [
            ap.get("follow_up") or "",
            label.get("follow_up") or "",
        ]
        if label.get("missing_space"):
            notes.append("missing space before port")
        if label.get("model_only") or _is_switch_model(ap["switch_name"]):
            notes.append("switch model only (not hostname)")
        ap["follow_up"] = _merge_follow_up(*notes)
        label["kind"] = "interface"
        label["ap_name"] = ap.get("ap_name") or ""
        label["switch_name"] = ap["switch_name"]
        label["port"] = ap["port"]
        label["bracket"] = ap.get("bracket") or label.get("bracket") or ""
        label["pair_method"] = method
        label["pair_confidence"] = confidence
        label["pair_score"] = score
        label["has_interface"] = "yes"
        label["follow_up"] = ap["follow_up"]

    def _pair_inside_boxes(boxes: list[dict], method_prefix: str, base_1x1: int, base_col: int, base_match: int, base_order: int) -> None:
        boxes = sorted(boxes, key=lambda b: (b.get("w") or 0) * (b.get("h") or 0))
        for box in boxes:
            box_aps, box_labels = _members_in_box(box, aps, labels)
            free_aps = [ap for ap in box_aps if id(ap) not in used_aps]
            free_labels = [lb for lb in box_labels if id(lb) not in used_labels]
            if len(free_aps) == 1 and len(free_labels) == 1:
                bonus = _label_format_bonus(free_labels[0])
                _give(free_aps[0], free_labels[0], f"{method_prefix}_1x1", base_1x1 + min(5, bonus // 10))

        for box in boxes:
            box_aps, box_labels = _members_in_box(box, aps, labels)
            free_aps = [ap for ap in box_aps if id(ap) not in used_aps]
            free_labels = [lb for lb in box_labels if id(lb) not in used_labels]
            if not free_aps or not free_labels:
                continue
            if len(free_aps) == 1 and len(free_labels) == 1:
                continue
            for ap in list(free_aps):
                if id(ap) in used_aps:
                    continue
                candidates = []
                for label in free_labels:
                    if id(label) in used_labels or not _column_match(ap, label):
                        continue
                    gap = _distance((label["x"], label["y"]), (ap["x"], ap["y"]))
                    candidates.append((gap, label))
                candidates.sort(key=lambda item: item[0])
                if not candidates:
                    continue
                if len(candidates) > 1 and candidates[1][0] - candidates[0][0] < MARGIN:
                    continue
                label = candidates[0][1]
                rivals = []
                for other in free_aps:
                    if id(other) in used_aps:
                        continue
                    if not _column_match(other, label):
                        continue
                    rivals.append((_distance((label["x"], label["y"]), (other["x"], other["y"])), other))
                rivals.sort(key=lambda item: item[0])
                if not rivals or rivals[0][1] is not ap:
                    continue
                if len(rivals) > 1 and rivals[1][0] - rivals[0][0] < MARGIN:
                    continue
                _give(ap, label, f"{method_prefix}_column", base_col + min(4, _label_format_bonus(label) // 10))

            def _box_cost(ap_row: dict, label_row: dict) -> tuple:
                return (
                    -_affinity(ap_row, label_row),
                    _distance((label_row["x"], label_row["y"]), (ap_row["x"], ap_row["y"])),
                )

            progress = True
            while progress:
                progress = False
                free_aps = [ap for ap in box_aps if id(ap) not in used_aps]
                free_labels = [lb for lb in box_labels if id(lb) not in used_labels]
                if not free_aps or not free_labels:
                    break
                for ap in list(free_aps):
                    if id(ap) in used_aps:
                        continue
                    ranked = sorted(
                        ((_box_cost(ap, label), label) for label in free_labels if id(label) not in used_labels),
                        key=lambda item: item[0],
                    )
                    if not ranked:
                        continue
                    if len(ranked) > 1 and ranked[0][0] == ranked[1][0]:
                        continue
                    if len(ranked) > 1:
                        best, second = ranked[0][0], ranked[1][0]
                        if best[0] == second[0] and second[1] - best[1] < MARGIN:
                            continue
                    label = ranked[0][1]
                    rivals = sorted(
                        ((_box_cost(other, label), other) for other in free_aps if id(other) not in used_aps),
                        key=lambda item: item[0],
                    )
                    if not rivals or rivals[0][1] is not ap:
                        continue
                    if len(rivals) > 1 and rivals[0][0] == rivals[1][0]:
                        continue
                    if len(rivals) > 1:
                        best, second = rivals[0][0], rivals[1][0]
                        if best[0] == second[0] and second[1] - best[1] < MARGIN:
                            continue
                    _give(ap, label, f"{method_prefix}_match", base_match + min(4, _label_format_bonus(label) // 10))
                    progress = True

            free_aps = [ap for ap in box_aps if id(ap) not in used_aps]
            free_labels = [lb for lb in box_labels if id(lb) not in used_labels]
            if not free_aps or not free_labels:
                continue
            if USE_BOX_ORDER_PAIRING and len(free_aps) == len(free_labels):
                # Legacy: zip by (-y, x). Can cross links in multi-AP boxes.
                ordered_aps = sorted(free_aps, key=lambda a: (-round(a["y"], 2), a["x"]))
                ordered_labels = sorted(
                    free_labels, key=lambda a: (-round(a["y"], 2), a["x"])
                )
                for ap, label in zip(ordered_aps, ordered_labels):
                    if id(ap) in used_aps or id(label) in used_labels:
                        continue
                    _give(ap, label, f"{method_prefix}_order", base_order)
                continue
            # Default: leave leftovers unpaired. Do not use nearest-in-box —
            # that also invented crossed ownership (false Finished vs DNAC).
            continue

    # ---- Tier 1 (highest): real dotted / dashed rectangle shapes ----
    dotted_boxes = [
        shape for shape in shapes
        if shape.get("dotted_box") and shape.get("center") and (shape.get("w") or 0) > 0
    ]
    _pair_inside_boxes(dotted_boxes, "dotted_box", base_1x1=95, base_col=90, base_match=88, base_order=80)

    # ---- Tier 2: 4-line dashed frames (same family as dotted boxes) ----
    four_line_boxes = _build_four_line_frames(shapes)
    _pair_inside_boxes(four_line_boxes, "four_line_frame", base_1x1=92, base_col=87, base_match=85, base_order=78)

    all_enclosures = list(dotted_boxes) + list(four_line_boxes)
    _pair_inbox_unique_leftovers(
        all_enclosures, aps, labels, used_aps, used_labels, _give
    )

    # APs sharing a multi-AP box must not fall through to nearest_location.
    multi_ap_box_member_ids: set[int] = set()
    for box in all_enclosures:
        members = [
            ap
            for ap in aps
            if ap.get("x") is not None
            and ap.get("y") is not None
            and _point_in_box(ap["x"], ap["y"], box)
        ]
        if len(members) >= 2:
            multi_ap_box_member_ids.update(id(ap) for ap in members)

    # ---- Tier 3: same label already has AP + port (after box/frame pairing) ----
    for ap in aps:
        if id(ap) in used_aps:
            continue
        host, port, bracket, missing = _port_on_text(join_ap_spaces(ap.get("text") or ""))
        if not port:
            continue
        ap["switch_name"] = host or ap.get("switch_name") or ""
        ap["port"] = port
        ap["bracket"] = bracket
        ap["pair_method"] = "same_label"
        ap["pair_score"] = 100
        ap["pair_confidence"] = "exact"
        ap["has_interface"] = "yes"
        if missing:
            ap["missing_space"] = True
            ap["follow_up"] = _merge_follow_up(ap.get("follow_up") or "", "missing space before port")
        used_aps.add(id(ap))

    # ---- Tier 4/5: arrows and plain lines from AP image center (follow elbows) ----
    segments = _collect_connector_segments(shapes)
    connector_candidates: list[tuple] = []
    connector_best: dict[int, tuple] = {}
    for ap in aps:
        if id(ap) in used_aps:
            continue
        # Multi-AP box leftovers must stay unpaired. Connector tips previously
        # re-attached them to DNAC-matching ports and false-Finished SWH/Workshop
        # (092800 correctly left those Needs when box order disagreed).
        if id(ap) in multi_ap_box_member_ids:
            continue
        ap_in_box = _ap_in_enclosure(ap, all_enclosures)
        anchor = ap.get("_anchor") or (ap["x"], ap["y"])
        for seg in segments:
            d_begin = _distance(anchor, seg["begin"])
            d_end = _distance(anchor, seg["end"])
            if d_begin <= d_end:
                near_gap, near_is_begin = d_begin, True
            else:
                near_gap, near_is_begin = d_end, False
            if near_gap > CONNECTOR_ATTACH:
                continue
            tip, has_arrow, hops = _follow_connector_chain(seg, near_is_begin, segments)
            # If require_heads and this path has no arrow, still keep as line tier.
            if require_heads and has_arrow is False:
                pass
            # Tip first; then midpoint / along-segment (port text often sits ON the line).
            label, lab_gap = _nearest_label_at(tip, labels, used_labels, limit=CONNECTOR_TIP_LIMIT)
            if label is None:
                mid = (
                    (seg["begin"][0] + seg["end"][0]) / 2.0,
                    (seg["begin"][1] + seg["end"][1]) / 2.0,
                )
                label, lab_gap = _nearest_label_at(mid, labels, used_labels, limit=CONNECTOR_TIP_LIMIT)
            if label is None:
                label, lab_gap = _nearest_label_on_segment(
                    seg["begin"], seg["end"], labels, used_labels, pad=CONNECTOR_SEG_PAD
                )
            if label is None:
                continue
            if ap_in_box and not _share_enclosure(ap, label, all_enclosures):
                continue
            fmt = _label_format_bonus(label)
            # Arrows outrank plain lines; both sit below box/frame tiers.
            if has_arrow:
                score = 70 + min(12, fmt // 3) - min(8, int(lab_gap * 6)) - min(4, max(0, hops - 1))
                method = "connector_arrow"
            else:
                score = 55 + min(10, fmt // 3) - min(10, int(lab_gap * 7)) - min(4, max(0, hops - 1))
                method = "connector_line"
            score = max(40, min(84, score))
            # Model-only ports stay lower priority than real hostname ports.
            if label.get("model_only") or _is_switch_model(label.get("switch_name") or ""):
                score = min(score, 48)
                rank = (2, near_gap + lab_gap, -fmt, -score)  # after real arrow/line
            else:
                rank = (0 if has_arrow else 1, near_gap + lab_gap, -fmt, -score)
            connector_candidates.append((rank, score, method, ap, label))
            sid = str(seg.get("shape_id") or "")
            prev = connector_best.get(id(ap))
            if prev is None or rank < prev[0]:
                connector_best[id(ap)] = (rank, method, label, sid)

    connector_candidates.sort(key=lambda item: item[0])
    # Index connector claims per port label. Arrow/line attach quality decides
    # ownership — not "which AP hostname is closer to the port text".
    claims_by_label: dict[int, list[tuple]] = {}
    for item in connector_candidates:
        claims_by_label.setdefault(id(item[4]), []).append(item)

    for rank, score, method, ap, label in connector_candidates:
        if id(ap) in used_aps or id(label) in used_labels:
            continue
        rivals = [item for item in claims_by_label.get(id(label), []) if id(item[3]) not in used_aps]
        rivals.sort(key=lambda item: item[0])
        if rivals and rivals[0][3] is not ap:
            # Another free AP has a better connector (arrow preferred) to this port.
            continue
        _give(ap, label, method, score)

    # ---- Tier F: nearest location last resort (very low score, unique only) ----
    nearest_candidates: list[tuple] = []
    for ap in aps:
        if id(ap) in used_aps:
            continue
        # Multi-AP dotted/frame boxes already refused leftover pairing — do not
        # invent a port via global nearest (false Finished on SWH/Workshop).
        if id(ap) in multi_ap_box_member_ids:
            continue
        ap_in_box = _ap_in_enclosure(ap, all_enclosures)
        anchor = ap.get("_anchor") or (ap["x"], ap["y"])
        ranked = []
        for label in labels:
            if id(label) in used_labels:
                continue
            if ap_in_box and not _share_enclosure(ap, label, all_enclosures):
                continue
            gap = _distance(anchor, (label["x"], label["y"]))
            if gap > 1.35:
                continue
            ranked.append((gap, -_label_format_bonus(label), label))
        ranked.sort(key=lambda item: (item[0], item[1]))
        if not ranked:
            continue
        if len(ranked) > 1 and ranked[1][0] - ranked[0][0] < 0.22:
            continue  # ambiguous cluster
        label = ranked[0][2]
        gap = ranked[0][0]
        # Require this AP to be the uniquely nearest AP for that label too
        ap_rivals = sorted(
            (
                (_distance(other.get("_anchor") or (other["x"], other["y"]), (label["x"], label["y"])), other)
                for other in aps
                if id(other) not in used_aps
            ),
            key=lambda item: item[0],
        )
        if not ap_rivals or ap_rivals[0][1] is not ap:
            continue
        if len(ap_rivals) > 1 and ap_rivals[1][0] - ap_rivals[0][0] < 0.22:
            continue
        fmt = _label_format_bonus(label)
        score = 22 + min(8, fmt // 4) - min(10, int(gap * 5))
        score = max(12, min(34, score))
        nearest_candidates.append((gap, -score, ap, label, score))

    nearest_candidates.sort(key=lambda item: (item[0], item[1]))
    for _gap, _ns, ap, label, score in nearest_candidates:
        if id(ap) in used_aps or id(label) in used_labels:
            continue
        _give(ap, label, "nearest_location", score)

    _harvest_loose_switch_port(rows, shapes)
    for ap in aps:
        anchor = ap.get("_anchor") or (ap["x"], ap["y"])
        best_pack = None
        for seg in segments:
            d_begin = _distance(anchor, seg["begin"])
            d_end = _distance(anchor, seg["end"])
            if d_begin <= d_end:
                near_gap, near_is_begin = d_begin, True
            else:
                near_gap, near_is_begin = d_end, False
            if near_gap > CONNECTOR_ATTACH:
                continue
            tip, has_arrow, hops = _follow_connector_chain(seg, near_is_begin, segments)
            label, lab_gap = _nearest_label_at(tip, labels, set(), limit=CONNECTOR_TIP_LIMIT)
            if label is None:
                label, lab_gap = _nearest_label_on_segment(
                    seg["begin"], seg["end"], labels, set(), pad=CONNECTOR_SEG_PAD
                )
            if label is None:
                continue
            if has_arrow:
                method = "connector_arrow"
                rank = (0, near_gap + lab_gap, -_label_format_bonus(label))
            else:
                method = "connector_line"
                rank = (1, near_gap + lab_gap, -_label_format_bonus(label))
            sid = str(seg.get("shape_id") or "")
            pack = (rank, method, label, sid, near_gap)
            if best_pack is None or rank < best_pack[0]:
                best_pack = pack
        if best_pack:
            connector_best[id(ap)] = best_pack
    by_sid: dict[str, tuple[float, int]] = {}
    for ap in aps:
        pack = connector_best.get(id(ap))
        if not pack or len(pack) < 5:
            continue
        sid = str(pack[3] or "")
        gap = float(pack[4])
        prev = by_sid.get(sid)
        if prev is None or gap < prev[0]:
            by_sid[sid] = (gap, id(ap))
    for ap in aps:
        pack = connector_best.get(id(ap))
        if not pack or len(pack) < 5:
            continue
        winner = by_sid.get(str(pack[3] or ""))
        if winner and winner[1] != id(ap):
            connector_best.pop(id(ap), None)
    _stamp_port_connector_evidence(aps, connector_best)

    # Final has_interface flag for every AP on this page
    for ap in aps:
        ap["has_interface"] = "yes" if ap.get("port") else "no"
        if ap["has_interface"] == "no":
            ap["pair_score"] = ap.get("pair_score") or ""
            ap["pair_confidence"] = ap.get("pair_confidence") or ""
            ap["pair_method"] = ap.get("pair_method") or ""
    _assign_single_box_ips(rows, shapes)
    _fill_missing_ap_ips(rows, shapes)
    reconcile_ap_name_ip_port_glue(rows, shapes=shapes)
    _fill_missing_ap_ips(rows, shapes)


def _ap_paths_in_label_text(text: str) -> list[str]:
    """AP location paths embedded in a port / stack text box (not the lone switch line)."""
    seen: set[str] = set()
    out: list[str] = []
    for line in re.split(r"[\r\n]+", text or ""):
        line = display_name(join_ap_spaces(line.strip()))
        if not line or len(line) < 8:
            continue
        if _is_portish_line(line) or _is_ip_line(line):
            continue
        if not ("/" in line and (AP_TOKEN.search(line) or AP_NAME.match(line))):
            continue
        key = normalize_name(line)
        if key and key not in seen:
            seen.add(key)
            out.append(line)
    return out


def _ports_same(a: str, b: str) -> bool:
    return str(a or "").strip().casefold() == str(b or "").strip().casefold()


def _stamp_port_connector_evidence(aps: list[dict], connector_best: dict[int, tuple]) -> None:
    """Record the connector line/arrow that touches each AP, and its shape id.

    A unique arrow may replace a weak nearest/loose port. Box, frame, and
    same-label ports stay as they are; a disagreement is only recorded.
    """
    owner: dict[int, tuple] = {}
    for pack in connector_best.values():
        label = pack[2]
        prev = owner.get(id(label))
        if prev is None or pack[0] < prev[0]:
            owner[id(label)] = pack
    for ap in aps:
        pack = connector_best.get(id(ap))
        if not pack:
            ap["port_connector_id"] = ""
            ap["port_connector_kind"] = ""
            ap["port_connector_port"] = ""
            ap["port_connector_vs_paired"] = "no connector"
            continue
        _rank, method, label, sid = pack[0], pack[1], pack[2], pack[3]
        cport = str(label.get("port") or "")
        kind = "arrow" if method == "connector_arrow" else "line"
        ap["port_connector_id"] = sid
        ap["port_connector_kind"] = kind
        ap["port_connector_port"] = cport
        paired = str(ap.get("port") or "")
        if not cport:
            ap["port_connector_vs_paired"] = "no connector"
            continue
        if not paired:
            ap["port_connector_vs_paired"] = "connector only"
        elif _ports_same(paired, cport):
            ap["port_connector_vs_paired"] = "same"
        else:
            ap["port_connector_vs_paired"] = "different"
        weak = str(ap.get("pair_method") or "") in {"", "nearest_location", "loose_harvest"}
        unique = owner.get(id(label)) is pack
        if (
            weak
            and unique
            and kind == "arrow"
            and cport
            and not _ports_same(paired, cport)
        ):
            ap["switch_name"] = label.get("switch_name") or ap.get("switch_name") or ""
            ap["port"] = cport
            ap["bracket"] = label.get("bracket") or ap.get("bracket") or ""
            ap["pair_method"] = "connector_arrow"
            ap["pair_confidence"] = "high"
            ap["pair_score"] = 78
            ap["has_interface"] = "yes"
            ap["port_connector_vs_paired"] = "same"
            ap["follow_up"] = _merge_follow_up(
                ap.get("follow_up") or "",
                "port taken from connector arrow",
            )
            label["kind"] = "interface"
            label["ap_name"] = ap.get("ap_name") or ""
            label["pair_method"] = "connector_arrow"
            label["port"] = cport


def _is_suspect_ap_image(shape: dict) -> bool:
    """A clickable AP picture, not a dashed frame, a text label, or a wide banner.

    Large empty rectangles sit on the name and were being chosen instead of
    the real picture, so those rows looked like they had no icon. A short wide
    picture is a title bar, not the AP symbol.
    """
    if shape.get("begin") or shape.get("dotted_box") or shape.get("four_line_frame"):
        return False
    if (shape.get("text") or "").strip():
        return False
    if not shape.get("center"):
        return False
    width = abs(shape.get("w") or 0)
    height = abs(shape.get("h") or 0)
    if width < 0.22 or height < 0.22 or width > 1.15 or height > 1.15:
        return False
    ratio = width / height if height else 99.0
    if not 0.45 <= ratio <= 2.45:
        return False
    if (shape.get("type") or "").casefold() == "foreign":
        return True
    return _is_icon(shape)


def _ap_owns_picture(
    ap: dict,
    aps: list[dict],
    pictures: list[dict],
    boxes: list[dict],
) -> bool:
    """Picture inside this AP's dotted box.

    A shared room box does not count a neighbour's picture. The picture must
    be closer to this name than to any other AP name in that box.
    """
    if ap.get("x") is None:
        return False
    ax, ay = float(ap["x"]), float(ap["y"])
    containing = [box for box in boxes if _point_in_box(ax, ay, box)]
    if not containing:
        return any(
            abs(pic["center"][0] - ax) <= 0.90 and -0.35 <= (ay - pic["center"][1]) <= 1.35
            for pic in pictures
        )
    box = min(containing, key=lambda item: abs(item.get("w") or 0) * abs(item.get("h") or 0))
    inside = [
        pic
        for pic in pictures
        if _point_in_box(pic["center"][0], pic["center"][1], box, pad=0.08)
    ]
    if not inside:
        return False
    mates = [
        other
        for other in aps
        if other is not ap
        and other.get("x") is not None
        and _point_in_box(float(other["x"]), float(other["y"]), box)
    ]
    if not mates:
        return True
    for pic in inside:
        ix, iy = pic["center"]
        own = (ix - ax) ** 2 + (iy - ay) ** 2
        if all(
            (ix - float(other["x"])) ** 2 + (iy - float(other["y"])) ** 2 > own
            for other in mates
        ):
            return True
    return False


def _name_above_picture(ap: dict, pic: dict, dx: float = 1.15, dy: float = 1.70) -> bool:
    ax, ay = float(ap["x"]), float(ap["y"])
    ix, iy = pic["center"]
    return abs(ix - ax) <= dx and 0.02 <= (ay - iy) <= dy


def _picture_distance(ap: dict, pic: dict) -> float:
    return (
        (pic["center"][0] - float(ap["x"])) ** 2 + (pic["center"][1] - float(ap["y"])) ** 2
    ) ** 0.5


def _legend_pictures(pictures: list[dict], aps: list[dict]) -> list[dict]:
    """The sample icon in the top-right information box, if it sits by no AP name.

    A picture next to an AP name stays pairable even when that AP is drawn in
    the top-right of the sheet.
    """
    pts = [p["center"] for p in pictures if p.get("center")]
    pts += [(float(ap["x"]), float(ap["y"])) for ap in aps if ap.get("x") is not None]
    if not pts:
        return []
    min_x = min(p[0] for p in pts)
    max_x = max(p[0] for p in pts)
    min_y = min(p[1] for p in pts)
    max_y = max(p[1] for p in pts)
    span_x = max(max_x - min_x, 0.1)
    span_y = max(max_y - min_y, 0.1)
    legend = []
    for pic in pictures:
        ix, iy = pic["center"]
        if (ix - min_x) / span_x < 0.85 or (iy - min_y) / span_y < 0.85:
            continue
        if any(
            abs(pic["center"][0] - float(ap["x"])) <= 1.15
            and abs(pic["center"][1] - float(ap["y"])) <= 1.70
            for ap in aps
            if ap.get("x") is not None
        ):
            continue
        legend.append(pic)
    return legend


def _stack_gap(ap: dict, pic: dict) -> tuple[float, float]:
    return abs(pic["center"][0] - float(ap["x"])), float(ap["y"]) - pic["center"][1]


def _in_stack(ap: dict, pic: dict, dx: float = 0.50, dy: float = 1.05) -> bool:
    """Picture sits under this name's own text, not merely near the text's centre.

    A wide label's centre can be an inch away from the icon at the end of the line.
    The picture still belongs to that name when its x is inside the text.
    """
    half = abs(float(ap.get("w") or 0)) / 2
    if half < 0.40:
        half = 0.40
    gap_x, gap_y = _stack_gap(ap, pic)
    return gap_x <= half + dx and 0.04 <= gap_y <= dy


def _on_name_line(ap: dict, pic: dict) -> bool:
    """The picture sits on the same line as the name, just outside the text."""
    half_x = abs(float(ap.get("w") or 0)) / 2
    half_y = abs(float(ap.get("h") or 0)) / 2
    if half_x < 0.40:
        half_x = 0.40
    if half_y < 0.12:
        half_y = 0.12
    gap_x, gap_y = _stack_gap(ap, pic)
    return gap_x <= half_x + 0.45 and abs(gap_y) <= half_y + 0.08


def _same_icon_size(a: dict, b: dict) -> bool:
    return (
        abs(abs(float(a.get("w") or 0)) - abs(float(b.get("w") or 0))) <= 0.02
        and abs(abs(float(a.get("h") or 0)) - abs(float(b.get("h") or 0))) <= 0.02
    )


def _pasted_copy_ids(pictures: list[dict], boxes: list[dict]) -> set[int]:
    """Pictures that are a pasted copy of a real AP row, not a second icon.

    A dotted box sometimes holds the real symbols and, below them, a block
    copied from that row or from a CLI listing. The copy has no UniqueID and
    sits a fixed offset from the originals. That block is not an AP icon.
    A sheet whose pictures were all pasted, so none of them has a UniqueID,
    is left as drawn.
    """
    drop: set[int] = set()
    for box in boxes:
        inside = [
            pic for pic in pictures
            if pic.get("center")
            and _point_in_box(pic["center"][0], pic["center"][1], box, pad=0.08)
        ]
        originals = [pic for pic in inside if pic.get("unique_id")]
        copies = [pic for pic in inside if not pic.get("unique_id")]
        if len(originals) < 2 or len(copies) < 2:
            continue
        buckets: list[list[tuple[dict, float, float]]] = []
        for pic in copies:
            same = [src for src in originals if _same_icon_size(src, pic)]
            if not same:
                continue
            src = min(
                same,
                key=lambda item: (
                    (pic["center"][0] - item["center"][0]) ** 2
                    + (pic["center"][1] - item["center"][1]) ** 2
                ),
            )
            dx = pic["center"][0] - src["center"][0]
            dy = pic["center"][1] - src["center"][1]
            for bucket in buckets:
                if abs(bucket[0][1] - dx) <= 0.08 and abs(bucket[0][2] - dy) <= 0.08:
                    bucket.append((pic, dx, dy))
                    break
            else:
                buckets.append([(pic, dx, dy)])
        for bucket in buckets:
            if len(bucket) >= 2 and (abs(bucket[0][1]) > 0.15 or abs(bucket[0][2]) > 0.15):
                drop.update(id(pic) for pic, _dx, _dy in bucket)
    return drop


def _exclusive_icon_pairs(
    aps: list[dict],
    pictures: list[dict],
    boxes: list[dict],
    *,
    prefer_above: bool,
    dx: float,
    dy: float,
) -> dict[int, dict]:
    """One picture to one AP.

    A one-AP dotted box keeps a picture only when that picture is in the stack
    under the name. A shared box, or no box, gives the picture to the name
    directly above it. The name above has a 55:45 edge over the name just
    below the same picture.
    """
    claimed_ap: set[int] = set()
    claimed_pic: set[int] = set()
    chosen: dict[int, dict] = {}

    def take(ap: dict, pic: dict) -> None:
        chosen[id(ap)] = pic
        claimed_ap.add(id(ap))
        claimed_pic.add(id(pic))

    for box in boxes:
        inside_aps = [
            ap for ap in aps
            if id(ap) not in claimed_ap and _point_in_box(float(ap["x"]), float(ap["y"]), box)
        ]
        if len(inside_aps) != 1:
            continue
        ap = inside_aps[0]
        inside_pics = [
            pic for pic in pictures
            if id(pic) not in claimed_pic
            and _point_in_box(pic["center"][0], pic["center"][1], box, pad=0.08)
            and (_in_stack(ap, pic, dx=dx, dy=dy) or _on_name_line(ap, pic))
        ]
        if not inside_pics:
            continue
        take(ap, min(inside_pics, key=lambda item: _picture_distance(ap, item)))

    ranked: list[tuple[float, int, dict, dict]] = []
    for ap in aps:
        if id(ap) in claimed_ap:
            continue
        for pic in pictures:
            if id(pic) in claimed_pic:
                continue
            gap_x, gap_y = _stack_gap(ap, pic)
            if prefer_above:
                if not (_in_stack(ap, pic, dx=dx, dy=dy) or _on_name_line(ap, pic)):
                    continue
            elif gap_x > (abs(float(ap.get("w") or 0)) / 2 or 0.40) + dx or abs(gap_y) > dy or abs(gap_y) < 0.04:
                continue
            dist = _picture_distance(ap, pic)
            if prefer_above and gap_y > 0:
                dist *= 45 / 55
            elif prefer_above and gap_y < 0:
                dist *= 55 / 45
            ranked.append((dist, id(pic), ap, pic))
    ranked.sort(key=lambda item: (item[0], item[1]))
    for _dist, _pid, ap, pic in ranked:
        if id(ap) in claimed_ap or id(pic) in claimed_pic:
            continue
        take(ap, pic)
    return chosen


def _same_drawn_point(a: dict, b: dict) -> bool:
    if a.get("x") is None or b.get("x") is None:
        return False
    return abs(float(a["x"]) - float(b["x"])) <= 0.02 and abs(float(a["y"]) - float(b["y"])) <= 0.02


def _label_is_its_icon(ap: dict, shapes: list[dict]) -> bool:
    """The AP name is written on the icon shape itself.

    Some sheets draw the floor name on the bottom of the AP symbol. That
    symbol is the icon. It must not be paired to the name above it.
    """
    sid = str(ap.get("shape_id") or "")
    if not sid:
        return False
    for shape in shapes or []:
        if str(shape.get("id") or "") != sid:
            continue
        if (shape.get("type") or "").casefold() != "foreign":
            return False
        blank = dict(shape)
        blank["text"] = ""
        return _is_suspect_ap_image(blank)
    return False


def _icon_above_name(ap: dict, pic: dict, dx: float = 0.50, dy: float = 1.05) -> bool:
    """The name sits under the picture. Valid, but not the preferred stack."""
    half = abs(float(ap.get("w") or 0)) / 2
    if half < 0.40:
        half = 0.40
    gap_x, gap_y = _stack_gap(ap, pic)
    return gap_x <= half + dx and -dy <= gap_y <= -0.04


def _repair_icon_snatch(
    owned: dict[int, dict],
    leaders: list[dict],
    boxes: list[dict],
) -> None:
    """Give a picture back when a nearer name sits under it.

    Name above the icon stays preferred. This only moves a picture when the
    name under the icon is clearly closer, and a one-AP dotted box did not
    already lock the picture to the name above.
    """
    moves: list[tuple[dict, dict, dict]] = []
    for ap in leaders:
        pic = owned.get(id(ap))
        if pic is None:
            continue
        _gap_x, gap_y = _stack_gap(ap, pic)
        if gap_y <= 0.04:
            continue
        locked = False
        for box in boxes:
            inside = [
                other for other in leaders
                if _point_in_box(float(other["x"]), float(other["y"]), box)
            ]
            if len(inside) == 1 and inside[0] is ap and _point_in_box(
                pic["center"][0], pic["center"][1], box, pad=0.08
            ):
                locked = True
                break
        if locked:
            continue
        below = [
            other for other in leaders
            if other is not ap and id(other) not in owned and _icon_above_name(other, pic)
        ]
        if not below:
            continue
        lower = min(below, key=lambda other: _picture_distance(other, pic))
        if _picture_distance(lower, pic) >= _picture_distance(ap, pic) * 0.75:
            continue
        moves.append((ap, lower, pic))
    for ap, lower, pic in moves:
        if owned.get(id(ap)) is not pic or id(lower) in owned:
            continue
        del owned[id(ap)]
        owned[id(lower)] = pic


def _stamp_ap_icon_layout(
    rows: list[dict],
    shapes: list[dict] | None = None,
    pictures: list[dict] | None = None,
) -> None:
    """Pair each AP picture to one drawn name.

    The picture has to sit in the column under that name. A dotted box with
    one AP keeps that picture only when it is in the stack. A copied row of
    those pictures, with no UniqueID of its own, is a pasted block and does
    not count. A name written on the icon itself counts as that icon. Two
    labels on the same drawn point share the result, so a long switch line
    does not steal the icon from the AP name on that shape. If no picture on
    the sheet has a name above it, the above-edge is skipped. Leftovers get
    one more pass, then a check that a nearer name under the picture was not
    left without its icon.
    """
    boxes = [s for s in (shapes or []) if s.get("dotted_box") and s.get("center")]
    pics = [s for s in (pictures or []) if _is_suspect_ap_image(s)]
    aps = [ap for ap in (rows or []) if ap.get("kind") == "ap" and ap.get("x") is not None]
    groups: list[list[dict]] = []
    for ap in aps:
        for group in groups:
            if _same_drawn_point(group[0], ap):
                group.append(ap)
                break
        else:
            groups.append([ap])
    leaders = [group[0] for group in groups]
    own_icon_ids = {id(ap) for ap in leaders if _label_is_its_icon(ap, shapes or [])}
    legend = {id(pic) for pic in _legend_pictures(pics, leaders)}
    pasted = _pasted_copy_ids(pics, boxes)
    pool = [pic for pic in pics if id(pic) not in legend and id(pic) not in pasted]
    if not pool:
        pool = [pic for pic in pics if id(pic) not in pasted] or list(pics)
    pair_leaders = [ap for ap in leaders if id(ap) not in own_icon_ids]
    sheet_has_name_above = any(_in_stack(ap, pic) for ap in pair_leaders for pic in pool)
    owned = _exclusive_icon_pairs(
        pair_leaders, pool, boxes, prefer_above=sheet_has_name_above, dx=0.50, dy=1.05
    )
    left_aps = [ap for ap in pair_leaders if id(ap) not in owned]
    left_pics = [pic for pic in pool if all(pic is not got for got in owned.values())]
    owned.update(
        _exclusive_icon_pairs(
            left_aps, left_pics, boxes, prefer_above=sheet_has_name_above, dx=0.50, dy=1.05
        )
    )
    _repair_icon_snatch(owned, pair_leaders, boxes)
    left_aps = [ap for ap in pair_leaders if id(ap) not in owned]
    left_pics = [pic for pic in pool if all(pic is not got for got in owned.values())]
    for ap in left_aps:
        cands = []
        for pic in left_pics:
            if not _icon_above_name(ap, pic):
                continue
            if any(_in_stack(other, pic) for other in pair_leaders if other is not ap):
                continue
            in_box = any(
                _point_in_box(pic["center"][0], pic["center"][1], box, pad=0.08)
                for box in boxes
            )
            if in_box:
                continue
            cands.append(pic)
        if not cands:
            continue
        pic = min(cands, key=lambda item: _picture_distance(ap, item))
        if any(
            other is not ap and _picture_distance(other, pic) < _picture_distance(ap, pic)
            for other in pair_leaders
        ):
            continue
        owned[id(ap)] = pic
        left_pics = [item for item in left_pics if item is not pic]
    for group in groups:
        has = id(group[0]) in owned or id(group[0]) in own_icon_ids
        for ap in group:
            if id(group[0]) in own_icon_ids:
                ap["own_icon"] = "yes"
            if has:
                ap["ap_icon"] = "yes"
                ap["visio_layout"] = "good"
            else:
                ap["ap_icon"] = "no"
                ap["visio_layout"] = "bad — missing AP icon"


def _pairing_method_weak(method: str) -> bool:
    pm = method or ""
    if pm in {"nearest_location", "glue_revoked_port", "soft_port_link"}:
        return True
    if pm.startswith("connector_line"):
        return True
    if pm.endswith("_order"):
        return True
    strong = (
        "dotted_box",
        "four_line",
        "box",
        "same_label",
        "connector_arrow",
    )
    return not any(pm.startswith(prefix) for prefix in strong)


def _demote_ap_port_to_soft(
    ap: dict,
    iface: dict | None,
    reason_code: str,
    *,
    boxes: list[dict] | None = None,
) -> None:
    """Move a geometric port guess to ``soft_*`` fields; detach certified link."""
    saved_method = str(ap.get("pair_method") or "")
    saved_conf = str(ap.get("pair_confidence") or "")
    saved_score = ap.get("pair_score")
    ap["soft_port"] = ap.get("port") or (iface or {}).get("port") or ""
    ap["soft_switch"] = ap.get("switch_name") or (iface or {}).get("switch_name") or ""
    ap["soft_bracket"] = ap.get("bracket") or (iface or {}).get("bracket") or ""
    ap["soft_pair_method"] = saved_method
    ap["soft_pair_confidence"] = saved_conf
    ap["soft_pair_score"] = saved_score
    ap["soft_port_reason"] = SOFT_PORT_REASON_TEXT.get(reason_code, reason_code)
    ap["soft_interface_shape_id"] = str((iface or {}).get("shape_id") or "")
    if iface:
        iface["kind"] = "switch-port"
        iface["ap_name"] = ""
        iface["pair_method"] = ""
    ap["port"] = ""
    ap["switch_name"] = ""
    ap["bracket"] = ""
    ap["has_interface"] = "no"
    ap["pair_method"] = ""
    ap["pair_confidence"] = ""
    ap["pair_score"] = ""
    if boxes and iface and _share_enclosure(ap, iface, boxes):
        ap["soft_in_same_box"] = "yes"


def _taken_visio_ips_on_page(
    aps: list[dict],
    *,
    page: str,
    src: str,
    except_ap: dict | None = None,
) -> set[str]:
    """Canonical IPs already assigned to another AP on this page."""
    taken: set[str] = set()
    for other in aps:
        if except_ap is not None and other is except_ap:
            continue
        if other.get("x") is None:
            continue
        if str(other.get("page") or "") != page:
            continue
        if src and str(other.get("source_file") or "") != src:
            continue
        canon = _ip_canon(str(other.get("visio_ip") or ""))
        if canon:
            taken.add(canon)
    return taken


def _ip_holder_under_ap_column(ap: dict, holder: dict) -> bool:
    """True when the IP shape sits in this AP's column directly underneath the name."""
    ax, ay = _ap_xy(ap)
    if ax is None or holder.get("x") is None or holder.get("y") is None:
        return False
    dx = abs(holder["x"] - ax)
    gap = ay - holder["y"]
    return dx <= 0.55 and 0.08 <= gap <= 1.70


def _paired_interface_for_ap(ap: dict, rows: list[dict]) -> dict | None:
    """Confirmed interface row for this AP (port match preferred)."""
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    apn = normalize_name(str(ap.get("ap_name") or ""))
    if not apn:
        return None
    port = (ap.get("port") or "").upper()
    fallback = None
    for row in rows or []:
        if row.get("kind") != "interface" or row.get("y") is None:
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        if normalize_name(str(row.get("ap_name") or "")) != apn:
            continue
        if port and (row.get("port") or "").upper() == port:
            return row
        if fallback is None:
            fallback = row
    return fallback


def _ip_holder_row_for_ap(ap: dict, rows: list[dict]) -> dict | None:
    sid = str(ap.get("visio_ip_shape_id") or "")
    if sid:
        for row in rows or []:
            if str(row.get("shape_id") or "") == sid:
                return row
    ip = str(ap.get("visio_ip") or "")
    if not ip:
        return None
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    target = _ip_canon(ip)
    for row in rows or []:
        if row.get("x") is None or row.get("kind") == "ap":
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        drawn = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
            str(row.get("text") or "")
        )
        if drawn and _ip_canon(drawn) == target:
            return row
    return None


def _ip_y_sandwich_margin(
    ap_y: float,
    iface_y: float,
    ip_y: float,
    *,
    near_slack: float = 3.0,
) -> float:
    """How far IP Y sits outside the AP–interface Y band (0 = OK within slack)."""
    lo, hi = (ap_y, iface_y) if ap_y <= iface_y else (iface_y, ap_y)
    span = hi - lo
    slack = max(near_slack, span * 0.10 + 0.35)
    slack = min(slack, 4.5)
    if ip_y < lo - slack:
        return lo - slack - ip_y
    if ip_y > hi + slack:
        return ip_y - (hi + slack)
    return 0.0


def _ip_sandwich_score_penalty(ap: dict, holder: dict, rows: list[dict]) -> float:
    """Rank penalty when the IP label is not between AP and paired interface on Y."""
    iface = _paired_interface_for_ap(ap, rows)
    if not iface or holder.get("y") is None:
        return 0.0
    _, ay = _ap_xy(ap)
    margin = _ip_y_sandwich_margin(ay, float(iface["y"]), float(holder["y"]))
    if margin <= 0:
        return 0.0
    if margin <= 3.0:
        return margin * 0.2
    if margin <= 5.0:
        return 1.5 + margin * 0.35
    return 6.0 + margin


def _visio_shape_id_int(shape_id: str | int | None) -> int | None:
    try:
        return int(str(shape_id or "").strip())
    except (TypeError, ValueError):
        return None


def _ip_shape_id_band_margin(
    ap: dict,
    iface: dict | None,
    holder: dict,
) -> float:
    """Distance outside AP–interface Visio shape ID band (0 = inside slack)."""
    a = _visio_shape_id_int(ap.get("shape_id"))
    h = _visio_shape_id_int(holder.get("shape_id"))
    if a is None or h is None:
        return 0.0
    i = _visio_shape_id_int(iface.get("shape_id")) if iface else None
    if i is None:
        gap = abs(h - a)
        if gap <= 5:
            return 0.0
        return float(gap - 5)
    lo, hi = (a, i) if a <= i else (i, a)
    span = hi - lo
    slack = max(6, int(span * 0.15) + 3)
    slack = min(slack, 15)
    if h < lo - slack:
        return float(lo - slack - h)
    if h > hi + slack:
        return float(h - (hi + slack))
    return 0.0


def _ctn_best_shape_id_owner(ap: dict, holder: dict, rows: list[dict]) -> bool:
    """True if no other strict-page AP has a closer Visio shape ID to this IP label."""
    if not _is_strict_page_row(ap):
        return True
    h = _visio_shape_id_int(holder.get("shape_id"))
    a = _visio_shape_id_int(ap.get("shape_id"))
    if h is None or a is None:
        return True
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    own = abs(h - a)
    for other in rows or []:
        if other.get("kind") != "ap" or other is ap or not _is_strict_page_row(other):
            continue
        if str(other.get("page") or "") != page:
            continue
        if src and str(other.get("source_file") or "") != src:
            continue
        o = _visio_shape_id_int(other.get("shape_id"))
        if o is None:
            continue
        if abs(h - o) + 2 < own:
            return False
    return True


def _ip_shape_id_score_penalty(ap: dict, holder: dict, rows: list[dict]) -> float:
    """Heavy rank penalty when the IP shape ID is far from AP / interface on the page."""
    iface = _paired_interface_for_ap(ap, rows)
    margin = _ip_shape_id_band_margin(ap, iface, holder)
    if margin <= 0:
        return 0.0
    if margin <= 8:
        return margin * 0.12
    if margin <= 25:
        return 1.2 + margin * 0.22
    return 10.0 + margin * 0.06


def _stamp_ap_ip_sandwich_audit(rows: list[dict]) -> None:
    """Stamp sandwich + Visio shape-ID proximity on AP rows."""
    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        ap.setdefault("ip_shape_id_gap", "")
        iface = _paired_interface_for_ap(ap, rows)
        if not iface or not ap.get("visio_ip"):
            ap["ip_sandwich_margin"] = ""
            continue
        holder = _ip_holder_row_for_ap(ap, rows)
        if not holder or holder.get("y") is None:
            ap["ip_sandwich_margin"] = ""
            continue
        _, ay = _ap_xy(ap)
        margin = _ip_y_sandwich_margin(ay, float(iface["y"]), float(holder["y"]))
        ap["ip_sandwich_margin"] = round(margin, 3)
        if margin <= 0:
            _ip_flag(ap, "ip_sandwich_ok")
        elif margin <= 3.0:
            _ip_flag(ap, "ip_sandwich_loose")
        elif margin <= 5.0:
            _ip_flag(ap, "ip_sandwich_warn")
        else:
            _ip_flag(ap, "ip_sandwich_fail")
        a = _visio_shape_id_int(ap.get("shape_id"))
        h = _visio_shape_id_int(holder.get("shape_id"))
        if a is not None and h is not None:
            ap["ip_shape_id_gap"] = abs(h - a)
            id_margin = _ip_shape_id_band_margin(ap, iface, holder)
            if id_margin <= 0 and _ctn_best_shape_id_owner(ap, holder, rows):
                _ip_flag(ap, "ip_shape_id_ok")
            elif id_margin <= 8:
                _ip_flag(ap, "ip_shape_id_loose")
            elif id_margin <= 20:
                _ip_flag(ap, "ip_shape_id_far")
            else:
                _ip_flag(ap, "ip_shape_id_fail")
            if not _ctn_best_shape_id_owner(ap, holder, rows):
                _ip_flag(ap, "ip_shape_snatch_risk")


def _ctn_refine_ips_by_sandwich(rows: list[dict]) -> None:
    """Strict pages: replace IPs whose holder Y is far outside the AP–interface band; fill blanks."""
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or ap.get("x") is None:
            continue
        iface = _paired_interface_for_ap(ap, rows)
        if not iface:
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        _, ay = _ap_xy(ap)
        fy = float(iface["y"])
        cur_margin = None
        holder = _ip_holder_row_for_ap(ap, rows) if ap.get("visio_ip") else None
        if holder and holder.get("y") is not None:
            cur_margin = _ip_y_sandwich_margin(ay, fy, float(holder["y"]))
        need_replace = ap.get("visio_ip") and cur_margin is not None and cur_margin > 5.0
        need_fill = not ap.get("visio_ip")
        if not need_replace and not need_fill:
            continue
        pool = _holders_in_page_client(
            rows, page, src, _ctn_page_ip_holders(rows, page, src)
        )
        if not pool:
            continue
        ranked = _ctn_column_ip_candidates(ap, pool, rows)
        cur_canon = _ip_canon(str(ap.get("visio_ip") or "")) or ""
        for score, ip, cand in ranked:
            if score > 7.5:
                break
            if cand.get("y") is None:
                continue
            margin = _ip_y_sandwich_margin(ay, fy, float(cand["y"]))
            if need_fill and margin > 4.0:
                continue
            if need_replace and margin > 3.5:
                continue
            canon = _ip_canon(ip) or ip
            if canon in taken and canon != cur_canon:
                continue
            if need_replace:
                _strip_ap_visio_ip(ap, audit="ctn_sandwich_refine")
                taken.discard(cur_canon)
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(cand.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_sandwich_refined")
            taken.add(canon)
            break


def _ctn_refine_ips_by_shape_id(rows: list[dict]) -> None:
    """Strict pages: fix IPs snatched by another AP (Visio shape ID far from AP / interface)."""
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or ap.get("x") is None:
            continue
        iface = _paired_interface_for_ap(ap, rows)
        holder = _ip_holder_row_for_ap(ap, rows) if ap.get("visio_ip") else None
        if not iface:
            continue
        cur_canon = _ip_canon(str(ap.get("visio_ip") or "")) or ""
        id_margin = 0.0
        snatch = False
        if holder:
            id_margin = _ip_shape_id_band_margin(ap, iface, holder)
            snatch = not _ctn_best_shape_id_owner(ap, holder, rows)
        need_replace = bool(
            ap.get("visio_ip")
            and (id_margin > 20.0 or (snatch and id_margin > 6.0))
        )
        need_fill = not ap.get("visio_ip")
        if not need_replace and not need_fill:
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        pool = _holders_in_page_client(
            rows, page, src, _ctn_page_ip_holders(rows, page, src)
        )
        if not pool:
            continue
        ranked = _ctn_column_ip_candidates(ap, pool, rows)
        assigned = False
        for score, ip, cand in ranked:
            if score > 8.0:
                break
            if _ip_shape_id_band_margin(ap, iface, cand) > 12.0:
                continue
            _, ay = _ap_xy(ap)
            fy = float(iface["y"])
            if cand.get("y") is not None:
                ym = _ip_y_sandwich_margin(ay, fy, float(cand["y"]))
                if ym > 5.0:
                    continue
            canon = _ip_canon(ip) or ip
            if canon in taken and canon != cur_canon:
                continue
            if need_replace:
                _strip_ap_visio_ip(ap, audit="ctn_shape_id_refine")
                taken.discard(cur_canon)
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(cand.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_shape_id_refined")
            taken.add(canon)
            assigned = True
            break

def _page_vote_box(ap: dict, rows: list[dict]) -> dict:
    """Bounding box for page-level IP election (all page APs treated in-zone)."""
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    xs: list[float] = []
    ys: list[float] = []
    for row in rows or []:
        if row.get("x") is None:
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        xs.append(float(row["x"]))
        ys.append(float(row["y"]))
    if not xs:
        ax, ay = _ap_xy(ap)
        return {"left": ax - 2, "bottom": ay - 2, "w": 4, "h": 4}
    pad = 1.25
    left = min(xs) - pad
    bottom = min(ys) - pad
    return {
        "left": left,
        "bottom": bottom,
        "w": max(xs) - min(xs) + 2 * pad,
        "h": max(ys) - min(ys) + 2 * pad,
    }


def _vote_fill_blank_ap_ips(rows: list[dict], shapes: list[dict] | None) -> None:
    """Final pass: 11-voter election for APs still missing visio_ip."""
    from visio_tripod_vote import (
        build_ip_election_context,
        elect_ip_candidates,
        vote_ip_holder,
    )

    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    need = [
        ap
        for ap in rows or []
        if ap.get("kind") == "ap"
        and ap.get("x") is not None
        and not ap.get("visio_ip")
        and str(ap.get("visio_ip_from") or "") != "ap_text"
    ]
    for ap in need:
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        inside = [
            r
            for r in rows or []
            if r.get("kind") == "ap"
            and r.get("x") is not None
            and str(r.get("page") or "") == page
            and (not src or str(r.get("source_file") or "") == src)
        ]
        if not inside:
            continue
        if _is_strict_page_row(ap):
            raw = _ctn_page_ip_holders(rows, page, src)
            holders = list(_holders_in_page_client(rows, page, src, raw))
        else:
            holders = []
            for row in rows or []:
                if row.get("kind") == "ap" or row.get("x") is None:
                    continue
                if str(row.get("page") or "") != page:
                    continue
                if src and str(row.get("source_file") or "") != src:
                    continue
                ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                    str(row.get("text") or "")
                )
                if ip:
                    holders.append((ip, row))
        if not holders:
            continue
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(inside) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
        box = _page_vote_box(ap, rows)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=_is_strict_page_row(ap),
            review_relax=True,
        )
        min_pass = 7 if (_is_strict_page_row(ap) and multi_holder) else 6
        ip, holder, n_pass, detail = "", {}, 0, ""
        for cand_ip, cand_h, cand_pass, _m, cand_detail in elect_ip_candidates(
            ap, holders, ctx, max_rank=16
        ):
            if int(cand_pass or 0) < min_pass:
                continue
            try:
                w_gap = abs(
                    int(str(cand_h.get("shape_id") or "").strip())
                    - int(str(ap.get("shape_id") or "").strip())
                )
            except (TypeError, ValueError):
                w_gap = 999
            if w_gap > 24:
                _, passed_names, _ = vote_ip_holder(ap, cand_ip, cand_h, ctx)
                if "shape_id_proximity" not in passed_names:
                    continue
            ip, holder, n_pass, detail = cand_ip, cand_h, cand_pass, cand_detail
            break
        if not ip:
            for cand_ip, cand_h, cand_pass, _m, cand_detail in elect_ip_candidates(
                ap, holders, ctx, max_rank=20
            ):
                if int(cand_pass or 0) < min_pass:
                    continue
                _, passed_names, _ = vote_ip_holder(ap, cand_ip, cand_h, ctx)
                if client and "floor_client_subnet" not in passed_names:
                    continue
                ip, holder, n_pass, detail = cand_ip, cand_h, cand_pass, cand_detail
                break
        if not ip and _is_strict_page_row(ap):
            iface = _paired_interface_for_ap(ap, rows)
            for score, ip2, h2 in _ctn_column_ip_candidates(ap, holders, rows):
                if score > 4.5:
                    break
                pfx2 = _ip_prefix24(ip2)
                if client and pfx2 and pfx2 not in client:
                    continue
                if iface and _ip_shape_id_band_margin(ap, iface, h2) > 14.0:
                    continue
                try:
                    sid_gap = abs(
                        int(str(h2.get("shape_id") or "").strip())
                        - int(str(ap.get("shape_id") or "").strip())
                    )
                    if sid_gap > 32:
                        continue
                except (TypeError, ValueError):
                    pass
                ip, holder, n_pass, detail = ip2, h2, 0, "column_fallback"
                break
        if not ip and not _is_strict_page_row(ap):
            ranked = _column_ip_candidates(ap, holders, rows, strict=True)
            if not ranked:
                ranked = _column_ip_candidates(ap, holders, rows, strict=False)
            if ranked and ranked[0][0] <= 4.5:
                ip, holder, n_pass, detail = (
                    ranked[0][1],
                    ranked[0][2],
                    0,
                    "column_fallback",
                )
        if not ip:
            continue
        canon = _ip_canon(ip) or ip
        if canon in taken:
            owner = None
            for other in rows or []:
                if other is ap or other.get("kind") != "ap":
                    continue
                if str(other.get("page") or "") != page:
                    continue
                if src and str(other.get("source_file") or "") != src:
                    continue
                if (_ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
                    continue
                owner = other
                break
            if owner:
                o_holder = _ip_holder_row_for_ap(owner, rows)
                o_pass = 0
                if o_holder:
                    o_pass, _, _ = vote_ip_holder(owner, ip, o_holder, ctx)
                o_gap = _ap_ip_holder_shape_gap(owner, rows)
                try:
                    w_gap = abs(
                        int(str(holder.get("shape_id") or "").strip())
                        - int(str(ap.get("shape_id") or "").strip())
                    )
                except (TypeError, ValueError):
                    w_gap = 999
                if o_pass >= n_pass or (o_gap is not None and o_gap < w_gap):
                    continue
                _strip_ap_visio_ip(owner, audit="vote_blank_steal")
                taken.discard(canon)
            elif canon in taken:
                continue
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{detail};vote_blank_fill"
        _ip_flag(ap, "ip_vote_blank_fill")
        taken.add(canon)
    still_blank = [
        ap
        for ap in rows or []
        if ap.get("kind") == "ap"
        and ap.get("x") is not None
        and not ap.get("visio_ip")
        and not _is_strict_page_row(ap)
    ]
    if still_blank:
        boxes = _all_enclosure_boxes(shapes or [])
        page_aps = [r for r in rows or [] if r.get("kind") == "ap"]
        for ap in still_blank:
            for box in boxes:
                if not _point_in_box(ap["x"], ap["y"], box):
                    continue
                if str(box.get("page") or "") != str(ap.get("page") or ""):
                    continue
                inside = [
                    r
                    for r in rows or []
                    if r.get("kind") == "ap"
                    and r.get("x") is not None
                    and _point_in_box(r["x"], r["y"], box)
                ]
                holders = _box_ip_holders(box, rows)
                if holders and _assign_single_ap_box_ip_by_vote(
                    ap, box, inside, rows, shapes or [], holders
                ):
                    break
            if not ap.get("visio_ip"):
                _reglue_lone_ip_under_ap(ap, page_aps, rows, boxes=boxes)
        _non_ctn_page_column_fill(rows)


def _ap_ip_holder_shape_gap(ap: dict, rows: list[dict]) -> int | None:
    """Visio shape id gap between AP and its current IP label shape."""
    holder = _ip_holder_row_for_ap(ap, rows)
    if not holder:
        return None
    try:
        return abs(
            int(str(ap.get("shape_id") or "").strip())
            - int(str(holder.get("shape_id") or "").strip())
        )
    except (TypeError, ValueError):
        return None


def _ap_ip_needs_vote_review(ap: dict, rows: list[dict]) -> bool:
    if ap.get("kind") != "ap" or not ap.get("visio_ip") or not ap.get("port"):
        return False
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    client = _client_segment_prefixes(_page_segment_prefixes(rows, page, src))
    pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
    if client and pfx and pfx not in client:
        return True
    ip = str(ap.get("visio_ip") or "")
    if _ip_is_management_range(ip, client):
        return True
    gap = _ap_ip_holder_shape_gap(ap, rows)
    if gap is not None and gap > 15:
        return True
    iface = _paired_interface_for_ap(ap, rows)
    if iface and gap is not None and gap > 10:
        holder = _ip_holder_row_for_ap(ap, rows)
        if holder and _ip_shape_id_band_margin(ap, iface, holder) > 8.0:
            return True
    return False


def _vote_refine_suspect_ap_ips(rows: list[dict], shapes: list[dict] | None) -> None:
    """Re-elect when column/heuristic left a suspicious IP; voting may reclaim holders.
    Uses drawn /24s on the page, not the tab title alone."""
    from visio_tripod_vote import (
        build_ip_election_context,
        elect_ip_candidates,
        elect_ip_for_ap,
        vote_ip_holder,
    )

    from visio_enclosure_ip import is_protected_ip_row

    need = [
        ap
        for ap in rows or []
        if ap.get("kind") == "ap"
        and ap.get("x") is not None
        and not is_protected_ip_row(ap)
        and _ap_ip_needs_vote_review(ap, rows)
        and str(ap.get("visio_ip_from") or "") != "ap_text"
    ]
    for ap in need:
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        inside = [
            r
            for r in rows or []
            if r.get("kind") == "ap"
            and r.get("x") is not None
            and str(r.get("page") or "") == page
            and (not src or str(r.get("source_file") or "") == src)
        ]
        if not inside:
            continue
        if _is_strict_page_row(ap):
            raw = _ctn_page_ip_holders(rows, page, src)
            holders = list(_holders_in_page_client(rows, page, src, raw))
        else:
            holders = []
            for row in rows or []:
                if row.get("kind") == "ap" or row.get("x") is None:
                    continue
                if str(row.get("page") or "") != page:
                    continue
                if src and str(row.get("source_file") or "") != src:
                    continue
                ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                    str(row.get("text") or "")
                )
                if ip:
                    holders.append((ip, row))
        if not holders:
            continue
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(inside) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
        box = _page_vote_box(ap, rows)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        min_pass = 7 if (_is_strict_page_row(ap) and multi_holder) else 6
        ip, holder, n_pass, _margin, detail = "", {}, 0, 0, ""
        for cand_ip, cand_h, cand_pass, _m, cand_detail in elect_ip_candidates(
            ap, holders, ctx, max_rank=16
        ):
            if int(cand_pass or 0) < min_pass:
                continue
            try:
                w_gap = abs(
                    int(str(cand_h.get("shape_id") or "").strip())
                    - int(str(ap.get("shape_id") or "").strip())
                )
            except (TypeError, ValueError):
                w_gap = 999
            if w_gap > 24:
                _, passed_names, _ = vote_ip_holder(ap, cand_ip, cand_h, ctx)
                if "shape_id_proximity" not in passed_names:
                    continue
            ip, holder, n_pass, detail = cand_ip, cand_h, cand_pass, cand_detail
            break
        if not ip:
            continue
        cur_canon = _ip_canon(str(ap.get("visio_ip") or "")) or ""
        want_canon = _ip_canon(ip) or ip
        if want_canon == cur_canon:
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = f"{detail};vote_refine_keep"
            continue
        owner = None
        for other in rows or []:
            if other is ap or other.get("kind") != "ap":
                continue
            if str(other.get("page") or "") != page:
                continue
            if src and str(other.get("source_file") or "") != src:
                continue
            if (_ip_canon(str(other.get("visio_ip") or "")) or "") != want_canon:
                continue
            owner = other
            break
        if owner:
            o_holder = _ip_holder_row_for_ap(owner, rows)
            o_pass = 0
            if o_holder:
                o_pass, _, _ = vote_ip_holder(owner, ip, o_holder, ctx)
            if o_pass >= n_pass and o_pass > 0:
                continue
            o_gap = _ap_ip_holder_shape_gap(owner, rows)
            try:
                w_gap = abs(
                    int(str(holder.get("shape_id") or "").strip())
                    - int(str(ap.get("shape_id") or "").strip())
                )
            except (TypeError, ValueError):
                w_gap = 999
            if o_gap is not None and o_gap < w_gap:
                continue
            if w_gap > 12:
                _, passed_names, _ = vote_ip_holder(ap, ip, holder, ctx)
                if "shape_id_proximity" not in passed_names:
                    continue
            _strip_ap_visio_ip(owner, audit="vote_ip_reassigned")
        cur_holder = _ip_holder_row_for_ap(ap, rows)
        if cur_holder and cur_canon:
            cur_pass, _, _ = vote_ip_holder(ap, str(ap.get("visio_ip") or ""), cur_holder, ctx)
            if cur_pass > n_pass:
                continue
        _strip_ap_visio_ip(ap, audit="vote_refine_replace")
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{detail};vote_refine"
        _ip_flag(ap, "ip_vote_refined")


def _refine_multi_subnet_column_ips(rows: list[dict], shapes: list[dict] | None) -> None:
    """When the page draws several client /24s, re-pick column IP (banner may be wrong)."""
    from visio_enclosure_ip import is_protected_ip_row
    from visio_tripod_vote import (
        build_ip_election_context,
        elect_ip_for_ap,
        geometry_election_weight,
        vote_ip_holder,
    )

    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("x") is None or not ap.get("visio_ip"):
            continue
        if is_protected_ip_row(ap):
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        if len(client) < 2:
            continue
        holders: list[tuple[str, dict]] = []
        for row in rows or []:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                str(row.get("text") or "")
            )
            if ip:
                holders.append((ip, row))
        if not holders:
            continue
        inside = [
            r
            for r in rows or []
            if r.get("kind") == "ap"
            and r.get("x") is not None
            and str(r.get("page") or "") == page
            and (not src or str(r.get("source_file") or "") == src)
        ]
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(inside) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
        box = _page_vote_box(ap, rows)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        ip, holder, n_pass, _margin, detail = elect_ip_for_ap(ap, holders, ctx)
        if not ip:
            continue
        want = _ip_canon(ip) or ip
        cur = _ip_canon(str(ap.get("visio_ip") or "")) or ""
        if want == cur:
            continue
        cur_holder = _ip_holder_row_for_ap(ap, rows)
        cur_score = -1
        if cur_holder:
            c_pass, _, _ = vote_ip_holder(ap, str(ap.get("visio_ip") or ""), cur_holder, ctx)
            c_bonus, _, _ = geometry_election_weight(ap, cur_holder, ctx)
            cur_score = c_pass + c_bonus
        n_bonus, _, _ = geometry_election_weight(ap, holder, ctx)
        new_score = int(n_pass or 0) + n_bonus
        if new_score <= cur_score + 1 and _column_dist(ap, holder) + 0.05 >= _column_dist(
            ap, cur_holder or holder
        ):
            continue
        canon = want
        blocked = False
        for other in rows or []:
            if other is ap or other.get("kind") != "ap":
                continue
            if (_ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
                continue
            if str(other.get("page") or "") != page:
                continue
            o_score = -1
            oh = _ip_holder_row_for_ap(other, rows)
            if oh:
                o_pass, _, _ = vote_ip_holder(other, ip, oh, ctx)
                o_bonus, _, _ = geometry_election_weight(other, oh, ctx)
                o_score = o_pass + o_bonus
            if o_score >= new_score:
                blocked = True
                break
            _strip_ap_visio_ip(other, audit="multi_subnet_column_steal")
            break
        if blocked:
            continue
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src=str(ap.get("visio_ip_from") or "under_ap"),
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{detail};multi_subnet_refine"
        _ip_flag(ap, "ip_multi_subnet_refined")


def _shape_id_gap_ap_holder(ap: dict, holder: dict | None) -> int:
    if not holder:
        return 999
    try:
        return abs(
            int(str(holder.get("shape_id") or "").strip())
            - int(str(ap.get("shape_id") or "").strip())
        )
    except (TypeError, ValueError):
        return 999


def _shape_ids_equal(a, b) -> bool:
    if a in (None, "") or b in (None, ""):
        return False
    try:
        return int(float(str(a).strip())) == int(float(str(b).strip()))
    except (TypeError, ValueError):
        return str(a).strip() == str(b).strip()


def _ip_assignment_firm_locked(ap: dict) -> bool:
    """IPs confirmed from the AP label or firm enclosure — do not auto-move."""
    from visio_enclosure_ip import is_firm_ap_ip

    if not ap or ap.get("kind") != "ap":
        return False
    if is_firm_ap_ip(ap):
        return str(ap.get("visio_ip_from") or "") in {"ap_text", "enclosure_firm"}
    return str(ap.get("visio_ip_from") or "") == "ap_text"


def _strip_ap_ip_on_self_shape(rows: list[dict]) -> None:
    """Drop IPs bound to the AP icon shape when the label does not carry that address."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if _ip_assignment_firm_locked(ap):
            continue
        if not _shape_ids_equal(ap.get("shape_id"), ap.get("visio_ip_shape_id")):
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            own = _own_label_ips(ap.get("text") or "")
            target = _ip_canon(str(ap.get("visio_ip") or "")) or ""
            if target and any(_ip_canon(o) == target for o in own):
                continue
        _strip_ap_visio_ip(ap, audit="ip_on_ap_icon_shape")
        _ip_flag(ap, "ip_on_ap_icon_shape")


def _strip_off_page_visio_ips(rows: list[dict]) -> None:
    """Drop sensed IPs whose /24 never appears as a client address on that Visio page."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if _ip_assignment_firm_locked(ap):
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            own = _own_label_ips(ap.get("text") or "")
            if own:
                continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        drawn = _page_drawn_client_prefixes(rows, page, src)
        if not drawn:
            for row in rows or []:
                if str(row.get("page") or "") != page:
                    continue
                if src and str(row.get("source_file") or "") != src:
                    continue
                if row.get("x") is None:
                    continue
                text = str(row.get("text") or "")
                ip = _lone_box_ipv4(text) or _repair_glued_ipv4(text)
                if not ip or str(ip).startswith("172."):
                    continue
                pfx = _ip_prefix24(ip)
                if pfx:
                    drawn.add(pfx)
        if not drawn:
            continue
        pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
        if pfx and pfx not in drawn:
            _strip_ap_visio_ip(ap, audit="ip_off_page_subnet")
            _ip_flag(ap, "ip_off_page_subnet")


def _refine_ap_ip_shape_id_proximity(rows: list[dict], shapes: list[dict] | None) -> None:
    """Prefer holders in the Visio draw-order band (shape_id gap ≤5) per AP."""
    from visio_enclosure_ip import is_protected_ip_row
    from visio_tripod_vote import build_ip_election_context, vote_ip_holder

    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("x") is None:
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}

    for (src, page), aps in by_page.items():
        holders: list[tuple[str, dict]] = []
        for row in rows or []:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                str(row.get("text") or "")
            )
            if ip:
                holders.append((ip, row))
        if not holders:
            continue
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=_page_vote_box(aps[0], rows),
            inside=aps,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=len(aps) >= 2 and len(holders) >= 2,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        taken: dict[str, str] = {
            _ip_canon(str(r.get("visio_ip") or "")) or "": str(r.get("ap_name") or "")
            for r in rows or []
            if r.get("kind") == "ap" and r.get("visio_ip")
        }
        for ap in aps:
            if _ip_assignment_firm_locked(ap):
                continue
            if str(ap.get("visio_ip_from") or "") == "ap_text":
                continue
            cur_holder = by_shape.get(str(ap.get("visio_ip_shape_id") or ""))
            cur_gap = _shape_id_gap_ap_holder(ap, cur_holder)
            best: tuple[int, str, dict, int] | None = None
            for ip, holder in holders:
                gap = _shape_id_gap_ap_holder(ap, holder)
                if gap > 12:
                    continue
                n_pass, _, _ = vote_ip_holder(ap, ip, holder, ctx)
                min_pass = 5 if gap <= 5 else 6
                if n_pass < min_pass:
                    continue
                canon = _ip_canon(ip) or ip
                owner = taken.get(canon, "")
                if owner and owner != str(ap.get("ap_name") or ""):
                    continue
                score = (gap, -n_pass)
                if best is None or score < best[0]:
                    best = (score, ip, holder, n_pass)
            if not best or best[0][0] >= cur_gap:
                continue
            if cur_gap <= 5 and best[0][0] + 2 >= cur_gap:
                continue
            _score, ip, holder, n_pass = best
            old = _ip_canon(str(ap.get("visio_ip") or "")) or ""
            if old:
                taken.pop(old, None)
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src=str(ap.get("visio_ip_from") or "dotted_box"),
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail') or ''};shape_id_proximity".strip(";")
            _ip_flag(ap, "ip_shape_id_refined")
            taken[_ip_canon(ip) or ip] = str(ap.get("ap_name") or "")


def _fill_blank_ap_ips_from_page_voters(rows: list[dict], shapes: list[dict] | None) -> None:
    """After off-page strips, assign IPs from on-page holders via column election."""
    from visio_enclosure_ip import is_protected_ip_row
    from visio_tripod_vote import build_ip_election_context, elect_ip_for_ap

    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("x") is None or ap.get("visio_ip"):
            continue
        if is_protected_ip_row(ap):
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    for (src, page), aps in by_page.items():
        holders: list[tuple[str, dict]] = []
        for row in rows or []:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                str(row.get("text") or "")
            )
            if ip:
                holders.append((ip, row))
        if not holders:
            continue
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=_page_vote_box(aps[0], rows),
            inside=aps,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=len(aps) >= 2 and len(holders) >= 2,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        for ap in aps:
            ip, holder, n_pass, _m, detail = elect_ip_for_ap(ap, holders, ctx)
            if not ip:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="dotted_box",
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = f"{detail};page_voter_fill"
            _ip_flag(ap, "ip_page_voter_fill")


def _ap_dotted_boxes(ap: dict, boxes: list[dict]) -> list[dict]:
    if ap.get("x") is None:
        return []
    return [box for box in boxes if _point_in_box(ap["x"], ap["y"], box)]


def _reglue_lone_ip_under_ap(
    ap: dict,
    aps: list[dict],
    rows: list[dict],
    *,
    boxes: list[dict] | None = None,
) -> str | None:
    """Fill a missing IP only from a lone-IP shape inside this AP's dotted box."""
    if ap.get("visio_ip") or ap.get("x") is None:
        return None
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    ap_boxes = _ap_dotted_boxes(ap, boxes or [])
    if (
        _is_strict_page_row(ap)
        and _ctn_page_is_crowded(rows, page, src)
    ):
        if not ap_boxes:
            return None
        peers = 0
        for peer in rows:
            if peer.get("kind") != "ap" or peer.get("x") is None:
                continue
            if str(peer.get("page") or "") != page:
                continue
            if src and str(peer.get("source_file") or "") != src:
                continue
            if any(_point_in_box(peer["x"], peer["y"], box) for box in ap_boxes):
                peers += 1
        if peers != 1:
            return None
    if not ap_boxes:
        return None
    ax, ay = _ap_xy(ap)
    taken_ips = _taken_visio_ips_on_page(aps, page=page, src=src, except_ap=ap)
    candidates: list[tuple[float, str, dict]] = []
    for row in rows:
        if row.get("kind") == "ap" or row.get("x") is None:
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        if not any(_point_in_box(row["x"], row["y"], box) for box in ap_boxes):
            continue
        ip = _lone_box_ipv4(row.get("text") or "") or _repair_glued_ipv4(row.get("text") or "")
        if not ip or _ip_canon(ip) in taken_ips:
            continue
        if not _ip_holder_under_ap_column(ap, row):
            continue
        gap = ay - row["y"]
        candidates.append((gap, ip, row))
    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0])
    if len(candidates) > 1 and candidates[1][0] - candidates[0][0] < 0.15:
        return None
    gap, ip, holder = candidates[0]
    ap["visio_ip"] = ip
    ap["visio_ip_read"] = "exact"
    ap["visio_ip_from"] = "glue_reglue"
    ap["visio_ip_shape_id"] = str(holder.get("shape_id") or "")
    return "ip_reglue_in_box"


def reconcile_ap_name_ip_port_glue(
    rows: list[dict],
    *,
    shapes: list[dict] | None = None,
    skip_port_recheck: bool = False,
) -> None:
    """Certify or soft-demotion AP<->port links; separate visual stacks on the page."""
    by_shape: dict[str, dict] = {
        str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")
    }
    aps = [r for r in rows if r.get("kind") == "ap"]
    boxes = _all_enclosure_boxes(shapes or [])
    PORT_MAX_DIST = 2.35
    PORT_MAX_DIST_INBOX = 3.15
    IP_MAX_DIST = 2.05
    STRONG_PORT = (
        "dotted_box",
        "four_line",
        "box",
        "arrow",
        "line",
    )

    for n, ap in enumerate(aps, 1):
        if n == 1 or n % 50 == 0 or n == len(aps):
            print(f"02a IP assign: glue {n}/{len(aps)}", flush=True)
        issues: list[str] = []
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        if ap.get("port") and not skip_port_recheck:
            iface = None
            for r in rows:
                if (
                    r.get("kind") == "interface"
                    and normalize_name(r.get("ap_name") or "")
                    == normalize_name(ap.get("ap_name") or "")
                    and (r.get("port") or "").upper() == (ap.get("port") or "").upper()
                ):
                    iface = r
                    break
            pm = str(ap.get("pair_method") or "")
            boxed_port = pm.startswith(("dotted_box", "four_line_frame")) and boxes and iface
            if boxed_port and _share_enclosure(ap, iface, boxes):
                pass
            elif iface and ap.get("x") is not None and iface.get("x") is not None:
                dist = _distance((ap["x"], ap["y"]), (iface["x"], iface["y"]))
                weak = _pairing_method_weak(pm) or not any(
                    pm.startswith(prefix) for prefix in STRONG_PORT
                )
                same_box = boxes and _share_enclosure(ap, iface, boxes)
                inbox_strong = same_box and pm.endswith("_inbox")
                order_in_box = same_box and pm.endswith("_order") and dist <= PORT_MAX_DIST_INBOX
                far_limit = PORT_MAX_DIST_INBOX if same_box else PORT_MAX_DIST
                if dist > far_limit and weak and not (order_in_box or inbox_strong):
                    _demote_ap_port_to_soft(ap, iface, "port_far_from_ap", boxes=boxes)
                    issues.append("port_far_from_ap")
                elif weak and not inbox_strong:
                    rivals = []
                    ax, ay = _ap_xy(ap)
                    for other in aps:
                        if other is ap or other.get("x") is None:
                            continue
                        if str(other.get("page") or "") != page:
                            continue
                        if src and str(other.get("source_file") or "") != src:
                            continue
                        od = _distance(_ap_xy(other), (iface["x"], iface["y"]))
                        rivals.append((od, other))
                    rivals.sort(key=lambda item: item[0])
                    if rivals and rivals[0][1] is not ap and rivals[0][0] + 0.15 < dist:
                        _demote_ap_port_to_soft(ap, iface, "port_closer_other_ap", boxes=boxes)
                        issues.append("port_closer_other_ap")
                    else:
                        mine = normalize_name(ap.get("ap_name") or "")
                        for emb in _ap_paths_in_label_text(iface.get("text") or ""):
                            if normalize_name(emb) != mine:
                                _demote_ap_port_to_soft(
                                    ap, iface, "port_label_other_ap_name", boxes=boxes
                                )
                                issues.append("port_label_other_ap_name")
                                break

        ip_sid = str(ap.get("visio_ip_shape_id") or "")
        ip_from = str(ap.get("visio_ip_from") or "")
        if (
            ap.get("visio_ip")
            and ip_sid
            and ip_from not in {"ap_text", "dotted_box", "under_ap", ""}
        ):
            ip_row = by_shape.get(ip_sid)
            if ip_row and ap.get("x") is not None and ip_row.get("x") is not None:
                in_box = (
                    boxes
                    and _ap_dotted_boxes(ap, boxes)
                    and any(
                        _point_in_box(ip_row["x"], ip_row["y"], box)
                        for box in _ap_dotted_boxes(ap, boxes)
                    )
                )
                if not in_box:
                    dist = _distance((ap["x"], ap["y"]), (ip_row["x"], ip_row["y"]))
                    if dist > IP_MAX_DIST and not _relax_ip_fill_for_row(ap):
                        _strip_ap_visio_ip(ap, audit="ip_far_from_ap")
                        issues.append("ip_far_from_ap")

        own = _own_label_ips(ap.get("text") or "")
        vis = str(ap.get("visio_ip") or "")
        if own:
            if len(own) == 1:
                if not vis or _ip_canon(own[0]) != _ip_canon(vis):
                    if not vis or str(ap.get("visio_ip_from")) != "ap_text":
                        _commit_ap_visio_ip(
                            ap,
                            drawn=own[0],
                            from_src="ap_text",
                            shape_id=str(ap.get("shape_id") or ""),
                        )
                        issues.append("ip_aligned_to_ap_text" if vis else "ip_from_ap_text")
            elif vis:
                _strip_ap_visio_ip(ap, audit="ip_multi_on_ap_label")
                issues.append("ip_multi_on_ap_label")

        if not (_is_strict_page_row(ap) and "ip_multi_holder_box" in str(ap.get("_visio_ip_flags_extra") or "")):
            reglue = _reglue_lone_ip_under_ap(ap, aps, rows, boxes=boxes)
            if reglue:
                issues.append(reglue)

        ap["glue_audit"] = ";".join(issues)
        if issues:
            ap["tripod_ok"] = "no"
        elif ap.get("port") and ap.get("visio_ip"):
            ap["tripod_ok"] = "yes"
        elif ap.get("port") or ap.get("visio_ip"):
            ap["tripod_ok"] = "partial"
        else:
            ap["tripod_ok"] = "unknown"

    _clear_shared_ap_ips(rows)
    for ap in aps:
        if ap.get("visio_ip"):
            continue
        if _is_strict_page_row(ap) and _ctn_page_is_crowded(
            rows, str(ap.get("page") or ""), str(ap.get("source_file") or "")
        ):
            extra = ap.get("_visio_ip_flags_extra") or []
            if "ip_multi_holder_box" in extra or "ip_skipped_ambiguous" in extra:
                continue
        reglue = _reglue_lone_ip_under_ap(ap, aps, rows, boxes=boxes)
        if reglue:
            prev = str(ap.get("glue_audit") or "")
            ap["glue_audit"] = ";".join(part for part in (prev, reglue) if part)
    _clear_shared_ap_ips(rows)
    _ctn_strip_weak_ip_sources(rows)
    _ctn_strip_dense_name_zones(rows)
    _ctn_prune_non_sole_column_ips(rows)
    _ctn_resolve_duplicate_page_ips(rows)


def _lone_box_ipv4(text: str) -> str:
    """One complete address on a shape.

    A VLAN note may follow the address. Any other words, a second address,
    or an AP name means this shape is not used.
    """
    found = []
    for match in re.finditer(r"(?<!\d)(?:\d{1,3}\.){3}\d{1,3}(?!\d)", text or ""):
        parts = match.group(0).split(".")
        if all(part.isdigit() and 0 <= int(part) <= 255 for part in parts):
            if match.group(0) not in found:
                found.append(match.group(0))
    if len(found) != 1:
        return ""
    rest = re.sub(r"(?<!\d)(?:\d{1,3}\.){3}\d{1,3}(?!\d)", " ", text or "")
    rest = re.sub(r"[\s,;.:()]+", "", rest)
    if rest and not re.fullmatch(r"(?i)vlan\d+", rest):
        return ""
    if re.search(r"(?i)(?<![A-Za-z0-9])AP-?\d{1,3}(?!\d)", text or ""):
        return ""
    return found[0]


def _repair_glued_ipv4(text: str) -> str:
    """Canonical form when the drawing missed one dot.

    ``10.247.3617.`` can only be ``10.247.36.17``. Used only to decide which
    AP owns the shape and whether two drawn strings are the same address.
    The Excel ``visio_ip`` column keeps the original drawn text.
    """
    raw = re.sub(r"\s+", "", text or "")
    match = re.fullmatch(r"(\d{1,3})\.(\d{1,3})\.(\d{4,6})\.?", raw)
    if not match:
        return ""
    first, second, tail = match.groups()
    if not (first.isdigit() and second.isdigit() and 0 <= int(first) <= 255 and 0 <= int(second) <= 255):
        return ""
    splits = []
    for cut in range(1, len(tail)):
        left, right = tail[:cut], tail[cut:]
        if (
            1 <= len(left) <= 3
            and 1 <= len(right) <= 3
            and 0 <= int(left) <= 255
            and 0 <= int(right) <= 255
        ):
            splits.append(f"{int(first)}.{int(second)}.{int(left)}.{int(right)}")
    if len(splits) != 1:
        return ""
    return splits[0]


def _drawn_ip_token(text: str) -> str:
    """Whitespace-stripped drawn address text, kept as Visio wrote it."""
    return re.sub(r"[\s\r\n]+", "", text or "").strip()


def _ip_canon(ip: str) -> str:
    """Same logical address → one key. Glued drawing text maps to its repair."""
    raw = _drawn_ip_token(ip)
    if not raw:
        return ""
    lone = _lone_box_ipv4(raw)
    if lone:
        return lone
    return _repair_glued_ipv4(raw) or raw


def _commit_ap_visio_ip(
    ap: dict,
    *,
    drawn: str,
    from_src: str,
    shape_id: str = "",
) -> None:
    """Assign repaired ``visio_ip`` (compare column matches pre-082629 behaviour)."""
    drawn = _drawn_ip_token(drawn)
    if not drawn:
        return
    ap["visio_ip"] = _ip_canon(drawn) or drawn
    ap["visio_ip_read"] = "exact"
    ap["visio_ip_from"] = from_src
    if shape_id:
        ap["visio_ip_shape_id"] = str(shape_id)


def _ip_prefix24(ip: str) -> str:
    parts = (ip or "").strip().split(".")
    if len(parts) != 4 or not all(p.isdigit() and 0 <= int(p) <= 255 for p in parts):
        return ""
    return ".".join(parts[:3])


def _page_segment_prefixes(
    rows: list[dict],
    page: str,
    source_file: str = "",
) -> set[str]:
    """/24 prefixes from the page title and segment banner shapes."""
    prefixes: set[str] = set()
    for match in re.finditer(r"(?<!\d)(10\.\d{1,3}\.\d{1,3})(?!\.\d)", str(page or "")):
        prefixes.add(match.group(1))
    for row in rows or []:
        if str(row.get("page") or "") != page:
            continue
        if source_file and str(row.get("source_file") or "") != source_file:
            continue
        text = str(row.get("text") or "")
        low = text.casefold()
        if not (
            "segment" in low
            or "wireless" in low
            or "&" in text
        ):
            continue
        for match in re.finditer(r"(?<!\d)(10\.\d{1,3}\.\d{1,3})(?!\.\d)", text):
            prefixes.add(match.group(1))
    return prefixes


def _client_segment_prefixes(segment_prefixes: set[str]) -> set[str]:
    """WLAN / AP client /24s named on the page (not the first title-only prefix)."""
    if not segment_prefixes:
        return set()
    if len(segment_prefixes) < 2:
        return set(segment_prefixes)
    ordered = sorted(segment_prefixes)
    return {p for p in segment_prefixes if p != ordered[0]}


def _page_drawn_client_prefixes(
    rows: list[dict],
    page: str,
    source_file: str = "",
) -> set[str]:
    """/24s that appear as lone AP-address shapes on the page (not title text only)."""
    out: set[str] = set()
    for row in rows or []:
        if str(row.get("page") or "") != page:
            continue
        if source_file and str(row.get("source_file") or "") != source_file:
            continue
        text = str(row.get("text") or "")
        ip = _lone_box_ipv4(text) or _repair_glued_ipv4(text)
        if not ip or str(ip).startswith("172."):
            continue
        pfx = _ip_prefix24(ip)
        if pfx:
            out.add(pfx)
    return out


def _page_ip_client_context(
    rows: list[dict],
    page: str,
    source_file: str = "",
) -> tuple[set[str], set[str]]:
    """Banner segments plus drawn client /24s (handles wrong page tab title)."""
    banner = _page_segment_prefixes(rows, page, source_file)
    drawn = _page_drawn_client_prefixes(rows, page, source_file)
    merged = set(banner) | drawn
    if len(drawn) >= 2:
        client = set(drawn)
    elif drawn:
        client = _client_segment_prefixes(merged)
        if not client.intersection(drawn):
            client = set(drawn)
        else:
            client = client | drawn
    else:
        client = _client_segment_prefixes(merged) or merged
    return merged, client


def _holders_in_page_client(
    rows: list[dict],
    page: str,
    src: str,
    holders: list[tuple[str, dict]],
) -> list[tuple[str, dict]]:
    """When the page names a wireless segment, only use IPs in those /24s."""
    _merged, client = _page_ip_client_context(rows, page, src)
    if not client:
        return holders
    filtered = [
        (ip, row)
        for ip, row in holders
        if (pfx := _ip_prefix24(ip)) and pfx in client
    ]
    return filtered


def _holder_subnet_penalty(
    ip: str,
    segment_prefixes: set[str],
    holder_prefixes: set[str],
) -> float:
    """Penalize IPs whose /24 is not on the page's documented segment list."""
    pfx = _ip_prefix24(ip)
    if not pfx:
        return 0.0
    penalty = 0.0
    documented = set(segment_prefixes)
    client = _client_segment_prefixes(segment_prefixes)
    if client and any(h in client for h in holder_prefixes):
        if pfx not in client:
            penalty += 12.0
        elif pfx == sorted(documented)[0] and any(h in client for h in holder_prefixes):
            penalty += 4.0
    # SVI / extra subnet (e.g. 10.246.49) not named on the page banner.
    if documented and any(h in documented for h in holder_prefixes):
        if pfx not in documented:
            penalty += 14.0
    return penalty


def _disambiguate_ap_vs_switch_ip(rows: list[dict]) -> None:
    """Prefer a nearer lone-IP whose /24 is a documented client segment on the page."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("x") is None:
            continue
        if str(ap.get("visio_ip_read") or "") != "exact" or not ap.get("visio_ip"):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        segment_prefixes = _page_segment_prefixes(rows, page, src)
        client = _client_segment_prefixes(segment_prefixes)
        documented = set(segment_prefixes)
        if not documented:
            continue
        cur = str(ap.get("visio_ip") or "")
        cur_pfx = _ip_prefix24(cur)
        if cur_pfx in client or (len(client) < 2 and cur_pfx in documented):
            continue
        ax, ay = _ap_xy(ap)
        best: tuple[float, str, dict] | None = None
        for row in rows:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            alt = _ip_on_shape_text(str(row.get("text") or ""))
            alt_pfx = _ip_prefix24(alt or "")
            if not alt or not alt_pfx:
                continue
            if client:
                if alt_pfx not in client:
                    continue
            elif alt_pfx not in documented:
                continue
            dist = ((float(row["x"]) - ax) ** 2 + (float(row["y"]) - ay) ** 2) ** 0.5
            if best is None or dist < best[0]:
                best = (dist, alt, row)
        if not best:
            continue
        cur_dist = 1e9
        sid = str(ap.get("visio_ip_shape_id") or "")
        for row in rows:
            if sid and str(row.get("shape_id") or "") == sid:
                cur_dist = (
                    (float(row["x"]) - ax) ** 2 + (float(row["y"]) - ay) ** 2
                ) ** 0.5
                break
        if best[0] <= cur_dist + 0.15:
            ap["visio_ip"] = best[1]
            ap["visio_ip_shape_id"] = str(best[2].get("shape_id") or "")
            if str(ap.get("visio_ip_from") or "") not in {"ap_text"}:
                ap["visio_ip_from"] = "dotted_box"
            _ip_flag(ap, "ip_disambiguated")


def _ip_on_shape_text(text: str) -> str:
    lone = _lone_box_ipv4(text or "")
    if lone:
        return lone
    return _repair_glued_ipv4(text or "") or ""


def _shape_carries_ip(shape_text: str, target_ip: str) -> bool:
    target = _ip_canon(target_ip)
    if not target:
        return False
    got = _ip_on_shape_text(shape_text)
    return bool(got) and (_ip_canon(got) == target or got == target_ip)


def rebind_visio_ip_shapes_page_rows(rows: list[dict]) -> None:
    """Point ``visio_ip_shape_id`` at a same-page shape whose text holds ``visio_ip``."""
    aps = [
        r
        for r in rows or []
        if r.get("kind") == "ap"
        and r.get("visio_ip_read") == "exact"
        and r.get("visio_ip")
    ]
    if not aps:
        return
    for ap in aps:
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            ap["visio_ip_shape_id"] = ap.get("shape_id") or ap.get("visio_ip_shape_id") or ""
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        target = str(ap.get("visio_ip") or "")
        target_key = _ip_canon(target)
        sid = str(ap.get("visio_ip_shape_id") or "")
        if sid:
            for row in rows:
                if str(row.get("shape_id") or "") != sid:
                    continue
                if str(row.get("page") or "") != page:
                    continue
                if src and str(row.get("source_file") or "") != src:
                    continue
                if _shape_carries_ip(str(row.get("text") or ""), target):
                    break
            else:
                sid = ""
        if sid:
            continue
        ax, ay = _ap_xy(ap)
        best: tuple[float, str] | None = None
        for row in rows:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            if not _shape_carries_ip(str(row.get("text") or ""), target):
                continue
            dist = ((float(row["x"]) - ax) ** 2 + (float(row["y"]) - ay) ** 2) ** 0.5
            cand = str(row.get("shape_id") or "")
            if not cand:
                continue
            if best is None or dist < best[0]:
                best = (dist, cand)
        if best:
            ap["visio_ip_shape_id"] = best[1]


def rebind_visio_ip_shapes_text_index(
    ap_rows: list[dict],
    shape_index: dict[tuple[str, str], dict[str, str]],
) -> None:
    """Rebind using Shapes-sheet text only (compare load — no x/y)."""
    for ap in ap_rows or []:
        if not ap.get("visio_ip") or str(ap.get("visio_ip_read") or "") != "exact":
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            ap["visio_ip_shape_id"] = ap.get("ap_shape_id") or ap.get("visio_ip_shape_id") or ""
            continue
        page = str(ap.get("page") or ap.get("visio_page") or "")
        src = str(ap.get("source_file") or ap.get("visio_source_file") or "")
        key = (src, page)
        by_id = shape_index.get(key) or {}
        target = str(ap.get("visio_ip") or "")
        sid = str(ap.get("visio_ip_shape_id") or "")
        if sid and _shape_carries_ip(by_id.get(sid, ""), target):
            continue
        for cid, text in by_id.items():
            if _shape_carries_ip(text, target):
                ap["visio_ip_shape_id"] = cid
                break


def _ip_flag(ap: dict, flag: str) -> None:
    extra = ap.setdefault("_visio_ip_flags_extra", [])
    if flag not in extra:
        extra.append(flag)


_PRINTED_LABEL_IP_FLAGS = frozenset(
    {"ip_composite_same_label", "ip_composite_port_stack_sync"}
)


def _printed_same_label_ip(ap: dict) -> bool:
    """IP was read from one text box that holds the AP name, the port, and one address."""
    flags = set(ap.get("_visio_ip_flags_extra") or [])
    flags.update(
        part.strip()
        for part in str(ap.get("visio_ip_flags") or "").split(";")
        if part.strip()
    )
    return bool(flags & _PRINTED_LABEL_IP_FLAGS)


def _mark_printed_label_ip(ap: dict, flag: str) -> None:
    """A printed label address is not a weak vote. Do not mark the page firm."""
    _ip_flag(ap, flag)
    try:
        current = int(ap.get("ip_vote_pass") or 0)
    except (TypeError, ValueError):
        current = 0
    if current < 11:
        ap["ip_vote_pass"] = 11
        ap["ip_vote_detail"] = "composite_same_label 11/11"


def _column_ip_candidates(
    ap: dict,
    holders: list[tuple[str, dict]],
    rows: list[dict],
    *,
    strict: bool,
    client_only: bool = False,
) -> list[tuple[float, str, dict]]:
    """Rank lone-IP shapes in the box for one AP (distance + segment penalty)."""
    ax, ay = _ap_xy(ap)
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    segment_prefixes = _page_segment_prefixes(rows, page, src)
    holder_prefixes = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
    client = _client_segment_prefixes(segment_prefixes)
    use_client_only = client_only and bool(client) and len(holder_prefixes) >= 2
    ranked: list[tuple[float, str, dict]] = []
    for ip, row in holders:
        pfx = _ip_prefix24(ip)
        if use_client_only and (not pfx or pfx not in client):
            continue
        dx = abs(float(row["x"]) - ax)
        dy = float(row["y"]) - ay
        dist = (dx * dx + dy * dy) ** 0.5
        if strict:
            if dx > 0.40 or not (-1.35 <= dy <= -0.20):
                continue
        elif dx > 0.90:
            continue
        score = dist + _holder_subnet_penalty(ip, segment_prefixes, holder_prefixes)
        ranked.append((score, ip, row))
    ranked.sort(key=lambda item: item[0])
    return ranked


def stamp_visio_ip_flags(rows: list[dict]) -> None:
    """Stamp ``visio_ip_flags`` on AP rows for audit and compare gating."""
    aps = [r for r in rows or [] if r.get("kind") == "ap"]
    if not aps:
        return
    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in aps:
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    for (src, page), group in by_page.items():
        segment_prefixes = _page_segment_prefixes(rows, page, src)
        documented = set(segment_prefixes)
        client = _client_segment_prefixes(segment_prefixes)
        multi_holder = sum(
            1
            for r in rows
            if r.get("x") is not None
            and r.get("kind") != "ap"
            and str(r.get("page") or "") == page
            and (not src or str(r.get("source_file") or "") == src)
            and _lone_box_ipv4(str(r.get("text") or ""))
        )
        distinct_box_pfx = {
            _ip_prefix24(_lone_box_ipv4(str(r.get("text") or "")) or "")
            for r in rows
            if r.get("x") is not None
            and r.get("kind") != "ap"
            and str(r.get("page") or "") == page
            and (not src or str(r.get("source_file") or "") == src)
            and _lone_box_ipv4(str(r.get("text") or ""))
        }
        distinct_box_pfx.discard("")
        page_multi = len(group) >= 2 and multi_holder >= 2 and len(distinct_box_pfx) >= 2

        for ap in group:
            flags: list[str] = list(ap.pop("_visio_ip_flags_extra", None) or [])
            if page_multi:
                flags.append("ip_page_multi_holder")
            ip = str(ap.get("visio_ip") or "")
            ip_read = str(ap.get("visio_ip_read") or "")
            if ip_read == "exact" and ip:
                pfx = _ip_prefix24(ip)
                if documented and pfx and pfx not in documented:
                    flags.append("ip_subnet_undocumented")
                if client and len(client) >= 1 and pfx and pfx not in client:
                    flags.append("ip_not_client_segment")
                own = _own_label_ips(ap.get("text") or "")
                if own and ip not in own and _ip_canon(ip) not in {_ip_canon(o) for o in own}:
                    flags.append("ip_label_mismatch")
            elif page_multi and ap.get("x") is not None:
                flags.append("ip_unread_crowded_box")
            ap["visio_ip_flags"] = ";".join(sorted(set(flags)))
    _stamp_ap_ip_sandwich_audit(rows)


def _strong_enclosure_pair_local(ap: dict) -> bool:
    pm = str(ap.get("pair_method") or "")
    return bool(ap.get("port")) and (
        pm.startswith("dotted_box") or pm.startswith("four_line_frame")
    )


def _assign_single_box_ips(rows: list[dict], shapes: list[dict]) -> None:
    """Give an AP the address written inside its dotted box.

    A box with one AP takes the single address shape inside that box.
    A box with several APs takes the address directly under each AP when
    that address is closer to it than to any other AP. An address still
    unread is taken when it sits directly under one AP and no other AP.
    """
    boxes = _all_enclosure_boxes(shapes)
    aps = [row for row in rows if row.get("kind") == "ap" and row.get("x") is not None]
    claimed: set[int] = set()
    if boxes and aps:
        for box in boxes:
            inside = [
                ap for ap in aps
                if _same_sheet(ap, box) and _point_in_box(ap["x"], ap["y"], box)
            ]
            shape_ids = {ap.get("shape_id") for ap in inside}
            if len(inside) != 1 or len(shape_ids) != 1:
                _assign_column_ips(box, inside, rows, claimed, shapes)
                continue
            ap = inside[0]
            if id(ap) in claimed:
                continue
            holders = _box_ip_holders(box, rows)
            if not holders:
                continue
            if len(holders) == 1:
                ip, holder = holders[0]
                own = _own_label_ips(ap.get("text") or "")
                if own and not any(_ip_canon(o) == _ip_canon(ip) for o in own):
                    continue
                if _is_strict_page_row(ap):
                    page_c = str(ap.get("page") or "")
                    src_c = str(ap.get("source_file") or "")
                    client = _client_segment_prefixes(
                        _page_segment_prefixes(rows, page_c, src_c)
                    )
                    ip_pfx = _ip_prefix24(ip)
                    if client and ip_pfx and ip_pfx not in client:
                        continue
                ap["visio_ip"] = ip
                ap["visio_ip_read"] = "exact"
                if own:
                    ap["visio_ip_from"] = "ap_text"
                else:
                    ap["visio_ip_from"] = "dotted_box"
                    ap["visio_ip_shape_id"] = holder.get("shape_id") or ""
                ap["ip_vote_pass"] = 11
                ap["ip_vote_detail"] = "single_holder_unanimous"
                if _strong_enclosure_pair_local(ap):
                    from visio_enclosure_ip import mark_firm_ap_ip

                    ap["visio_ip_from"] = "enclosure_firm"
                    if _is_strict_page_row(ap):
                        page_c = str(ap.get("page") or "")
                        src_c = str(ap.get("source_file") or "")
                        client = _client_segment_prefixes(
                            _page_segment_prefixes(rows, page_c, src_c)
                        )
                        ip_pfx = _ip_prefix24(ip)
                        if client and ip_pfx and ip_pfx not in client:
                            claimed.add(id(ap))
                            continue
                    mark_firm_ap_ip(ap, detail="firm_1ap_1ip_early")
                claimed.add(id(ap))
                continue
            ok = _assign_single_ap_box_ip_by_vote(ap, box, inside, rows, shapes, holders)
            if ok:
                claimed.add(id(ap))
    _assign_ip_under_ap(rows, enclosure_boxes=boxes)
    _ctn_prune_non_sole_column_ips(rows)
    _clear_shared_ap_ips(rows)
    _disambiguate_ap_vs_switch_ip(rows)
    _ctn_resolve_duplicate_page_ips(rows)
    _assign_ip_under_ap(rows, enclosure_boxes=boxes)
    _ctn_prune_non_sole_column_ips(rows)
    stamp_visio_ip_flags(rows)
    _ctn_strict_blank_uncertain_ips(rows)
    _ctn_resolve_duplicate_page_ips(rows)
    _ctn_prune_non_sole_column_ips(rows)
    _assign_ip_under_ap(rows, enclosure_boxes=boxes)
    _ctn_prune_non_sole_column_ips(rows)
    _fill_missing_ap_ips(rows, shapes)


def _assign_ip_under_ap(
    rows: list[dict],
    *,
    include_high_potential: bool = False,
    enclosure_boxes: list[dict] | None = None,
) -> None:
    """Give a still-unread AP the address drawn directly under it.

    The address has to sit in that AP's column, and this AP has to be the
    closest one above it. One address is given to one AP only.
    High-potential names can receive an address. Low-potential names do not.
    """
    def _has_exact_ip(row: dict) -> bool:
        return str(row.get("visio_ip_read") or "") == "exact" and bool(row.get("visio_ip"))

    def _is_high(row: dict) -> bool:
        return row.get("kind") == "potential-ap" and (row.get("potential_tier") or "") == "high"

    receivers = [
        row for row in rows
        if row.get("x") is not None
        and not _has_exact_ip(row)
        and (
            row.get("kind") == "ap"
            or (include_high_potential and _is_high(row))
        )
    ]
    if not receivers:
        return
    # Confirmed and potential names can sit above an address. Only confirmed
    # names and high-potential names are allowed to receive one.
    anchors = [
        row for row in rows
        if row.get("x") is not None and row.get("kind") in {"ap", "potential-ap"}
    ] if include_high_potential else receivers
    # One address can be written under an AP on two different sheets.
    # Uniqueness is per sheet, same as the later page dedupe.
    taken_ips: dict[tuple[str, str], set[str]] = {}
    for row in rows:
        if row.get("kind") not in {"ap", "potential-ap"} or not row.get("visio_ip"):
            continue
        canon = _ip_canon(str(row.get("visio_ip")))
        if canon:
            taken_ips.setdefault(_sheet_key(row), set()).add(canon)
    prefixes = set()
    for row in rows:
        ip = _lone_box_ipv4(row.get("text") or "")
        if ip:
            prefixes.add(".".join(ip.split(".")[:3]))

    def read_ip(text: str) -> tuple[str, str]:
        """Return (drawn text for Excel, canonical key for uniqueness)."""
        lone = _lone_box_ipv4(text)
        if lone:
            return lone, lone
        repaired = _repair_glued_ipv4(text)
        if repaired and ".".join(repaired.split(".")[:3]) in prefixes:
            # Keep Visio's typo as shown; repair is only for ownership.
            return _drawn_ip_token(text), repaired
        return "", ""

    used_shapes = {
        (_sheet_key(row), str(row.get("visio_ip_shape_id")))
        for row in rows
        if row.get("visio_ip_shape_id")
    }
    enclosures = list(enclosure_boxes or [])
    winners: list[tuple[float, dict, str, str, dict]] = []
    for row in rows:
        if row.get("kind") == "ap" or row.get("x") is None:
            continue
        drawn, canon = read_ip(row.get("text") or "")
        sheet = _sheet_key(row)
        shape_key = str(row.get("shape_id") or "")
        if (
            not drawn
            or not canon
            or (sheet, shape_key) in used_shapes
            or canon in taken_ips.get(sheet, ())
        ):
            continue
        above = []
        for ap in anchors:
            if not _same_sheet(ap, row):
                continue
            dx = abs(row["x"] - ap["x"])
            gap = ap["y"] - row["y"]
            if _is_strict_page_row(ap):
                col_ok = dx <= 0.72 and 0.04 <= gap <= 2.05
            else:
                col_ok = dx <= 0.55 and 0.08 <= gap <= 1.70
            if col_ok:
                above.append((gap, ap))
        if not above:
            continue
        above.sort(key=lambda item: item[0])
        gap, ap = above[0]
        if len(above) > 1 and above[1][0] - gap < 0.20:
            continue
        if (
            not _is_strict_page_row(ap)
            and enclosures
            and ap.get("x") is not None
            and ap.get("y") is not None
        ):
            ap_boxes = [
                box
                for box in enclosures
                if _same_sheet(ap, box) and _point_in_box(ap["x"], ap["y"], box)
            ]
            if ap_boxes and not any(
                _point_in_box(row["x"], row["y"], box) for box in ap_boxes
            ):
                continue
        winners.append((gap, ap, drawn, canon, row))
    receiver_ids = {id(row) for row in receivers}
    winners.sort(key=lambda item: item[0])
    winners_for_ip: dict[tuple[tuple[str, str], str], set[int]] = {}
    for _gap, ap, _drawn, canon, _row in winners:
        winners_for_ip.setdefault((_sheet_key(ap), canon), set()).add(id(ap))
    used_aps: set[int] = set()
    for gap, ap, drawn, canon, row in winners:
        if id(ap) not in receiver_ids:
            continue
        sheet_taken = taken_ips.setdefault(_sheet_key(ap), set())
        if (
            id(ap) in used_aps
            or canon in sheet_taken
            or len(winners_for_ip.get((_sheet_key(ap), canon), ())) > 1
        ):
            continue
        own = _own_label_ips(ap.get("text") or "")
        if own and own != [canon] and own != [drawn]:
            continue
        rival = next(
            (
                other_gap
                for other_gap, other_ap, _other_drawn, _other_canon, _other_row in winners
                if other_ap is ap and other_gap > gap + 0.01
            ),
            None,
        )
        if rival is not None and rival - gap < 0.40:
            used_aps.add(id(ap))
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        seg = _page_segment_prefixes(rows, page, src)
        client = _client_segment_prefixes(seg)
        canon_pfx = _ip_prefix24(canon)
        if (
            not _relax_ip_fill_for_row(ap)
            and client
            and len(seg) >= 2
            and canon_pfx
            and canon_pfx not in client
        ):
            if _is_strict_page_row(ap) and str(ap.get("visio_ip_from") or "") != "ap_text":
                _ip_flag(ap, "ip_not_client_segment")
            else:
                _ip_flag(ap, "ip_skipped_ambiguous")
                continue
        ap["visio_ip"] = _ip_canon(drawn) or drawn
        ap["visio_ip_read"] = "exact"
        ap["visio_ip_from"] = "under_ap"
        ap["visio_ip_shape_id"] = row.get("shape_id") or ""
        taken_ips.setdefault(_sheet_key(ap), set()).add(canon)
        used_aps.add(id(ap))


def _ap_ip_holder_distance(ap: dict, rows: list[dict]) -> float:
    """How far this AP sits from the shape that holds its visio_ip."""
    ax, ay = _ap_xy(ap)
    if ax is None:
        return 1e9
    sid = str(ap.get("visio_ip_shape_id") or "")
    if sid:
        for row in rows:
            if str(row.get("shape_id") or "") == sid and row.get("x") is not None:
                return _distance((ax, ay), (row["x"], row["y"]))
    ip = _ip_canon(str(ap.get("visio_ip") or ""))
    if not ip:
        return 1e9
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    best = 1e9
    for row in rows:
        if row.get("x") is None or str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        lone = _lone_box_ipv4(row.get("text") or "")
        row_ip = _ip_canon(lone) if lone else _ip_canon(_repair_glued_ipv4(row.get("text") or "") or "")
        if row_ip != ip:
            continue
        best = min(best, _distance((ax, ay), (row["x"], row["y"])))
    return best


def _ap_ip_ownership_rank(ap: dict, rows: list[dict]) -> tuple:
    """Lower is a stronger owner for a duplicate address on one page."""
    from_src = str(ap.get("visio_ip_from") or "")
    from visio_enclosure_ip import is_firm_ap_ip, is_protected_ip_row, ownership_rank_boost

    boost = ownership_rank_boost(ap)
    if is_protected_ip_row(ap):
        from_rank = -2
    elif from_src == "ap_text":
        from_rank = 0
    elif from_src in {"dotted_box", "under_ap", "enclosure_firm"}:
        from_rank = 1 + boost
    else:
        from_rank = 2
    kind_rank = 0 if ap.get("kind") == "ap" else 1
    return (kind_rank, from_rank, _ap_ip_holder_distance(ap, rows), id(ap))


def _strip_ap_visio_ip(ap: dict, *, audit: str = "", force: bool = False) -> None:
    from visio_enclosure_ip import is_protected_ip_row

    if is_protected_ip_row(ap) and not force:
        _ip_flag(ap, "ip_firm_strip_blocked")
        return
    ap["visio_ip"] = ""
    ap["visio_ip_read"] = ""
    ap["visio_ip_from"] = ""
    ap["visio_ip_shape_id"] = ""
    if audit:
        prev = str(ap.get("glue_audit") or "")
        ap["glue_audit"] = ";".join(part for part in (prev, audit) if part)


def _same_shape_label_ip_group(group: list[dict]) -> bool:
    """Same Visio shape listed twice (composite stack). Not two APs sharing an IP."""
    sids = {str(ap.get("shape_id") or "") for ap in group}
    if len(sids) != 1 or "" in sids:
        return False
    for ap in group:
        src = str(ap.get("visio_ip_from") or "")
        if src.startswith("ap_text"):
            return True
        flags = " ".join(str(part) for part in (ap.get("_visio_ip_flags_extra") or []))
        flags = f"{flags} {ap.get('visio_ip_flags') or ''}"
        if "ip_composite" in flags:
            return True
    return False


def _clear_shared_ap_ips(rows: list[dict]) -> None:
    """One address belongs to one AP on this page (per source file).

    When several rows share the same address, keep the strongest owner
    (confirmed AP, on-label text, nearest holder shape). Others lose the IP.
    """
    groups: dict[tuple[str, str, str], list[dict]] = {}
    for row in rows:
        kind = row.get("kind")
        if kind == "potential-ap" and (row.get("potential_tier") or "") != "high":
            continue
        if kind not in {"ap", "potential-ap"}:
            continue
        ip = str(row.get("visio_ip") or "")
        if not ip or str(row.get("visio_ip_read") or "") != "exact":
            continue
        key = (
            str(row.get("page") or ""),
            str(row.get("source_file") or ""),
            _ip_canon(ip) or ip,
        )
        groups.setdefault(key, []).append(row)
    for group in groups.values():
        if len(group) <= 1:
            continue
        if _same_shape_label_ip_group(group):
            continue
        ranked = sorted(group, key=lambda r: _ap_ip_ownership_rank(r, rows))
        for row in ranked[1:]:
            _strip_ap_visio_ip(row, audit="ip_already_claimed")


def _dedupe_page_ap_visio_ips(rows: list[dict]) -> None:
    """One address per AP on a page — drop duplicates even without visio_ip_read=exact."""
    groups: dict[tuple[str, str, str], list[dict]] = {}
    for row in rows or []:
        if row.get("kind") != "ap":
            continue
        ip = str(row.get("visio_ip") or "")
        if not ip:
            continue
        key = (
            str(row.get("page") or ""),
            str(row.get("source_file") or ""),
            _ip_canon(ip) or ip,
        )
        groups.setdefault(key, []).append(row)
    for group in groups.values():
        if len(group) <= 1:
            continue
        if _same_shape_label_ip_group(group):
            continue
        ranked = sorted(group, key=lambda r: _ap_ip_ownership_rank(r, rows))
        for row in ranked[1:]:
            _strip_ap_visio_ip(row, audit="ip_duplicate_page", force=True)
            _ip_flag(row, "ip_duplicate_page")


def _visio_shape_id_int(shape_id) -> int:
    try:
        return int(str(shape_id or "").strip())
    except (TypeError, ValueError):
        return 0


def _swap_crossed_ap_ip_pair(ap_lo: dict, ap_hi: dict) -> bool:
    """Exchange sensed IPs when holder shape IDs invert Visio AP draw order."""
    if _ip_assignment_firm_locked(ap_lo) or _ip_assignment_firm_locked(ap_hi):
        return False
    if _closet_band_key(ap_lo) and _closet_band_key(ap_lo) != _closet_band_key(ap_hi):
        return False
    ip_lo = str(ap_lo.get("visio_ip") or "")
    ip_hi = str(ap_hi.get("visio_ip") or "")
    if not ip_lo or not ip_hi or ip_lo == ip_hi:
        return False
    h_lo = _visio_shape_id_int(ap_lo.get("visio_ip_shape_id"))
    h_hi = _visio_shape_id_int(ap_hi.get("visio_ip_shape_id"))
    if not h_lo or not h_hi:
        return False
    if h_lo <= h_hi:
        return False
    sid_lo = ap_lo.get("visio_ip_shape_id")
    sid_hi = ap_hi.get("visio_ip_shape_id")
    ap_lo["visio_ip"], ap_hi["visio_ip"] = ip_hi, ip_lo
    ap_lo["visio_ip_shape_id"] = sid_hi
    ap_hi["visio_ip_shape_id"] = sid_lo
    ap_lo["visio_ip_read"] = "exact"
    ap_hi["visio_ip_read"] = "exact"
    for ap in (ap_lo, ap_hi):
        _ip_flag(ap, "ip_shape_cross_swap")
        ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail') or ''};shape_cross_swap".strip(";")
    return True


def _inverted_ap_pair(group: list[dict]) -> list[dict]:
    """Return two APs whose IP-holder shape IDs cross in draw order (if any)."""
    ranked = sorted(
        [ap for ap in group if ap.get("visio_ip")],
        key=lambda ap: _visio_shape_id_int(ap.get("shape_id")),
    )
    for i in range(len(ranked)):
        for j in range(i + 1, len(ranked)):
            a, b = ranked[i], ranked[j]
            ha = _visio_shape_id_int(a.get("visio_ip_shape_id"))
            hb = _visio_shape_id_int(b.get("visio_ip_shape_id"))
            if ha and hb and ha > hb:
                return [a, b]
    return []


def _box_shape_id_inversion_count(inside: list[dict]) -> int:
    """Count inversions between AP draw order and bound IP holder order (same box)."""
    ranked: list[tuple[int, int]] = []
    for ap in inside:
        if not ap.get("visio_ip"):
            return 0
        ap_sid = _visio_shape_id_int(ap.get("shape_id"))
        hsid = _visio_shape_id_int(ap.get("visio_ip_shape_id"))
        if not ap_sid or not hsid:
            return 0
        ranked.append((ap_sid, hsid))
    ranked.sort(key=lambda pair: pair[0])
    holder_ids = [hsid for _, hsid in ranked]
    inv = 0
    for i in range(len(holder_ids)):
        for j in range(i + 1, len(holder_ids)):
            if holder_ids[i] > holder_ids[j]:
                inv += 1
    return inv


def _holders_in_drawn_client_subnet(
    rows: list[dict],
    page: str,
    source_file: str,
    holders: list[tuple[str, dict]],
) -> list[tuple[str, dict]]:
    """Keep in-box holders whose client /24 appears on the page as drawn addresses (rule 5)."""
    drawn = _page_drawn_client_prefixes(rows, page, source_file)
    if not drawn:
        for row in rows or []:
            if str(row.get("page") or "") != page:
                continue
            if source_file and str(row.get("source_file") or "") != source_file:
                continue
            if row.get("x") is None:
                continue
            text = str(row.get("text") or "")
            ip = _lone_box_ipv4(text) or _repair_glued_ipv4(text)
            if ip:
                pfx = _ip_prefix24(ip)
                if pfx:
                    drawn.add(pfx)
    if not drawn:
        return list(holders)
    filtered = [(ip, h) for ip, h in holders if _ip_prefix24(ip) in drawn]
    return filtered if len(filtered) >= 2 else list(holders)


def _box_duplicate_ip_groups(inside: list[dict]) -> list[list[dict]]:
    by_ip: dict[str, list[dict]] = {}
    for ap in inside or []:
        canon = _ip_canon(str(ap.get("visio_ip") or ""))
        if not canon:
            continue
        by_ip.setdefault(canon, []).append(ap)
    return [g for g in by_ip.values() if len(g) > 1]


def _dedupe_ap_ips_in_box(inside: list[dict], rows: list[dict]) -> None:
    """Rule 3: one client IP per AP inside this enclosure."""
    for group in _box_duplicate_ip_groups(inside):
        ranked = sorted(group, key=lambda r: _ap_ip_ownership_rank(r, rows))
        for ap in ranked[1:]:
            if _ip_assignment_firm_locked(ap):
                continue
            _strip_ap_visio_ip(ap, audit="box_ip_duplicate", force=True)
            _ip_flag(ap, "ip_box_duplicate_stripped")


def _enforce_composite_same_label_ips(rows: list[dict]) -> None:
    """Rule 8: one text shape with port + path + single IP — trust ap_text, do not re-vote."""
    scripts = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from common import _ap_ips_on_one_label, visio_composite_stack_label_trusted

    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        pm = str(ap.get("pair_method") or "")
        if pm != "same_label" and not pm.startswith("same_label"):
            continue
        text = str(ap.get("text") or "")
        port = str(ap.get("port") or "")
        name = str(ap.get("ap_name") or "")
        ips = _ap_ips_on_one_label(text)
        if len(ips) != 1:
            continue
        if not visio_composite_stack_label_trusted(text, name, port, ips[0], pm):
            continue
        _commit_ap_visio_ip(
            ap,
            drawn=ips[0],
            from_src="ap_text",
            shape_id=str(ap.get("shape_id") or ap.get("visio_ip_shape_id") or ""),
        )
        ap["visio_ip_read"] = "exact"
        _mark_printed_label_ip(ap, "ip_composite_same_label")


def _sync_same_label_port_stack_ips(rows: list[dict]) -> None:
    """Rule 8: copy IP from full MK-style stack label to short same_label sibling rows."""
    scripts = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from common import _ap_ips_on_one_label

    page_ap: dict[tuple[str, str], list[dict]] = {}
    donors: list[dict] = []
    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        if str(ap.get("pair_method") or "") != "same_label":
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        page_ap.setdefault(key, []).append(ap)
        ips = _ap_ips_on_one_label(str(ap.get("text") or ""))
        if len(ips) != 1:
            continue
        blob = str(ap.get("text") or "")
        if len(blob) < 24:
            continue
        donors.append(ap)

    for key, group in page_ap.items():
        page_donors = [
            d
            for d in donors
            if (str(d.get("source_file") or ""), str(d.get("page") or "")) == key
        ]
        if not page_donors:
            continue
        for ap in group:
            name = str(ap.get("ap_name") or "")
            if not name or not re.search(r"/AP\d", name, re.I):
                continue
            if ap.get("visio_ip"):
                continue
            nn = normalize_name(name)
            match = None
            for donor in page_donors:
                blob = normalize_name(str(donor.get("text") or ""))
                if nn not in blob:
                    continue
                ips = _ap_ips_on_one_label(str(donor.get("text") or ""))
                if len(ips) != 1:
                    continue
                port = clean(str(ap.get("port") or ""))
                dport = clean(str(donor.get("port") or ""))
                if port and dport and port.upper() != dport.upper():
                    continue
                match = (ips[0], donor)
                break
            if not match:
                continue
            ip, donor = match
            hsid = str(donor.get("shape_id") or donor.get("visio_ip_shape_id") or "")
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="ap_text_stack_sync",
                shape_id=hsid or str(ap.get("shape_id") or ""),
            )
            _mark_printed_label_ip(ap, "ip_composite_port_stack_sync")


def _sync_composite_label_shape_ips(rows: list[dict]) -> None:
    """Copy ap_text IP to every AP row sharing the same shape_id (MK-style duplicate names)."""
    from collections import defaultdict

    groups: dict[str, list[dict]] = defaultdict(list)
    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        sid = str(ap.get("shape_id") or "")
        if sid:
            groups[sid].append(ap)

    for group in groups.values():
        if len(group) < 2:
            continue
        donor = next((a for a in group if a.get("visio_ip")), None)
        if not donor:
            _promote_ap_text_ips(group)
            donor = next((a for a in group if a.get("visio_ip")), None)
        if not donor:
            continue
        ip = str(donor.get("visio_ip") or "")
        from_src = str(donor.get("visio_ip_from") or "ap_text_sync")
        hsid = str(donor.get("visio_ip_shape_id") or donor.get("shape_id") or "")
        for ap in group:
            if ap.get("visio_ip"):
                continue
            if str(ap.get("pair_method") or "") != "same_label":
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src=from_src if from_src != "ap_text" else "ap_text_sync",
                shape_id=hsid or str(ap.get("shape_id") or ""),
            )
            _mark_printed_label_ip(ap, "ip_composite_same_label")


def _canonical_ap_name_rank(ap_name: str) -> int:
    """Lower is better for Links export (prefer MK-CSC/.../APn over full stack line as name)."""
    name = str(ap_name or "").strip()
    if not name:
        return 9
    if re.search(r"/AP\d", name, re.I) and len(name) < 64:
        return 0
    if " MU" in name or "/" not in name:
        return 5
    return 3


_CLOSET_BAND_RE = re.compile(r"(C\d+\s*-\s*R\d+)", re.I)


def _closet_band_key(ap: dict) -> str:
    for blob in (ap.get("ap_name"), ap.get("text")):
        match = _CLOSET_BAND_RE.search(str(blob or ""))
        if match:
            return re.sub(r"\s+", "", match.group(1)).upper()
    return ""


def _column_partitions(
    inside: list[dict],
    holders: list[tuple[str, dict]],
) -> list[tuple[list[dict], list[tuple[str, dict]]]]:
    """Horizontal columns inside one dotted / four-line box.

    Closet names (C1-R1 vs C1-R2) win. Otherwise split where AP icons leave
    a wide X gap. IP text is kept with the nearest column.
    """
    from collections import defaultdict

    named: dict[str, list[dict]] = defaultdict(list)
    for ap in inside:
        key = _closet_band_key(ap)
        if key:
            named[key].append(ap)
    groups: list[list[dict]] = []
    if len(named) >= 2:
        groups = list(named.values())
    else:
        ordered = sorted(inside, key=lambda ap: float(ap.get("x") or 0))
        cur = [ordered[0]]
        for ap in ordered[1:]:
            gap = float(ap["x"]) - float(cur[-1]["x"])
            if gap > 0.9:
                groups.append(cur)
                cur = [ap]
            else:
                cur.append(ap)
        groups.append(cur)
    if len(groups) < 2:
        return [(inside, holders)]
    medians = []
    for group in groups:
        xs = [float(ap["x"]) for ap in group if ap.get("x") is not None]
        medians.append(sum(xs) / len(xs) if xs else 0.0)
    by_col: list[list[tuple[str, dict]]] = [[] for _ in groups]
    for item in holders:
        _ip, holder = item
        if holder.get("x") is None:
            continue
        hx = float(holder["x"])
        best = min(range(len(medians)), key=lambda i: abs(hx - medians[i]))
        if abs(hx - medians[best]) <= 1.8:
            by_col[best].append(item)
    return [(groups[i], by_col[i]) for i in range(len(groups)) if groups[i]]


def _holder_for_ap(ap: dict, rows: list[dict]) -> dict | None:
    sid = str(ap.get("visio_ip_shape_id") or "")
    if not sid:
        return None
    for row in rows:
        if str(row.get("shape_id") or "") == sid:
            return row
    return None


def _horizontal_column_ip_reconcile(rows: list[dict], shapes: list[dict]) -> None:
    """Last pass: AP name, port, and client IP stay in one horizontal column.

    Vertical order (port above name above IP) and shape-id only choose among
    holders already in that column. A label in the neighbouring closet cannot
    stay attached. Certified ``ap_text`` IPs are left alone. Ports are not rewritten.
    """
    if not rows or not shapes:
        return
    boxes = _all_enclosure_boxes(shapes)
    aps = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    for box in boxes:
        inside = [ap for ap in aps if _point_in_box(ap["x"], ap["y"], box)]
        if len(inside) < 2:
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        holders = list(
            _holders_in_drawn_client_subnet(rows, page, src, _box_ip_holders(box, rows))
        )
        if len(holders) < 2:
            continue
        width = float(box.get("w") or 0) or 4.0
        slack = max(0.55, min(1.15, width / 8.0))
        parts = _column_partitions(inside, holders)
        if len(parts) < 2 and len(inside) > 6:
            continue
        owned = {
            _ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip") or "")
            for ap in inside
            if ap.get("visio_ip")
        }
        for part_aps, part_holds in parts:
            if not part_holds:
                continue
            for ap in part_aps:
                if _ip_assignment_firm_locked(ap) or str(ap.get("visio_ip_from") or "").startswith(
                    "ap_text"
                ):
                    continue
                holder = _holder_for_ap(ap, rows)
                if not holder or holder.get("x") is None or ap.get("x") is None:
                    continue
                dx = abs(float(holder["x"]) - float(ap["x"]))
                in_part = any(
                    str(h.get("shape_id") or "") == str(holder.get("shape_id") or "")
                    for _ip, h in part_holds
                )
                if in_part and dx <= slack + 0.25:
                    continue
                # Wrong column: only drop the IP when this column still has a free label.
                free = [
                    (ip, h)
                    for ip, h in part_holds
                    if (_ip_canon(ip) or ip) not in owned
                    and abs(float(h["x"]) - float(ap["x"])) <= slack
                ]
                if not free:
                    continue
                canon_now = _ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip") or "")
                _strip_ap_visio_ip(ap, audit="wrong_horizontal_column", force=True)
                if canon_now:
                    owned.discard(canon_now)
        for part_aps, part_holds in parts:
            if not part_holds:
                continue
            # Fill blanks from the same column. Prefer the label directly under the icon.
            for ap in sorted(part_aps, key=lambda a: float(a.get("y") or 0), reverse=True):
                if ap.get("visio_ip") or _ip_assignment_firm_locked(ap):
                    continue
                if not ap.get("port"):
                    continue
                ax, ay = _ap_xy(ap)
                best = None
                best_key = None
                for ip, holder in part_holds:
                    canon = _ip_canon(ip) or ip
                    if canon in owned or holder.get("x") is None:
                        continue
                    dx = abs(float(holder["x"]) - ax)
                    if dx > slack:
                        continue
                    dy = float(holder["y"]) - ay
                    under = -1.6 <= dy <= 0.15
                    if not under and abs(dy) > 1.8:
                        continue
                    gap = 999
                    try:
                        gap = abs(int(str(holder.get("shape_id") or "0")) - int(str(ap.get("shape_id") or "0")))
                    except (TypeError, ValueError):
                        gap = 999
                    # Horizontal distance first; vertical "under the icon" next; shape id last.
                    key = (0 if under else 1, round(dx, 3), 0 if gap <= 40 else 1, abs(dy))
                    if best_key is None or key < best_key:
                        best_key = key
                        best = (ip, holder, canon)
                if not best:
                    continue
                ip, holder, canon = best
                _commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src=str(ap.get("visio_ip_from") or "dotted_box"),
                    shape_id=str(holder.get("shape_id") or ""),
                )
                _ip_flag(ap, "ip_horizontal_column")
                owned.add(canon)
            # Vertical reference inside this column only: if two neighbours
            # have their IP labels crossed in Y, swap them. Shape id is not used.
            stacked = [
                ap
                for ap in part_aps
                if ap.get("visio_ip")
                and not _ip_assignment_firm_locked(ap)
                and not str(ap.get("visio_ip_from") or "").startswith("ap_text")
            ]
            for i in range(len(stacked)):
                for j in range(i + 1, len(stacked)):
                    a, b = stacked[i], stacked[j]
                    ha = _holder_for_ap(a, rows)
                    hb = _holder_for_ap(b, rows)
                    if not ha or not hb or ha.get("y") is None or hb.get("y") is None:
                        continue
                    if abs(float(a.get("x") or 0) - float(b.get("x") or 0)) > slack:
                        continue
                    cur = abs(float(ha["y"]) - float(a["y"])) + abs(float(hb["y"]) - float(b["y"]))
                    swapped = abs(float(hb["y"]) - float(a["y"])) + abs(float(ha["y"]) - float(b["y"]))
                    if swapped + 0.2 >= cur:
                        continue
                    ip_a, ip_b = str(a.get("visio_ip") or ""), str(b.get("visio_ip") or "")
                    sid_a, sid_b = str(ha.get("shape_id") or ""), str(hb.get("shape_id") or "")
                    _commit_ap_visio_ip(a, drawn=ip_b, from_src=str(a.get("visio_ip_from") or "dotted_box"), shape_id=sid_b)
                    _commit_ap_visio_ip(b, drawn=ip_a, from_src=str(b.get("visio_ip_from") or "dotted_box"), shape_id=sid_a)
                    _ip_flag(a, "ip_vertical_stack_swap")
                    _ip_flag(b, "ip_vertical_stack_swap")


def _local_holder_geom(ap: dict, holder: dict) -> tuple[float, float, int] | None:
    """(dx, under_penalty, abs shape gap). None when the label is in another column."""
    if holder.get("x") is None or ap.get("x") is None:
        return None
    # Name position, not the icon anchor. On some pages every AP in a dotted
    # box receives the same enclosure-center anchor, which cannot separate them.
    ax, ay = float(ap["x"]), float(ap["y"])
    hx, hy = float(holder["x"]), float(holder["y"])
    dx = abs(hx - ax)
    if dx > 1.45:
        return None
    dy = hy - ay
    # Visio Y grows upward: the client IP sits just under its own AP name.
    # A label another full row further down belongs to the neighbour.
    if -1.45 <= dy <= 0.30:
        under = 0.0
    elif -2.8 <= dy < -1.45:
        under = 2.0 + abs(dy)
    elif dy > 0.30:
        under = 3.0 + dy
    else:
        under = 2.2 + abs(dy + 1.0)
    try:
        gap = abs(int(str(holder.get("shape_id") or "0")) - int(str(ap.get("shape_id") or "0")))
    except (TypeError, ValueError):
        gap = 30
    return dx, under, gap


def _local_assignment_score(
    aps: list[dict],
    chosen: list[tuple[str, dict]],
) -> tuple[float, int, int] | None:
    """Lower geometry is better. Shape-id gap is reported separately, not added in."""
    geom = 0.0
    gap_sum = 0
    inversions = 0
    packed: list[tuple[int, int]] = []
    for ap, (_ip, holder) in zip(aps, chosen):
        measured = _local_holder_geom(ap, holder)
        if measured is None:
            return None
        dx, under, gap = measured
        geom += dx * 10.0 + under * 6.0
        gap_sum += gap
        packed.append((_visio_shape_id_int(ap.get("shape_id")), _visio_shape_id_int(holder.get("shape_id"))))
    packed.sort(key=lambda pair: pair[0])
    holder_ids = [hid for _aid, hid in packed]
    for i in range(len(holder_ids)):
        for j in range(i + 1, len(holder_ids)):
            if holder_ids[i] and holder_ids[j] and holder_ids[i] > holder_ids[j]:
                inversions += 1
    return geom, gap_sum, inversions


def _repair_local_column_ip_assignment(rows: list[dict], shapes: list[dict]) -> None:
    """1-to-1 IP match inside a local closet neighbourhood.

    Geometry (same column, IP under the AP name) decides. Shape-id order is only
    a tie-break when it removes an inversion and does not worsen geometry.
    Ports and certified label IPs stay put. Neighbouring closets are not mixed.
    """
    from itertools import permutations

    if not rows or not shapes:
        return
    boxes = _all_enclosure_boxes(shapes)
    aps_all = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    for box in boxes:
        box_page = str(box.get("_page") or "")
        box_src = str(box.get("_source") or "")
        inside = [
            ap
            for ap in aps_all
            if (not box_page or str(ap.get("page") or "") == box_page)
            and (not box_src or str(ap.get("source_file") or "") == box_src)
            and _point_in_box(float(ap["x"]), float(ap["y"]), box)
        ]
        if len(inside) < 2:
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        holders = list(
            _holders_in_drawn_client_subnet(rows, page, src, _box_ip_holders(box, rows))
        )
        if len(holders) < 2:
            continue
        holder_by_sid = {str(h.get("shape_id") or ""): (ip, h) for ip, h in holders}
        owned_outside: set[str] = set()
        for ap in aps_all:
            if ap in inside or not ap.get("visio_ip"):
                continue
            if str(ap.get("page") or "") != page or str(ap.get("source_file") or "") != src:
                continue
            owned_outside.add(_ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip")))

        n = len(inside)
        parent = list(range(n))

        def find(i: int) -> int:
            while parent[i] != i:
                parent[i] = parent[parent[i]]
                i = parent[i]
            return i

        def union(i: int, j: int) -> None:
            parent[find(i)] = find(j)

        for i in range(n):
            ci = _closet_band_key(inside[i])
            xi, yi = float(inside[i]["x"]), float(inside[i]["y"])
            for j in range(i + 1, n):
                cj = _closet_band_key(inside[j])
                if ci and cj and ci != cj:
                    continue
                xj, yj = float(inside[j]["x"]), float(inside[j]["y"])
                if abs(xi - xj) <= 2.05 and abs(yi - yj) <= 3.4:
                    union(i, j)

        groups: dict[int, list[dict]] = {}
        for i, ap in enumerate(inside):
            groups.setdefault(find(i), []).append(ap)

        for comp in groups.values():
            if len(comp) < 2 or len(comp) > 6:
                continue
            work = [
                ap
                for ap in comp
                if ap.get("visio_ip")
                and not _ip_assignment_firm_locked(ap)
                and not str(ap.get("visio_ip_from") or "").startswith("ap_text")
            ]
            if len(work) < 2:
                continue
            pool_ids: list[str] = []
            for ap in work:
                sid = str(ap.get("visio_ip_shape_id") or "")
                if sid in holder_by_sid and sid not in pool_ids:
                    pool_ids.append(sid)
            if len(pool_ids) < 2:
                continue
            # Only labels already on this neighbourhood, so a far AP cannot lose its IP.
            pool = [holder_by_sid[sid] for sid in pool_ids if (_ip_canon(holder_by_sid[sid][0]) or holder_by_sid[sid][0]) not in owned_outside]
            if len(pool) < 2 or len(pool) < len(work):
                # Keep a square problem: one current label per AP in the neighbourhood.
                if len(pool) != len(work):
                    continue
            if len(pool) != len(work):
                continue
            current = []
            ok_cur = True
            for ap in work:
                sid = str(ap.get("visio_ip_shape_id") or "")
                if sid not in {str(h.get("shape_id") or "") for _ip, h in pool}:
                    ok_cur = False
                    break
                current.append(holder_by_sid[sid])
            if not ok_cur:
                continue
            cur_score = _local_assignment_score(work, current)
            # A crossed label can sit outside the column band. Treat that as
            # a failed geometry score so a local under-AP assignment can replace it.
            if cur_score is None:
                cur_score = (1_000_000.0, 10_000, 99)
            best = current
            best_score = cur_score
            for perm in permutations(range(len(pool))):
                chosen = [pool[j] for j in perm]
                score = _local_assignment_score(work, chosen)
                if score is None:
                    continue
                geom, gap_sum, inv = score
                bgeom, bgap, binv = best_score
                better_geom = geom + 0.35 < bgeom
                # Shape order may tip a near-tie, and only when it clears an inversion.
                shape_tip = (
                    geom <= bgeom + 0.20
                    and inv < binv
                    and gap_sum + 1 < bgap
                )
                if better_geom or shape_tip:
                    best = chosen
                    best_score = score
            if best is current:
                continue
            changed = False
            for ap, (ip, holder) in zip(work, best):
                sid = str(holder.get("shape_id") or "")
                if sid == str(ap.get("visio_ip_shape_id") or ""):
                    continue
                _commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src=str(ap.get("visio_ip_from") or "dotted_box"),
                    shape_id=sid,
                )
                _ip_flag(ap, "ip_local_column_match")
                ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail') or ''};local_column_match".strip(";")
                changed = True
            if changed:
                _dedupe_ap_ips_in_box(inside, rows)


def _release_firm_ip_lock(ap: dict) -> None:
    if str(ap.get("ip_pair_tier") or "") == "firm":
        ap["ip_pair_tier"] = ""
    if str(ap.get("visio_ip_from") or "") == "enclosure_firm":
        ap["visio_ip_from"] = "dotted_box"


def _name_above_icon(ap: dict, icon: dict) -> bool:
    if ap.get("x") is None or icon.get("x") is None:
        return False
    ax, ay = float(ap["x"]), float(ap["y"])
    ix, iy = float(icon["x"]), float(icon["y"])
    return -0.05 <= (ay - iy) <= 1.70 and abs(ax - ix) <= 1.15


def _ip_directly_under_name_cost(ap: dict, holder: dict) -> float | None:
    if holder.get("x") is None or ap.get("x") is None:
        return None
    ax, ay = float(ap["x"]), float(ap["y"])
    hx, hy = float(holder["x"]), float(holder["y"])
    if abs(hx - ax) > 0.45:
        return None
    if -1.35 <= hy - ay <= -0.12:
        return abs(hx - ax) * 10.0 + abs(hy + 0.45) * 2.0
    return None


def _ip_between_name_and_icon_cost(ap: dict, holder: dict, icon: dict) -> float | None:
    if holder.get("x") is None or ap.get("x") is None:
        return None
    ax, ay = float(ap["x"]), float(ap["y"])
    hx, hy = float(holder["x"]), float(holder["y"])
    ix, iy = float(icon["x"]), float(icon["y"])
    if abs(hx - ax) > 0.55 or abs(hx - ix) > 0.85:
        return None
    # Visio Y grows upward: name above icon => ay > iy; IP between them when iy < hy < ay
    if not (min(iy, ay) - 0.25 <= hy <= max(iy, ay) + 0.15):
        return None
    return abs(hx - ax) * 10.0 + abs(hy - (ay + iy) / 2.0) * 3.0


def _geometry_ip_cost(ap: dict, holder: dict) -> float | None:
    icon = _icon_for_ap(ap)
    if icon is not None and _name_above_icon(ap, icon):
        costs: list[float] = []
        between = _ip_between_name_and_icon_cost(ap, holder, icon)
        if between is not None:
            costs.append(between)
        under = _icon_stack_cost(ap, holder)
        if under is not None:
            costs.append(under)
        if costs:
            return min(costs)
    under_name = _ip_directly_under_name_cost(ap, holder)
    if under_name is not None:
        return under_name
    return _icon_stack_cost(ap, holder)


def _geometry_allows_firm(ap: dict, holder: dict) -> bool:
    cost = _geometry_ip_cost(ap, holder)
    return cost is not None and cost <= 14.0


def _ap_visio_ip_off_client(ap: dict, rows: list[dict]) -> bool:
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    _merged, client = _page_ip_client_context(rows, page, src)
    if not client:
        return False
    pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
    return bool(pfx and pfx not in client)


def _refine_phs_psdc_geometry_ips(rows: list[dict]) -> None:
    """Universal: replace a *provably suspect* enclosure/dotted IP with stack geometry.

    Step-up rule (no site names): a row enters only when its current IP is
    off the page's documented client /24s, or — on an intermingled-subnet
    (strict) page — it shows weaker suspicion signals (shape-ID gap >= 18,
    ip_shape_id_fail, or a blank IP). Rows that passed the earlier voting
    rounds cleanly on a healthy page are never touched.
    (Learned from the PHS-CSC / BPS PSDC cases.)"""
    aps = [
        r
        for r in rows or []
        if r.get("kind") == "ap"
        and r.get("x") is not None
        and r.get("port")
    ]
    if not aps:
        return
    taken: dict[tuple[str, str, str], str] = {}
    for r in rows:
        if r.get("kind") != "ap" or not r.get("visio_ip"):
            continue
        key = (
            str(r.get("source_file") or ""),
            str(r.get("page") or ""),
            _ip_canon(str(r.get("visio_ip") or "")) or "",
        )
        taken[key] = str(r.get("ap_name") or "")

    work = sorted(
        aps,
        key=lambda a: (_visio_shape_id_int(a.get("shape_id")), -float(a.get("y") or 0)),
    )
    for ap in work:
        if str(ap.get("visio_ip_from") or "").startswith("ap_text"):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        strict_page = _is_strict_page_row(ap)
        cur_holder = _holder_for_ap(ap, rows)
        gap = _shape_id_gap_ap_holder(ap, cur_holder)
        off_client = _ap_visio_ip_off_client(ap, rows)
        gap_fix = bool(gap >= 18)
        shape_fail = "ip_shape_id_fail" in str(ap.get("visio_ip_flags") or "")
        # Step-up rule: this refine only re-pairs rows whose current IP is
        # provably suspect (off the page's documented client /24s), or rows
        # on an intermingled-subnet page showing weaker suspicion signals.
        # A row that passed the earlier voting rounds on a healthy page is
        # never touched.
        if not (
            off_client
            or (strict_page and (gap_fix or shape_fail or not ap.get("visio_ip")))
        ):
            continue
        holders = _holders_in_page_client(
            rows, page, src, _page_lone_ip_holders(rows, page, src)
        ) or _page_lone_ip_holders(rows, page, src)
        if not holders:
            continue
        cur_cost = _geometry_ip_cost(ap, cur_holder) if cur_holder else None
        geom_cap = 22.0 if off_client else 14.0
        candidates: list[tuple[float, int, str, dict]] = []
        for ip, holder in holders:
            cost = _geometry_ip_cost(ap, holder)
            if cost is None or cost > geom_cap:
                continue
            canon = _ip_canon(ip) or ip
            tkey = (src, page, canon)
            owner = taken.get(tkey)
            if (
                owner
                and owner != str(ap.get("ap_name") or "")
                and not (off_client or gap_fix)
            ):
                continue
            hgap = _shape_id_gap_ap_holder(ap, holder)
            candidates.append((cost, hgap, ip, holder))
        if not candidates and off_client:
            for ip, holder in holders:
                hgap = _shape_id_gap_ap_holder(ap, holder)
                if hgap > 30:
                    continue
                cost = _geometry_ip_cost(ap, holder) or 30.0
                candidates.append((cost, hgap, ip, holder))
        if not candidates:
            if off_client and str(ap.get("visio_ip_from") or "") == "enclosure_firm":
                _release_firm_ip_lock(ap)
                _strip_ap_visio_ip(ap, audit="off_client_firm_strip", force=True)
                _ip_flag(ap, "ip_site_geometry_refine")
            continue
        if gap_fix:
            cost, _hg, ip, holder = min(candidates, key=lambda t: (t[1], t[0]))
        else:
            cost, _hg, ip, holder = min(candidates, key=lambda t: (t[0], t[1]))
        replace = False
        if not ap.get("visio_ip"):
            replace = True
        elif off_client:
            replace = True
        elif str(ap.get("visio_ip_from") or "") == "enclosure_firm":
            replace = cur_cost is None or cost + 0.25 < (cur_cost or 999.0)
        elif gap_fix or shape_fail:
            replace = (
                (_ip_canon(str(ap.get("visio_ip") or "")) or "")
                != (_ip_canon(ip) or ip)
                or cur_cost is None
                or cost + 1.5 < (cur_cost or 999.0)
            )
        elif (_ip_canon(str(ap.get("visio_ip") or "")) or "") != (_ip_canon(ip) or ip):
            if cur_cost is None or cost + 2.0 < (cur_cost or 999.0):
                replace = True
        if not replace:
            continue
        _release_firm_ip_lock(ap)
        icon = _icon_for_ap(ap)
        use_icon = bool(icon) and _name_above_icon(ap, icon)
        between = (
            use_icon
            and _ip_between_name_and_icon_cost(ap, holder, icon) is not None
            and _ip_between_name_and_icon_cost(ap, holder, icon) <= (_icon_stack_cost(ap, holder) or 99)
        )
        from_src = "icon_stack" if between else ("icon_stack" if use_icon else "under_ap")
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src=from_src,
            shape_id=str(holder.get("shape_id") or ""),
        )
        _ip_flag(ap, "ip_site_geometry_refine")
        canon = _ip_canon(ip) or ip
        taken[(src, page, canon)] = str(ap.get("ap_name") or "")

    _multi_ap_box_all_or_none_client_ips(rows)


def _name_icon_gap_ip(
    ap: dict,
    column_aps: list[dict],
    holders: list[tuple[str, dict]],
    taken: set[str],
) -> tuple[str, dict] | None:
    """Lone IPv4 between this AP name and its icon.

    When an icon is under the name, the IP must sit in that vertical gap.
    When the drawing has no separate icon shape, the same stack is the lone
    IPv4 tucked under the name and above the next AP name in the column.
    """
    if ap.get("x") is None or ap.get("y") is None:
        return None
    ax, ay = float(ap["x"]), float(ap["y"])
    icon = _icon_for_ap(ap)
    best: tuple[float, str, dict] | None = None
    if icon is not None and _name_above_icon(ap, icon):
        for ip, holder in holders:
            canon = _ip_canon(ip) or ip
            if canon in taken:
                continue
            cost = _ip_between_name_and_icon_cost(ap, holder, icon)
            if cost is None:
                continue
            if best is None or cost < best[0]:
                best = (cost, ip, holder)
        if best is None:
            return None
        return best[1], best[2]
    below = [
        other
        for other in column_aps
        if other is not ap
        and other.get("x") is not None
        and abs(float(other["x"]) - ax) <= 0.70
        and float(other["y"]) < ay - 0.05
    ]
    y_floor = max((float(other["y"]) for other in below), default=ay - 0.70)
    for ip, holder in holders:
        if holder.get("x") is None or holder.get("y") is None:
            continue
        canon = _ip_canon(ip) or ip
        if canon in taken:
            continue
        hx, hy = float(holder["x"]), float(holder["y"])
        gap = ay - hy
        if abs(hx - ax) > 0.55 or not (0.05 <= gap <= 0.55):
            continue
        if hy <= y_floor + 0.04:
            continue
        score = abs(hx - ax) * 8.0 + gap
        if best is None or score < best[0]:
            best = (score, ip, holder)
    if best is None:
        return None
    return best[1], best[2]


def _assign_name_icon_gap_ips(rows: list[dict]) -> None:
    """Pair each AP with the client IP between its name and its icon."""
    aps = [
        r
        for r in rows or []
        if r.get("kind") == "ap"
        and r.get("x") is not None
        and r.get("y") is not None
        and r.get("port")
        and not str(r.get("visio_ip_from") or "").startswith("ap_text")
    ]
    if not aps:
        return
    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in aps:
        by_page.setdefault(
            (str(ap.get("source_file") or ""), str(ap.get("page") or "")),
            [],
        ).append(ap)
    for (src, page), group in by_page.items():
        holders = _page_lone_ip_holders(rows, page, src)
        if not holders:
            continue
        ordered = sorted(group, key=lambda a: -float(a["y"]))
        taken: set[str] = set()
        for ap in ordered:
            found = _name_icon_gap_ip(ap, ordered, holders, taken)
            if not found:
                continue
            ip, holder = found
            canon = _ip_canon(ip) or ip
            cur = _ip_canon(str(ap.get("visio_ip") or "")) or ""
            if cur == canon and _shape_ids_equal(
                ap.get("visio_ip_shape_id"), holder.get("shape_id")
            ):
                taken.add(canon)
                continue
            _release_firm_ip_lock(ap)
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="name_icon_gap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_name_icon_gap")
            taken.add(canon)
            for other in rows:
                if other is ap or other.get("kind") != "ap":
                    continue
                if str(other.get("page") or "") != page:
                    continue
                if str(other.get("source_file") or "") != src:
                    continue
                if (_ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
                    continue
                if str(other.get("visio_ip_from") or "").startswith("ap_text"):
                    continue
                _release_firm_ip_lock(other)
                _strip_ap_visio_ip(other, audit="name_icon_gap_taken", force=True)


def _multi_ap_box_all_or_none_client_ips(rows: list[dict]) -> None:
    """APs drawn together inside one multi-AP enclosure: their IPs should all
    sit on the page's client /24s, or none should — a mixed result means the
    geometry guessed wrong for the whole group, so blank them all for a
    person. Universal structural rule (learned from the PHS-CSC AP4-6 case;
    no site names, no hardcoded IPs). Groups where any member's IP is written
    on the AP label itself (ap_text) are trusted and skipped."""
    by_page: dict[tuple[str, str], list[dict]] = {}
    for r in rows or []:
        if r.get("kind") == "ap" and r.get("x") is not None:
            key = (str(r.get("source_file") or ""), str(r.get("page") or ""))
            by_page.setdefault(key, []).append(r)
    for (src, page), aps in by_page.items():
        boxes = PAGE_ENCLOSURE_BOXES.get((src, page)) or []
        if not boxes:
            continue
        _merged, client = _page_ip_client_context(rows, page, src)
        if not client:
            continue
        for box in boxes:
            members = [
                ap
                for ap in aps
                if _point_in_box(float(ap["x"]), float(ap["y"]), box)
            ]
            if len(members) < 2:
                continue
            if any(
                str(ap.get("visio_ip_from") or "") == "ap_text" for ap in members
            ):
                continue

            def _on_client(ap: dict) -> bool:
                ip = str(ap.get("visio_ip") or "")
                if not ip:
                    return False
                pfx = _ip_prefix24(ip)
                return bool(pfx and pfx in client)

            filled = sum(1 for ap in members if _on_client(ap))
            if filled in {0, len(members)}:
                continue
            for ap in members:
                if ap.get("visio_ip"):
                    _release_firm_ip_lock(ap)
                    _strip_ap_visio_ip(
                        ap, audit="multi_ap_box_all_or_none", force=True
                    )
                    _ip_flag(ap, "ip_multi_ap_box_all_or_none")


def _icon_for_ap(ap: dict) -> dict | None:
    """Nearest AP icon to this name label, when one was cached at read time."""
    key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
    symbols = PAGE_DEVICE_SYMBOLS.get(key) or []
    if ap.get("x") is None or not symbols:
        return None
    ax, ay = float(ap["x"]), float(ap["y"])
    best: dict | None = None
    best_rank: tuple[float, float] | None = None
    for sym in symbols:
        dx = abs(float(sym["x"]) - ax)
        dy = abs(float(sym["y"]) - ay)
        if dx > 1.20 or dy > 1.60:
            continue
        rank = (dy, dx)
        if best_rank is None or rank < best_rank:
            best_rank = rank
            best = sym
    return best


def _icon_stack_cost(ap: dict, holder: dict) -> float | None:
    """Cost of giving this AP that IP label.

    When the AP name sits above its icon, the client IP is the nearest lone
    label below that icon in the same column. Otherwise fall back to the
    name-column geometry already used by local repair. Shape id is not scored.
    """
    if holder.get("x") is None or ap.get("x") is None:
        return None
    ax, ay = float(ap["x"]), float(ap["y"])
    hx, hy = float(holder["x"]), float(holder["y"])
    icon = _icon_for_ap(ap)
    if icon is not None:
        ix, iy = float(icon["x"]), float(icon["y"])
        name_above = -0.05 <= (ay - iy) <= 1.70 and abs(ax - ix) <= 1.15
        if name_above:
            dx = abs(hx - ix)
            dy = hy - iy
            if dx > 0.85:
                return None
            # Visio Y grows upward, so a label under the icon has a negative dy.
            if -1.55 <= dy <= -0.02:
                return dx * 10.0 + abs(dy + 0.45) * 2.0
            if -2.6 <= dy < -1.55:
                return dx * 10.0 + 8.0 + abs(dy)
            return dx * 10.0 + 14.0 + abs(dy)
    measured = _local_holder_geom(ap, holder)
    if measured is None:
        return None
    dx, under, _gap = measured
    return dx * 10.0 + under * 6.0


def _snatch_box_needs_repair(inside: list[dict]) -> bool:
    """True when this enclosure still has a blank, a duplicate, or a snatch flag."""
    seen: set[str] = set()
    for ap in inside:
        flags = " ".join(str(part) for part in (ap.get("_visio_ip_flags_extra") or []))
        flags = f"{flags} {ap.get('visio_ip_flags') or ''} {ap.get('glue_audit') or ''}"
        if any(
            token in flags
            for token in (
                "ip_unread_crowded_box",
                "ip_duplicate_page",
                "ip_shape_snatch_risk",
                "ip_box_duplicate",
                "ip_already_claimed",
            )
        ):
            return True
        ip = _ip_canon(str(ap.get("visio_ip") or "")) or ""
        if not ip:
            if ap.get("port"):
                return True
            continue
        if ip in seen:
            return True
        seen.add(ip)
    return False


def _reconcile_icon_snatch_ips(rows: list[dict], shapes: list[dict]) -> None:
    """Re-pair IPs inside a conflicted enclosure.

    Composite ``ap_text`` and firm enclosure rows stay put. Everyone else in a
    snatch / blank / duplicate group is matched 1-to-1: icon-under-name first,
    then the existing column geometry. Shape id only breaks a tie.
    """
    from itertools import permutations

    if not rows or not shapes:
        return
    boxes = _all_enclosure_boxes(shapes)
    aps_all = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    for box in boxes:
        box_page = str(box.get("_page") or "")
        box_src = str(box.get("_source") or "")
        inside = [
            ap
            for ap in aps_all
            if (not box_page or str(ap.get("page") or "") == box_page)
            and (not box_src or str(ap.get("source_file") or "") == box_src)
            and _point_in_box(float(ap["x"]), float(ap["y"]), box)
        ]
        if len(inside) < 2 or not _snatch_box_needs_repair(inside):
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        holders = list(
            _holders_in_drawn_client_subnet(rows, page, src, _box_ip_holders(box, rows))
        )
        if len(holders) < 2:
            continue
        holder_by_sid = {str(h.get("shape_id") or ""): (ip, h) for ip, h in holders}
        locked_ips: set[str] = set()
        for ap in inside:
            if not ap.get("visio_ip"):
                continue
            if _ip_assignment_firm_locked(ap) or str(ap.get("visio_ip_from") or "").startswith(
                "ap_text"
            ):
                locked_ips.add(_ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip")))

        n = len(inside)
        parent = list(range(n))

        def find(i: int) -> int:
            while parent[i] != i:
                parent[i] = parent[parent[i]]
                i = parent[i]
            return i

        def union(i: int, j: int) -> None:
            parent[find(i)] = find(j)

        for i in range(n):
            if _ip_assignment_firm_locked(inside[i]) or str(
                inside[i].get("visio_ip_from") or ""
            ).startswith("ap_text"):
                continue
            xi, yi = float(inside[i]["x"]), float(inside[i]["y"])
            for j in range(i + 1, n):
                if _ip_assignment_firm_locked(inside[j]) or str(
                    inside[j].get("visio_ip_from") or ""
                ).startswith("ap_text"):
                    continue
                xj, yj = float(inside[j]["x"]), float(inside[j]["y"])
                if abs(xi - xj) <= 2.05 and abs(yi - yj) <= 3.4:
                    union(i, j)

        groups: dict[int, list[dict]] = {}
        for i, ap in enumerate(inside):
            if _ip_assignment_firm_locked(ap) or str(ap.get("visio_ip_from") or "").startswith(
                "ap_text"
            ):
                continue
            groups.setdefault(find(i), []).append(ap)

        for comp in groups.values():
            work = [ap for ap in comp if ap.get("port") or ap.get("visio_ip")]
            if len(work) < 2 or len(work) > 6:
                continue
            work_ids = {id(ap) for ap in work}
            owned_outside: set[str] = set()
            for ap in aps_all:
                if id(ap) in work_ids or not ap.get("visio_ip"):
                    continue
                if str(ap.get("page") or "") != page or str(ap.get("source_file") or "") != src:
                    continue
                owned_outside.add(_ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip")))
            pool: list[tuple[str, dict]] = []
            seen_sid: set[str] = set()
            for ip, holder in holders:
                sid = str(holder.get("shape_id") or "")
                canon = _ip_canon(ip) or ip
                if not sid or sid in seen_sid or canon in locked_ips or canon in owned_outside:
                    continue
                if not any(_icon_stack_cost(ap, holder) is not None for ap in work):
                    continue
                pool.append((ip, holder))
                seen_sid.add(sid)
            if len(pool) < 2:
                continue
            # Square the pool to the neighbourhood: keep labels already on it,
            # then the closest free labels, and drop the rest.
            on_work = {
                str(ap.get("visio_ip_shape_id") or "")
                for ap in work
                if str(ap.get("visio_ip_shape_id") or "") in holder_by_sid
            }
            preferred = [item for item in pool if str(item[1].get("shape_id") or "") in on_work]
            free = [item for item in pool if str(item[1].get("shape_id") or "") not in on_work]

            def _near(item: tuple[str, dict]) -> float:
                holder = item[1]
                return min(
                    abs(float(holder["x"]) - float(ap["x"])) + abs(float(holder["y"]) - float(ap["y"]))
                    for ap in work
                )

            free.sort(key=_near)
            pool = preferred + free
            if len(pool) > len(work):
                pool = pool[: len(work)]
            if len(pool) != len(work):
                continue

            def _total(chosen: list[tuple[str, dict]]) -> tuple[float, int] | None:
                cost = 0.0
                gap_sum = 0
                for ap, (_ip, holder) in zip(work, chosen):
                    part = _icon_stack_cost(ap, holder)
                    if part is None:
                        return None
                    cost += part
                    gap_sum += abs(
                        _visio_shape_id_int(holder.get("shape_id"))
                        - _visio_shape_id_int(ap.get("shape_id"))
                    )
                return cost, gap_sum

            current: list[tuple[str, dict]] = []
            current_ok = True
            for ap in work:
                sid = str(ap.get("visio_ip_shape_id") or "")
                if sid not in {str(h.get("shape_id") or "") for _ip, h in pool}:
                    current_ok = False
                    break
                current.append(holder_by_sid[sid])
            cur_score = _total(current) if current_ok else None
            if cur_score is None:
                cur_score = (1_000_000.0, 10_000)
            best = current if current_ok else None
            best_score = cur_score
            for perm in permutations(range(len(pool))):
                chosen = [pool[j] for j in perm]
                score = _total(chosen)
                if score is None:
                    continue
                cost, gap_sum = score
                bcost, bgap = best_score
                better = cost + 0.35 < bcost
                tie = cost <= bcost + 0.20 and gap_sum + 1 < bgap
                if best is None or better or tie:
                    best = chosen
                    best_score = score
            if not best or best is current:
                continue
            conflicted = _snatch_box_needs_repair(work)
            if not conflicted and best_score[0] + 1.5 >= cur_score[0]:
                continue
            for ap, (ip, holder) in zip(work, best):
                sid = str(holder.get("shape_id") or "")
                if sid == str(ap.get("visio_ip_shape_id") or "") and str(ap.get("visio_ip") or ""):
                    continue
                _commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src="icon_stack" if _icon_for_ap(ap) else str(ap.get("visio_ip_from") or "dotted_box"),
                    shape_id=sid,
                )
                _ip_flag(ap, "ip_icon_stack")
                ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail') or ''};icon_stack".strip(";")

        taken_now = {
            _ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip") or "")
            for ap in aps_all
            if ap.get("visio_ip")
            and str(ap.get("page") or "") == page
            and str(ap.get("source_file") or "") == src
        }
        for ap in inside:
            if ap.get("visio_ip") or _ip_assignment_firm_locked(ap):
                continue
            if str(ap.get("visio_ip_from") or "").startswith("ap_text"):
                continue
            if not ap.get("port"):
                continue
            best_one: tuple[float, str, dict] | None = None
            for ip, holder in holders:
                canon = _ip_canon(ip) or ip
                if canon in taken_now or canon in locked_ips:
                    continue
                cost = _icon_stack_cost(ap, holder)
                if cost is None:
                    continue
                if best_one is None or cost < best_one[0]:
                    best_one = (cost, ip, holder)
            if best_one is None or best_one[0] > 18.0:
                continue
            _ip, _holder = best_one[1], best_one[2]
            _commit_ap_visio_ip(
                ap,
                drawn=_ip,
                from_src="icon_stack" if _icon_for_ap(ap) else "under_ap",
                shape_id=str(_holder.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_icon_stack")
            taken_now.add(_ip_canon(_ip) or _ip)


def _enforce_multi_ap_box_ip_rules(rows: list[dict], shapes: list[dict]) -> None:
    """Rules 1–4: monotone, inversion fix, unique IP, small-N optimal — per dotted box."""
    from visio_enclosure_ip import is_firm_ap_ip
    from visio_tripod_vote import build_ip_election_context

    if not rows or not shapes:
        return
    boxes = _all_enclosure_boxes(shapes)
    aps = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}

    for box in boxes:
        inside = [ap for ap in aps if _point_in_box(ap["x"], ap["y"], box)]
        if len(inside) < 2:
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        holders = _holders_in_drawn_client_subnet(
            rows, page, src, _box_ip_holders(box, rows)
        )
        if len(holders) < 2:
            continue
        free = [
            ap
            for ap in inside
            if not _ip_assignment_firm_locked(ap)
            and not str(ap.get("visio_ip_from") or "").startswith("ap_text")
            and str(ap.get("pair_method") or "") != "same_label"
        ]
        if len(free) < 2:
            continue

        _dedupe_ap_ips_in_box(inside, rows)

        inv = _box_shape_id_inversion_count(inside)
        dup = bool(_box_duplicate_ip_groups(inside))
        bad_gap = any(
            _shape_id_gap_ap_holder(ap, by_shape.get(str(ap.get("visio_ip_shape_id") or ""))) > 6
            for ap in inside
            if ap.get("visio_ip")
        )

        mono_ap = inside
        if len(inside) == len(holders):
            mono_ap = inside
        elif len(free) == len(holders):
            mono_ap = free
        if len(mono_ap) == len(holders) and len(holders) <= _MULTI_AP_OPTIMAL_MAX_AP and (
            inv >= 1 or dup or bad_gap or any(not ap.get("visio_ip") for ap in inside)
        ):
            if _apply_box_shape_id_monotone_match(
                mono_ap, holders, rows, shapes, box, fix_inversion=True
            ):
                _dedupe_ap_ips_in_box(inside, rows)
                continue

        if _apply_box_shape_id_monotone_match(
            inside, holders, rows, shapes, box, fix_inversion=True
        ):
            _dedupe_ap_ips_in_box(inside, rows)
            continue

        if len(inside) == 2:
            ranked = sorted(inside, key=lambda ap: _visio_shape_id_int(ap.get("shape_id")))
            if _swap_crossed_ap_ip_pair(ranked[0], ranked[1]):
                _dedupe_ap_ips_in_box(inside, rows)
                continue

        if not (dup or inv >= 1 or bad_gap):
            continue

        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(free) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 1
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes,
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        optimal = _assign_multi_ap_box_ips_optimal(
            free[: _MULTI_AP_OPTIMAL_MAX_AP],
            holders[: _MULTI_AP_OPTIMAL_MAX_HOLD],
            ctx,
            multi_holder=multi_holder,
        )
        if optimal:
            for ap, ip, holder, n_pass, detail in optimal:
                if not ip or _ip_assignment_firm_locked(ap):
                    continue
                _commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src=str(ap.get("visio_ip_from") or "dotted_box"),
                    shape_id=str(holder.get("shape_id") or ""),
                )
                ap["ip_vote_pass"] = n_pass
                ap["ip_vote_detail"] = f"{detail};box_rules_optimal"
                _ip_flag(ap, "ip_box_rules_optimal")
        _dedupe_ap_ips_in_box(inside, rows)


def _apply_box_shape_id_monotone_match(
    inside: list[dict],
    holders: list[tuple[str, dict]],
    rows: list[dict],
    shapes: list[dict],
    box: dict,
    *,
    fix_inversion: bool = False,
) -> bool:
    """Match N APs to N in-box IP shapes by Visio shape ID (horizontal band + Y tie-break)."""
    from visio_tripod_vote import build_ip_election_context, vote_ip_holder

    if len(inside) < 2 or len(holders) < 2:
        return False
    # Twin closets (C1-R1 | C1-R2) are side by side. Shape-id order is not
    # left-to-right, so zipping IDs swaps neighbours such as SSP AP2 .3/.4.
    closets = {_closet_band_key(ap) for ap in inside if _closet_band_key(ap)}
    if len(closets) >= 2:
        return False

    work = [ap for ap in inside if not _ip_assignment_firm_locked(ap)]
    if len(work) < 2:
        return False
    hold_work = list(holders)
    if len(hold_work) == 2:
        ip_to_holder = {
            _ip_canon(ip) or ip: (ip, h) for ip, h in hold_work
        }
        tied: list[dict] = []
        for ap in inside:
            canon = _ip_canon(str(ap.get("visio_ip") or ""))
            if canon in ip_to_holder:
                tied.append(ap)
        if len(tied) == 2:
            work = tied
            hold_work = list(holders)
        elif len(work) > 2 and len(hold_work) == 2:
            work = sorted(
                inside,
                key=lambda ap: (_visio_shape_id_int(ap.get("shape_id")), float(ap.get("y") or 0)),
            )[:2]
    if len(hold_work) != len(work):
        n = min(len(work), len(hold_work), _MULTI_AP_OPTIMAL_MAX_AP)
        work = sorted(
            work,
            key=lambda ap: (_visio_shape_id_int(ap.get("shape_id")), float(ap.get("y") or 0)),
        )[:n]
        hold_work = sorted(
            hold_work,
            key=lambda t: (_visio_shape_id_int(t[1].get("shape_id")), float(t[1].get("y") or 0)),
        )[:n]
        if len(work) < 2 or len(hold_work) < 2:
            return False

    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}
    cur_gap = sum(
        _shape_id_gap_ap_holder(ap, by_shape.get(str(ap.get("visio_ip_shape_id") or "")))
        for ap in work
    )
    inv = _box_shape_id_inversion_count(work)
    dup = bool(_box_duplicate_ip_groups(work))
    if inv < 1 and not dup and cur_gap <= len(work) * 3 and not fix_inversion:
        return False

    page = str(work[0].get("page") or "")
    src = str(work[0].get("source_file") or "")
    segment_prefixes, client = _page_ip_client_context(rows, page, src)
    holder_pfx = {_ip_prefix24(ip) for ip, _ in hold_work if _ip_prefix24(ip)}
    multi_holder = len(holder_pfx) >= 1
    ctx = build_ip_election_context(
        rows=rows,
        shapes=shapes or [],
        box=box,
        inside=work,
        page=page,
        source_file=src,
        segment_prefixes=set(segment_prefixes),
        client_prefixes=client,
        multi_holder=multi_holder,
        helpers=_tripod_vote_helpers(),
        ctn_fill_all=True,
        review_relax=True,
    )
    aps_sorted = sorted(
        work,
        key=lambda ap: (_visio_shape_id_int(ap.get("shape_id")), float(ap.get("y") or 0)),
    )
    hold_sorted = sorted(
        hold_work,
        key=lambda t: (_visio_shape_id_int(t[1].get("shape_id")), float(t[1].get("y") or 0)),
    )
    if len(hold_sorted) > len(aps_sorted):
        hold_sorted = hold_sorted[: len(aps_sorted)]
    if len(aps_sorted) > len(hold_sorted):
        aps_sorted = aps_sorted[: len(hold_sorted)]
    pairs: list[tuple[dict, str, dict, int]] = []
    shape_strong = True
    for ap, (ip, holder) in zip(aps_sorted, hold_sorted):
        gap = _shape_id_gap_ap_holder(ap, holder)
        if gap > 6:
            shape_strong = False
        n_pass, _, _ = vote_ip_holder(ap, ip, holder, ctx)
        min_pass = 4 if (inv >= 1 or gap <= 5) else 5
        if n_pass < min_pass and not (inv >= 1 and gap <= 5):
            if not (inv >= 1 and len(aps_sorted) == 2 and gap <= 8):
                return False
        pairs.append((ap, ip, holder, n_pass))
    new_gap = sum(_shape_id_gap_ap_holder(ap, holder) for ap, _, holder, _ in pairs)
    if inv >= 1:
        if new_gap > cur_gap and not dup:
            return False
    elif new_gap >= cur_gap and not dup:
        return False
    elif inv < 1 and not dup and not shape_strong:
        return False
    for ap, ip, holder, n_pass in pairs:
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src=str(ap.get("visio_ip_from") or "dotted_box"),
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail') or ''};box_shape_monotone".strip(";")
        _ip_flag(ap, "ip_box_shape_monotone")
    return True


def _fix_page_shape_id_crossings(rows: list[dict], shapes: list[dict]) -> None:
    """Correct swapped client IPs among a few APs on one page /24 (not only one enclosure)."""
    from collections import defaultdict

    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("x") is None or not ap.get("visio_ip"):
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    for (src, page), aps in by_page.items():
        holders_all = _page_lone_ip_holders(rows, page, src)
        by_subnet: dict[str, list[dict]] = defaultdict(list)
        for ap in aps:
            pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
            if pfx:
                by_subnet[pfx].append(ap)
        for pfx, group in by_subnet.items():
            if len(group) < 2:
                continue
            pair = _inverted_ap_pair(group)
            if len(pair) != 2:
                continue
            sub_h = [(ip, h) for ip, h in holders_all if _ip_prefix24(ip) == pfx]
            if len(sub_h) < 2:
                continue
            if _box_shape_id_inversion_count(pair) < 1:
                continue
            _apply_box_shape_id_monotone_match(
                pair, sub_h, rows, shapes, _page_vote_box(pair[0], rows), fix_inversion=True
            )


def _finalize_enclosure_box_ips(rows: list[dict], shapes: list[dict]) -> None:
    """Re-run optimal holder matching when a dotted box still has swaps or duplicate IPs."""
    from visio_enclosure_ip import is_firm_ap_ip
    from visio_tripod_vote import build_ip_election_context

    if not rows or not shapes:
        return
    boxes = _all_enclosure_boxes(shapes)
    aps = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}
    for box in boxes:
        inside = [ap for ap in aps if _point_in_box(ap["x"], ap["y"], box)]
        if len(inside) < 2:
            continue
        holders = _holders_in_drawn_client_subnet(
            rows,
            str(inside[0].get("page") or ""),
            str(inside[0].get("source_file") or ""),
            _box_ip_holders(box, rows),
        )
        if len(holders) < 2:
            continue
        if _apply_box_shape_id_monotone_match(
            inside, holders, rows, shapes, box, fix_inversion=True
        ):
            continue
        if len(inside) == 2:
            ranked = sorted(inside, key=lambda ap: _visio_shape_id_int(ap.get("shape_id")))
            if _swap_crossed_ap_ip_pair(ranked[0], ranked[1]):
                continue
        inv = _box_shape_id_inversion_count(inside)
        canon_ips = [
            _ip_canon(str(ap.get("visio_ip") or ""))
            for ap in inside
            if ap.get("visio_ip")
        ]
        dup = len(canon_ips) != len(set(c for c in canon_ips if c))
        bad_gap = inv >= 1
        for ap in inside:
            if not ap.get("visio_ip"):
                bad_gap = True
                break
            holder = by_shape.get(str(ap.get("visio_ip_shape_id") or ""))
            if _shape_id_gap_ap_holder(ap, holder) > 6:
                bad_gap = True
                break
        if not dup and not bad_gap:
            continue
        free = [
            ap
            for ap in inside
            if not (
                is_firm_ap_ip(ap)
                and str(ap.get("visio_ip_from") or "") in {"ap_text", "enclosure_firm"}
            )
        ]
        if len(free) < 2:
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(free) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 1
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes,
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        optimal = _assign_multi_ap_box_ips_optimal(
            free, holders, ctx, multi_holder=multi_holder
        )
        if not optimal:
            continue
        for ap, ip, holder, n_pass, detail in optimal:
            if not ip:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src=str(ap.get("visio_ip_from") or "dotted_box"),
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = f"{detail};box_finalize_optimal"
            _ip_flag(ap, "ip_box_finalize_optimal")


def _page_lone_ip_holders(
    rows: list[dict], page: str, source_file: str
) -> list[tuple[str, dict]]:
    holders: list[tuple[str, dict]] = []
    for row in rows or []:
        if row.get("kind") == "ap" or row.get("x") is None:
            continue
        if str(row.get("page") or "") != page:
            continue
        if source_file and str(row.get("source_file") or "") != source_file:
            continue
        ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
            str(row.get("text") or "")
        )
        if ip:
            holders.append((ip, row))
    return holders


def _finalize_page_duplicate_ip_columns(rows: list[dict], shapes: list[dict]) -> None:
    """Page-level optimal matching when duplicate IPs or poor shape-id bands remain."""
    from visio_tripod_vote import build_ip_election_context

    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("x") is None:
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}

    for (src, page), aps in by_page.items():
        holders = _page_lone_ip_holders(rows, page, src)
        if len(holders) < 2:
            continue
        by_ip: dict[str, list[dict]] = {}
        for ap in aps:
            canon = _ip_canon(str(ap.get("visio_ip") or ""))
            if canon:
                by_ip.setdefault(canon, []).append(ap)
        need: list[dict] = []
        for group in by_ip.values():
            if len(group) > 1:
                need.extend(group)
        need = list({id(a): a for a in need}.values())
        if len(need) < 2:
            continue
        if len(need) > _MULTI_AP_OPTIMAL_MAX_AP:
            need = sorted(
                need,
                key=lambda r: _ap_ip_ownership_rank(r, rows),
                reverse=True,
            )[:_MULTI_AP_OPTIMAL_MAX_AP]
        subnet = _ip_prefix24(str(need[0].get("visio_ip") or ""))
        if not subnet:
            continue
        sub_holders = [(ip, h) for ip, h in holders if _ip_prefix24(ip) == subnet]
        if len(sub_holders) < 2:
            continue
        if len(sub_holders) > _MULTI_AP_OPTIMAL_MAX_HOLD:
            sub_holders = sub_holders[:_MULTI_AP_OPTIMAL_MAX_HOLD]
        free = [ap for ap in need if not _ip_assignment_firm_locked(ap)]
        if len(free) < 2:
            continue
        if any(len(g) > 1 for g in by_ip.values() if any(ap in g for ap in free)):
            for ap in free:
                _strip_ap_visio_ip(ap, audit="page_column_reset", force=True)
        segment_prefixes, client = _page_ip_client_context(rows, page, src)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=_page_vote_box(free[0], rows),
            inside=aps,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=True,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
            review_relax=True,
        )
        optimal = _assign_multi_ap_box_ips_optimal(
            free, sub_holders, ctx, multi_holder=True
        )
        if not optimal:
            continue
        for ap, ip, holder, n_pass, detail in optimal:
            if not ip:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src=str(ap.get("visio_ip_from") or "dotted_box"),
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = f"{detail};page_column_optimal"
            _ip_flag(ap, "ip_page_column_optimal")


def _sheet_key(row: dict) -> tuple[str, str]:
    return (
        str(row.get("page") or row.get("_page") or ""),
        str(row.get("source_file") or row.get("_source") or ""),
    )


def _same_sheet(a: dict, b: dict) -> bool:
    """Same Visio file and page. Missing tags do not reject a per-page pass."""
    a_page = str(a.get("page") or a.get("_page") or "")
    b_page = str(b.get("page") or b.get("_page") or "")
    a_file = str(a.get("source_file") or a.get("_source") or "")
    b_file = str(b.get("source_file") or b.get("_source") or "")
    if a_page and b_page and a_page != b_page:
        return False
    if a_file and b_file and a_file != b_file:
        return False
    return True


def _page_writes_ip(ap: dict, rows: list[dict], ip: str) -> bool:
    """True when this page's text contains the address, including a multi-IP line."""
    canon = _ip_canon(ip) or ip
    if not canon:
        return False
    for row in rows or []:
        if not _same_sheet(ap, row):
            continue
        text = str(row.get("text") or "")
        if _shape_carries_ip(text, ip):
            return True
        for token in IP_ADDR_RE.findall(text):
            if (_ip_canon(token) or token) == canon:
                return True
        glued = _repair_glued_ipv4(text)
        if glued and (_ip_canon(glued) or glued) == canon:
            return True
        if canon in text.replace(" ", ""):
            return True
    return False


def _second_pass_column_ips(rows: list[dict]) -> None:
    """Second pass for a blank AP with an address still drawn under its name.

    The first pass can leave that address on another sheet that writes the
    same numbers. This pass gives it to the blank AP when this AP is the
    closest name above the text on this sheet. An AP already holding it on
    this same sheet keeps it.
    """
    aps = [row for row in rows or [] if row.get("kind") == "ap" and row.get("x") is not None]
    holders: list[tuple[str, dict]] = []
    for row in rows or []:
        if row.get("kind") == "ap" or row.get("x") is None:
            continue
        text = str(row.get("text") or "")
        drawn = _lone_box_ipv4(text) or _repair_glued_ipv4(text)
        if drawn:
            holders.append((drawn, row))
    for ap in aps:
        if ap.get("visio_ip"):
            continue
        best: tuple[float, str, dict] | None = None
        for drawn, holder in holders:
            if not _same_sheet(ap, holder):
                continue
            if not _ip_holder_under_ap_column(ap, holder):
                continue
            gap = float(ap["y"]) - float(holder["y"])
            blocked = False
            for other in aps:
                if other is ap or not _same_sheet(other, holder):
                    continue
                if not _ip_holder_under_ap_column(other, holder):
                    continue
                other_gap = float(other["y"]) - float(holder["y"])
                if other_gap + 0.05 < gap or abs(other_gap - gap) <= 0.20:
                    blocked = True
                    break
            if blocked:
                continue
            canon = _ip_canon(drawn) or drawn
            if any(
                _same_sheet(other, ap)
                and other is not ap
                and (_ip_canon(str(other.get("visio_ip") or "")) or "") == canon
                for other in aps
            ):
                continue
            if best is None or gap < best[0]:
                best = (gap, drawn, holder)
        if best is None:
            continue
        _gap, drawn, holder = best
        _commit_ap_visio_ip(
            ap,
            drawn=drawn,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        _ip_flag(ap, "ip_second_pass_column")


def _drop_visio_ips_missing_from_page(rows: list[dict]) -> None:
    """Drop an address that no shape on this page writes.

    An address typed on the page is kept, including when the same numbers
    are also typed on another sheet. Only an address borrowed from a
    different page is removed. A line that lists several addresses still counts.
    """
    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        ip = str(ap.get("visio_ip") or "")
        if not ip:
            continue
        if _page_writes_ip(ap, rows, ip):
            continue
        _strip_ap_visio_ip(ap, audit="ip_not_on_page", force=True)
        _ip_flag(ap, "ip_not_on_page")


def _box_ip_holders(box: dict, rows: list[dict]) -> list[tuple[str, dict]]:
    """One-address shapes inside a box (including single glued dotted IP text).

    The same canonical address on two shapes is dropped. A box only sees
    shapes from its own file and page, so a dotted box on one drawing cannot
    donate an address to an AP on another page.
    """
    found: list[tuple[str, dict]] = []
    for row in rows:
        if row.get("x") is None or row.get("kind") == "ap":
            continue
        if not _same_sheet(row, box):
            continue
        if not _point_in_box(row["x"], row["y"], box):
            continue
        text = str(row.get("text") or "")
        ip = _lone_box_ipv4(text)
        if not ip:
            ip = _repair_glued_ipv4(text)
        if ip:
            found.append((ip, row))
    counts: dict[str, int] = {}
    for ip, _row in found:
        canon = _ip_canon(ip) or ip
        counts[canon] = counts.get(canon, 0) + 1
    out: list[tuple[str, dict]] = []
    for ip, row in found:
        canon = _ip_canon(ip) or ip
        if counts.get(canon, 0) == 1:
            out.append((ip, row))
    return out


def _own_label_ips(text: str) -> list[str]:
    return [
        match.group(0)
        for match in IP_ADDR_RE.finditer(text or "")
        if all(part.isdigit() and 0 <= int(part) <= 255 for part in match.group(0).split("."))
    ]


def _ap_xy(ap: dict) -> tuple[float, float]:
    anchor = ap.get("_anchor")
    if (
        isinstance(anchor, (tuple, list))
        and len(anchor) == 2
        and anchor[0] is not None
        and anchor[1] is not None
    ):
        return float(anchor[0]), float(anchor[1])
    return float(ap["x"]), float(ap["y"])


def _tripod_vote_helpers() -> dict:
    return {
        "point_in_box": _point_in_box,
        "ap_xy": _ap_xy,
        "ip_prefix24": _ip_prefix24,
        "lone_box_ipv4": _lone_box_ipv4,
        "repair_glued_ipv4": _repair_glued_ipv4,
        "ip_canon": _ip_canon,
        "own_label_ips": _own_label_ips,
        "holder_subnet_penalty": _holder_subnet_penalty,
        "collect_connector_segments": _collect_connector_segments,
    }


def _is_strict_page_row(ap: dict) -> bool:
    """True on 'strict' pages — crowded multi-subnet drawing style detected
    from the page itself (no site names). Flag stamped by
    _stamp_strict_page_flags before the IP pass pipeline runs."""
    return str(ap.get("_strict_page") or "") == "yes"


def _stamp_strict_page_flags(rows: list[dict]) -> None:
    """Mark AP rows whose page shows the strict drawing signature:

    crowded (>=4 APs with coordinates) AND >=2 loose IP holders spanning
    >=2 different /24s AND the subnets are *systematically intermingled*:
    at least four APs each see candidate holders from >=2 different /24s
    inside the same column window (dx <= 1.05, 0.02 <= |dy| <= 2.65).
    Systematic intermingling is what defeats plain geometric pairing — a
    page that merely contains two spatially separated /24 blocks (or a
    couple of boundary overlaps) pairs fine with the relaxed rules.
    Pages with the intermingled signature get the strict rule set, to any
    site, present or future, with that drawing style.
    """
    import json
    import os

    by_page: dict[tuple[str, str], int] = {}
    for r in rows or []:
        if r.get("kind") == "ap" and r.get("x") is not None:
            key = (str(r.get("source_file") or ""), str(r.get("page") or ""))
            by_page[key] = by_page.get(key, 0) + 1

    def _ap_xy_of(r: dict) -> tuple[float, float] | tuple[None, None]:
        try:
            x = float(r.get("x")) if r.get("x") is not None else None
            y = float(r.get("y")) if r.get("y") is not None else None
            return x, y
        except (TypeError, ValueError):
            return None, None

    strict_pages: set[tuple[str, str]] = set()
    debug_pages: list[dict] = []
    for (src, page), n_aps in by_page.items():
        holders: list[tuple[str, float, float]] = []
        holder_pfx: set[str] = set()
        for row in rows or []:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            text = str(row.get("text") or "")
            ip = _lone_box_ipv4(text) or _repair_glued_ipv4(text)
            if not ip:
                continue
            hx, hy = _ap_xy_of(row)
            if hx is None or hy is None:
                continue
            holders.append((ip, hx, hy))
            pfx = _ip_prefix24(ip)
            if pfx:
                holder_pfx.add(pfx)
        strict = False
        conflicted = 0
        if n_aps >= 4 and len(holders) >= 2 and len(holder_pfx) >= 2:
            for row in rows or []:
                if row.get("kind") != "ap":
                    continue
                ax, ay = _ap_xy_of(row)
                if ax is None or ay is None:
                    continue
                if str(row.get("page") or "") != page:
                    continue
                if src and str(row.get("source_file") or "") != src:
                    continue
                win: set[str] = set()
                for ip, hx, hy in holders:
                    if abs(hx - ax) <= 1.05 and 0.02 <= abs(ay - hy) <= 2.65:
                        pfx = _ip_prefix24(ip)
                        if pfx:
                            win.add(pfx)
                if len(win) >= 2:
                    conflicted += 1
            strict = conflicted >= 4
        if strict:
            strict_pages.add((src, page))
        debug_pages.append(
            {
                "source_file": src,
                "page": page,
                "aps": n_aps,
                "holders": len(holders),
                "prefixes": sorted(holder_pfx),
                "conflicted_aps": conflicted,
                "strict": strict,
            }
        )
    for r in rows or []:
        if r.get("kind") != "ap":
            continue
        key = (str(r.get("source_file") or ""), str(r.get("page") or ""))
        r["_strict_page"] = "yes" if key in strict_pages else ""
    debug_path = os.environ.get("VISIO_STRICT_DEBUG")
    if debug_path:
        try:
            with open(debug_path, "w", encoding="utf-8") as fh:
                json.dump(debug_pages, fh, indent=1)
        except OSError:
            pass


def _rf_ip_prefix_for_ap(ap: dict) -> str | None:
    """Per-AP subnet locks were site data (hardcoded CTN prefixes) — deleted.

    Universal protection stays at page level: the drawing's own banners and
    drawn IPs define the page's client /24s (_page_ip_client_context), and
    strict wireless pages enforce those. Nothing site-specific remains.
    """
    return None


def _ip_is_management_range(ip: str, client=None) -> bool:
    """Management / SVI range address an AP should not hold as its client IP.

    Universal rule (no site data): RFC 1918 172.16/12 addresses are treated
    as management addresses — unless the page's documented client /24s
    include this prefix, which makes it a client address for that site.
    """
    if not ip:
        return False
    pfx = _ip_prefix24(ip)
    if client and pfx and pfx in client:
        return False
    return ip.startswith("172.")


def _wireless_holder_pool_allowed(ap: dict, ip: str) -> bool:
    """No reserved pools (site data deleted); page client /24 filtering is
    done by _holders_in_page_client at the call sites."""
    return True


def _rf_ip_allowed(ap: dict, ip: str) -> bool:
    return True


def _ctn_page_is_crowded(rows: list[dict], page: str, src: str) -> bool:
    aps = [
        r
        for r in rows
        if r.get("kind") == "ap"
        and str(r.get("page") or "") == page
        and (not src or str(r.get("source_file") or "") == src)
        and r.get("x") is not None
    ]
    holders = 0
    for r in rows:
        if r.get("x") is None or r.get("kind") == "ap":
            continue
        if str(r.get("page") or "") != page:
            continue
        if src and str(r.get("source_file") or "") != src:
            continue
        if _lone_box_ipv4(str(r.get("text") or "")) or _repair_glued_ipv4(str(r.get("text") or "")):
            holders += 1
    return len(aps) >= 4 and holders >= 2


def _ctn_sole_page_column_owner(ap: dict, holder: dict, rows: list[dict]) -> bool:
    """On crowded strict pages, IP must sit in this AP's column with no closer rival."""
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    if not _ctn_page_is_crowded(rows, page, src):
        return True
    ax, ay = _ap_xy(ap)
    hx, hy = float(holder["x"]), float(holder["y"])
    own = abs(hx - ax) + abs(hy - ay)
    if abs(hx - ax) > 0.58:
        return False
    if hy >= ay + 0.08:
        return False
    rivals = [
        r
        for r in rows
        if r.get("kind") == "ap"
        and r is not ap
        and _is_strict_page_row(r)
        and str(r.get("page") or "") == page
        and (not src or str(r.get("source_file") or "") == src)
        and r.get("x") is not None
    ]
    for other in rivals:
        ox, oy = _ap_xy(other)
        dist = abs(hx - ox) + abs(hy - oy)
        if dist < own - 0.04:
            return False
    return own <= 1.75


def _ctn_prune_non_sole_column_ips(rows: list[dict]) -> None:
    shape_by_id: dict[str, dict] = {}
    for row in rows or []:
        sid = str(row.get("shape_id") or "")
        if sid and row.get("x") is not None:
            shape_by_id[sid] = row
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if not _is_strict_page_row(ap):
            continue
        from_src = str(ap.get("visio_ip_from") or "")
        if from_src == "ap_text":
            continue
        if from_src != "glue_reglue":
            continue
        sid = str(ap.get("visio_ip_shape_id") or "")
        holder = shape_by_id.get(sid)
        if not holder:
            continue
        if not _ctn_sole_page_column_owner(ap, holder, rows):
            _strip_ap_visio_ip(ap, audit="ctn_not_sole_column")
            _ip_flag(ap, "ip_ctn_column_pruned")


def _column_dist(ap: dict, holder: dict) -> float:
    ax, ay = _ap_xy(ap)
    hx, hy = float(holder["x"]), float(holder["y"])
    return abs(hx - ax) + abs(hy - ay)


def _ap_holder_match_weight(
    ap: dict,
    ip: str,
    holder: dict,
    ctx,
    *,
    multi_holder: bool,
) -> int | None:
    """Single AP–holder weight for optimal multi-AP box matching."""
    from visio_tripod_vote import (
        IP_MIN_PASS,
        IP_STRICT_MULTI_MIN_PASS,
        geometry_election_weight,
        vote_ip_holder,
    )

    own = _own_label_ips(ap.get("text") or "")
    if own and not any(_ip_canon(o) == _ip_canon(ip) for o in own):
        return None
    n_pass, _passed, _failed = vote_ip_holder(ap, ip, holder, ctx)
    bonus, shape_rank, _hv = geometry_election_weight(ap, holder, ctx)
    min_pass = (
        IP_STRICT_MULTI_MIN_PASS
        if ctx.strict_page and multi_holder
        else max(5, IP_MIN_PASS - 1 if multi_holder else IP_MIN_PASS)
    )
    if n_pass < min_pass:
        return None
    eff = n_pass + bonus
    dist = _column_dist(ap, holder)
    sid_bonus = 0
    try:
        gap = abs(
            int(str(holder.get("shape_id") or "").strip())
            - int(str(ap.get("shape_id") or "").strip())
        )
        if gap <= 5:
            sid_bonus = 800
        elif gap <= 10:
            sid_bonus = 350
        elif gap <= 20:
            sid_bonus = 100
    except (TypeError, ValueError):
        pass
    return int(eff * 10_000 + shape_rank * 200 + sid_bonus - dist * 80)


_MULTI_AP_OPTIMAL_MAX_AP = 6
_MULTI_AP_OPTIMAL_MAX_HOLD = 8
_PERMUTE_PAIR_BUDGET = 24_000


def _greedy_ap_holder_assignment(
    free: list[dict],
    holders: list[tuple[str, dict]],
    matrix: list[list[int | None]],
    ctx,
) -> list[tuple[dict, str, dict, int, str]] | None:
    """Fast fallback when brute-force assignment would be too large."""
    from visio_tripod_vote import elect_ip_for_ap

    edges: list[tuple[int, int, int]] = []
    for i, _ap in enumerate(free):
        for j, weight in enumerate(matrix[i]):
            if weight is None:
                continue
            edges.append((int(weight), i, j))
    edges.sort(key=lambda item: item[0], reverse=True)
    used_ap: set[int] = set()
    used_hold: set[int] = set()
    pairs: list[tuple[dict, str, dict, int, str]] = []
    for _weight, i, j in edges:
        if i in used_ap or j in used_hold:
            continue
        ip, holder = holders[j]
        _ip, _h, n_pass, _margin, detail = elect_ip_for_ap(free[i], [holders[j]], ctx)
        pairs.append((free[i], ip, holder, int(n_pass or 0), detail or "box_greedy"))
        used_ap.add(i)
        used_hold.add(j)
    if len(pairs) < 2:
        return None
    return pairs


def _permute_assignment_count(n_ap: int, n_hold: int) -> int:
    """Count injective assignment permutations without materializing them."""
    if n_ap < 2 or n_hold < 2:
        return 0
    if n_ap <= n_hold:
        num = 1
        for k in range(n_ap):
            num *= n_hold - k
        return num
    num = 1
    for k in range(n_hold):
        num *= n_ap - k
    return num


def _assign_multi_ap_box_ips_optimal(
    free: list[dict],
    holders: list[tuple[str, dict]],
    ctx,
    *,
    multi_holder: bool,
) -> list[tuple[dict, str, dict, int, str]] | None:
    """Maximum-weight matching when several APs share one dotted box (small N only)."""
    from itertools import permutations

    from visio_tripod_vote import elect_ip_for_ap

    n_ap = len(free)
    n_hold = len(holders)
    if n_ap < 2 or n_hold < 2:
        return None
    if n_ap * n_hold > 72:
        return _greedy_ap_holder_assignment(
            free,
            holders,
            [
                [
                    _ap_holder_match_weight(ap, ip, holder, ctx, multi_holder=multi_holder)
                    for ip, holder in holders
                ]
                for ap in free
            ],
            ctx,
        )
    matrix: list[list[int | None]] = []
    for ap in free:
        row: list[int | None] = []
        for ip, holder in holders:
            row.append(_ap_holder_match_weight(ap, ip, holder, ctx, multi_holder=multi_holder))
        matrix.append(row)

    if (
        n_ap > _MULTI_AP_OPTIMAL_MAX_AP
        or n_hold > _MULTI_AP_OPTIMAL_MAX_HOLD
        or _permute_assignment_count(n_ap, n_hold) > _PERMUTE_PAIR_BUDGET
    ):
        return _greedy_ap_holder_assignment(free, holders, matrix, ctx)

    best_total: int | None = None
    best_pairs: list[tuple[dict, str, dict, int, str]] | None = None
    if n_ap <= n_hold:
        for perm in permutations(range(n_hold), n_ap):
            total = 0
            pairs: list[tuple[dict, str, dict, int, str]] = []
            ok = True
            for i, j in enumerate(perm):
                w = matrix[i][j]
                if w is None:
                    ok = False
                    break
                total += w
                ip, holder = holders[j]
                _ip, _h, n_pass, _margin, detail = elect_ip_for_ap(free[i], [holders[j]], ctx)
                pairs.append((free[i], ip, holder, int(n_pass or 0), detail or "box_optimal"))
            if ok and (best_total is None or total > best_total):
                best_total = total
                best_pairs = pairs
    else:
        for perm in permutations(range(n_ap), n_hold):
            total = 0
            pairs = []
            ok = True
            for j, i in enumerate(perm):
                w = matrix[i][j]
                if w is None:
                    ok = False
                    break
                total += w
                ip, holder = holders[j]
                _ip, _h, n_pass, _margin, detail = elect_ip_for_ap(free[i], [holders[j]], ctx)
                pairs.append((free[i], ip, holder, int(n_pass or 0), detail or "box_optimal"))
            if ok and (best_total is None or total > best_total):
                best_total = total
                best_pairs = pairs
    return best_pairs


def _rebalance_swapped_ips_in_box(inside: list[dict], rows: list[dict]) -> None:
    """Fix crossed column assignments when swapping improves total geometry."""
    from visio_tripod_vote import vote_ip_holder
    from visio_tripod_vote import build_ip_election_context

    aps = [
        ap
        for ap in inside
        if ap.get("visio_ip")
        and ap.get("visio_ip_shape_id")
        and ap.get("x") is not None
    ]
    if len(aps) < 2:
        return
    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}
    holders: list[tuple[dict, dict]] = []
    for ap in aps:
        h = by_shape.get(str(ap.get("visio_ip_shape_id") or ""))
        if h:
            holders.append((ap, h))
    if len(holders) < 2:
        return
    page = str(aps[0].get("page") or "")
    src = str(aps[0].get("source_file") or "")
    box = {"left": -1e9, "bottom": -1e9, "w": 2e9, "h": 2e9}
    seg = _page_segment_prefixes(rows, page, src)
    client = _client_segment_prefixes(seg)
    ctx = build_ip_election_context(
        rows=rows,
        shapes=[],
        box=box,
        inside=aps,
        page=page,
        source_file=src,
        segment_prefixes=set(seg),
        client_prefixes=client,
        multi_holder=True,
        helpers=_tripod_vote_helpers(),
        ctn_fill_all=False,
    )
    improved = True
    max_pass = max(4, min(12, len(holders) * (len(holders) - 1) // 2))
    passes = 0
    while improved and passes < max_pass:
        passes += 1
        improved = False
        for i in range(len(holders)):
            for j in range(i + 1, len(holders)):
                ap_a, h_a = holders[i]
                ap_b, h_b = holders[j]
                cur = _column_dist(ap_a, h_a) + _column_dist(ap_b, h_b)
                swap = _column_dist(ap_a, h_b) + _column_dist(ap_b, h_a)
                cur_sid = _shape_id_gap_ap_holder(ap_a, h_a) + _shape_id_gap_ap_holder(
                    ap_b, h_b
                )
                swap_sid = _shape_id_gap_ap_holder(ap_a, h_b) + _shape_id_gap_ap_holder(
                    ap_b, h_a
                )
                if swap + 0.06 >= cur and swap_sid >= cur_sid:
                    continue
                ip_b = str(ap_b.get("visio_ip") or "")
                ip_a = str(ap_a.get("visio_ip") or "")
                pass_a, _, _ = vote_ip_holder(ap_a, ip_b, h_b, ctx)
                pass_b, _, _ = vote_ip_holder(ap_b, ip_a, h_a, ctx)
                if pass_a < 5 or pass_b < 5:
                    continue
                ap_a["visio_ip"], ap_b["visio_ip"] = ip_b, ip_a
                ap_a["visio_ip_shape_id"] = str(h_b.get("shape_id") or "")
                ap_b["visio_ip_shape_id"] = str(h_a.get("shape_id") or "")
                holders[i] = (ap_a, h_b)
                holders[j] = (ap_b, h_a)
                _ip_flag(ap_a, "ip_box_swap_rebalance")
                _ip_flag(ap_b, "ip_box_swap_rebalance")
                detail_a = str(ap_a.get("ip_vote_detail") or "")
                ap_a["ip_vote_detail"] = f"{detail_a};box_swap_rebalance".strip(";")
                detail_b = str(ap_b.get("ip_vote_detail") or "")
                ap_b["ip_vote_detail"] = f"{detail_b};box_swap_rebalance".strip(";")
                improved = True


def _rebalance_all_multi_ap_box_ips(rows: list[dict], shapes: list[dict]) -> None:
    boxes = _all_enclosure_boxes(shapes)
    aps = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    for box in boxes:
        inside = [ap for ap in aps if _point_in_box(ap["x"], ap["y"], box)]
        if len(inside) < 2:
            continue
        _rebalance_swapped_ips_in_box(inside, rows)
        if len(inside) == 2:
            ranked = sorted(
                inside, key=lambda ap: _visio_shape_id_int(ap.get("shape_id"))
            )
            _swap_crossed_ap_ip_pair(ranked[0], ranked[1])


def _assign_column_ips(
    box: dict,
    inside: list[dict],
    rows: list[dict],
    claimed: set[int],
    shapes: list[dict] | None = None,
    *,
    enclosure_screen: bool = False,
) -> None:
    """Several APs in one box: 11-voter IP election per AP (abstain on low margin)."""
    from visio_tripod_vote import build_ip_election_context, elect_ip_candidates, elect_ip_for_ap

    free = [ap for ap in inside if id(ap) not in claimed and ap.get("x") is not None]
    if len(free) < 2:
        return
    holders = _box_ip_holders(box, rows)
    if not holders:
        return
    holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
    multi_holder = len(free) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
    if multi_holder:
        for ap in free:
            _ip_flag(ap, "ip_multi_holder_box")
    if (
        multi_holder
        and any(_is_strict_page_row(ap) for ap in free)
        and not enclosure_screen
    ):
        page_c = str(free[0].get("page") or "") if free else ""
        src_c = str(free[0].get("source_file") or "") if free else ""
        holders = _holders_in_page_client(rows, page_c, src_c, holders)
        for ap in free:
            if id(ap) in claimed or not _is_strict_page_row(ap):
                continue
            ranked = _ctn_column_ip_candidates(ap, holders, rows)
            if not ranked or ranked[0][0] > 4.0:
                _ip_flag(ap, "ip_skipped_ambiguous")
                ap["ip_vote_detail"] = ap.get("ip_vote_detail") or "ctn_crowded_box_no_ip"
                continue
            _score, ip, holder = ranked[0]
            canon = _ip_canon(ip) or ip
            if canon in {
                _ip_canon(str(r.get("visio_ip") or ""))
                for r in rows
                if r.get("kind") == "ap" and r.get("visio_ip")
            }:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_ctn_column_sensed")
            claimed.add(id(ap))
        return
    page = str(inside[0].get("page") or "") if inside else ""
    src = str(inside[0].get("source_file") or "") if inside else ""
    segment_prefixes, client = _page_ip_client_context(rows, page, src)
    holders_in_box = list(holders)
    holders = _holders_in_page_client(rows, page, src, holders)
    if multi_holder and len(holders) < len(holders_in_box):
        holders = holders_in_box
    if not holders:
        return
    ctx = build_ip_election_context(
        rows=rows,
        shapes=shapes or [],
        box=box,
        inside=inside,
        page=page,
        source_file=src,
        segment_prefixes=set(segment_prefixes),
        client_prefixes=client,
        multi_holder=multi_holder,
        helpers=_tripod_vote_helpers(),
        ctn_fill_all=False,
    )
    points = {id(ap): _ap_xy(ap) for ap in inside if ap.get("x") is not None}

    def _ranked_for(ap: dict) -> list[tuple[float, str, dict]]:
        if multi_holder:
            for strict, client_only in ((True, True), (False, True), (True, False), (False, False)):
                ranked = _column_ip_candidates(
                    ap, holders, rows, strict=strict, client_only=client_only
                )
                if ranked:
                    return ranked
            return []
        ranked = _column_ip_candidates(ap, holders, rows, strict=True)
        if not ranked:
            ranked = _column_ip_candidates(ap, holders, rows, strict=False)
        return ranked

    def _legacy_column_pick(ap: dict) -> tuple[str, dict, str] | None:
        ranked = _ranked_for(ap)
        if not ranked:
            return None
        best_score, ip, row = ranked[0]
        if len(ranked) > 1 and ranked[1][0] - best_score < 0.12:
            return None
        ax, ay = points.get(id(ap), (None, None))
        if ax is None:
            return None
        own_dist = abs(row["x"] - ax) + abs(row["y"] - ay)
        for other in inside:
            if other is ap or id(other) not in points:
                continue
            ox, oy = points[id(other)]
            if abs(row["x"] - ox) + abs(row["y"] - oy) <= own_dist + 0.05:
                return None
        own = _own_label_ips(ap.get("text") or "")
        if own and not any(_ip_canon(o) == _ip_canon(ip) for o in own):
            return None
        margin = ranked[1][0] - best_score if len(ranked) > 1 else 1.0
        if margin < 0.25:
            _ip_flag(ap, "ip_low_margin")
        return ip, row, "legacy_column_fallback"

    if (
        enclosure_screen
        and multi_holder
        and len(free) >= 2
        and len(holders) >= 2
    ):
        optimal = _assign_multi_ap_box_ips_optimal(
            free, holders, ctx, multi_holder=multi_holder
        )
        if optimal:
            opt_shapes: set[str] = set()
            opt_ips: set[str] = set()
            for ap, ip, holder, n_pass, detail in optimal:
                if id(ap) in claimed:
                    continue
                if _is_strict_page_row(ap):
                    ip_pfx = _ip_prefix24(ip)
                    if client and ip_pfx and ip_pfx not in client:
                        _ip_flag(ap, "ip_not_client_segment")
                canon = _ip_canon(ip) or ip
                shape_key = str(holder.get("shape_id") or id(holder))
                if shape_key in opt_shapes or canon in opt_ips:
                    continue
                opt_shapes.add(shape_key)
                opt_ips.add(canon)
                own = _own_label_ips(ap.get("text") or "")
                if not ap.get("ip_pair_tier"):
                    ap["ip_pair_tier"] = "enclosure_vote"
                ap["ip_vote_pass"] = n_pass
                ap["ip_vote_detail"] = f"{detail};box_optimal_match"
                ap["visio_ip"] = ip
                ap["visio_ip_read"] = "exact"
                if own:
                    ap["visio_ip_from"] = "ap_text"
                else:
                    ap["visio_ip_from"] = "dotted_box"
                    ap["visio_ip_shape_id"] = holder.get("shape_id") or ""
                claimed.add(id(ap))

    edges: list[tuple[int, int, float, dict, str, dict, int, str]] = []
    for ap in free:
        if id(ap) in claimed or ap.get("visio_ip"):
            continue
        cands = elect_ip_candidates(ap, holders, ctx)
        if not cands:
            ip, holder, n_pass, margin, detail = elect_ip_for_ap(ap, holders, ctx)
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = detail
            if not ip:
                if (
                    margin == 1
                    and "abstain_low_margin" in detail
                    and not _is_strict_page_row(ap)
                ):
                    legacy = _legacy_column_pick(ap)
                    if legacy:
                        ip, holder, detail = legacy[0], legacy[1], f"{detail};{legacy[2]}"
                        ap["ip_vote_detail"] = detail
                        cands = [(ip, holder, int(n_pass or 0), 1, detail)]
            if not cands:
                if multi_holder or "abstain" in str(ap.get("ip_vote_detail") or ""):
                    _ip_flag(ap, "ip_skipped_ambiguous")
                if margin < 3 and int(ap.get("ip_vote_pass") or 0) >= 6:
                    _ip_flag(ap, "ip_low_margin")
                continue
        if cands:
            ap["ip_vote_pass"] = cands[0][2]
            ap["ip_vote_detail"] = cands[0][4]
        for rank, (ip, holder, n_pass, margin, detail) in enumerate(cands):
            own = _own_label_ips(ap.get("text") or "")
            if own and not any(_ip_canon(o) == _ip_canon(ip) for o in own):
                continue
            dist = _column_dist(ap, holder)
            edges.append((n_pass, margin, -dist, ap, ip, holder, rank, detail))

    edges.sort(key=lambda item: (-item[0], -item[1], item[2], item[6]))
    used_shapes: set[str] = set()
    used_ips: dict[str, str] = {}
    assigned_aps: set[int] = set()
    for _n, _m, _dist, ap, ip, holder, _rank, detail in edges:
        if id(ap) in assigned_aps:
            continue
        if _is_strict_page_row(ap):
            min_vote = 8 if multi_holder else 6
            if int(_n or 0) < min_vote:
                continue
            page_c = str(ap.get("page") or "")
            src_c = str(ap.get("source_file") or "")
            seg = _page_segment_prefixes(rows, page_c, src_c)
            client = _client_segment_prefixes(seg)
            ip_pfx = _ip_prefix24(ip)
            if client and ip_pfx and ip_pfx not in client:
                _ip_flag(ap, "ip_not_client_segment")
        shape_key = str(holder.get("shape_id") or id(holder))
        canon = _ip_canon(ip) or ip
        if shape_key in used_shapes or canon in used_ips:
            continue
        used_shapes.add(shape_key)
        used_ips[canon] = shape_key
        assigned_aps.add(id(ap))
        if not ap.get("ip_pair_tier"):
            ap["ip_pair_tier"] = "enclosure_vote"
        ap["ip_vote_pass"] = _n
        ap["ip_vote_detail"] = detail
        own = _own_label_ips(ap.get("text") or "")
        ap["visio_ip"] = ip
        ap["visio_ip_read"] = "exact"
        if own:
            ap["visio_ip_from"] = "ap_text"
        else:
            ap["visio_ip_from"] = "dotted_box"
            ap["visio_ip_shape_id"] = holder.get("shape_id") or ""
        claimed.add(id(ap))

def _assign_single_ap_box_ip_by_vote(
    ap: dict,
    box: dict,
    inside: list[dict],
    rows: list[dict],
    shapes: list[dict],
    holders: list[tuple[str, dict]],
) -> bool:
    """One AP in box: require 11-voter election unless ap_text is sole owner."""
    from visio_tripod_vote import build_ip_election_context, elect_ip_for_ap

    own = _own_label_ips(ap.get("text") or "")
    if own and len(holders) == 1:
        ip0 = holders[0][0]
        if any(_ip_canon(o) == _ip_canon(ip0) for o in own):
            ap["visio_ip"] = ip0
            ap["visio_ip_read"] = "exact"
            ap["visio_ip_from"] = "ap_text"
            ap["ip_vote_pass"] = 11
            ap["ip_vote_detail"] = "ap_label_owner_unanimous"
            return True
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    segment_prefixes = _page_segment_prefixes(rows, page, src)
    client = _client_segment_prefixes(segment_prefixes)
    holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
    multi_holder = len(holders) >= 2 and len(holder_pfx) >= 2
    ctx = build_ip_election_context(
        rows=rows,
        shapes=shapes,
        box=box,
        inside=inside,
        page=page,
        source_file=src,
        segment_prefixes=set(segment_prefixes),
        client_prefixes=client,
        multi_holder=multi_holder,
        single_holder=len(holders) == 1,
        helpers=_tripod_vote_helpers(),
        ctn_fill_all=False,
    )
    ip, holder, n_pass, margin, detail = elect_ip_for_ap(ap, holders, ctx)
    ap["ip_vote_pass"] = n_pass
    ap["ip_vote_detail"] = detail
    if not ip:
        if len(holders) == 1:
            ip, holder = holders[0][0], holders[0][1]
            if own and not any(_ip_canon(o) == _ip_canon(ip) for o in own):
                return False
            detail = f"{detail};single_holder_fallback"
            ap["ip_vote_detail"] = detail
        else:
            return False
    ap["visio_ip"] = ip
    ap["visio_ip_read"] = "exact"
    if own and any(_ip_canon(o) == _ip_canon(ip) for o in own):
        ap["visio_ip_from"] = "ap_text"
    else:
        ap["visio_ip_from"] = "dotted_box"
        ap["visio_ip_shape_id"] = holder.get("shape_id") or ""
    return True


def _stamp_tripod_port_votes(page_rows: list[dict]) -> None:
    from visio_tripod_vote import vote_port_pair

    for row in page_rows or []:
        if row.get("kind") != "ap":
            continue
        if not row.get("port"):
            row.setdefault("port_vote_pass", "")
            row.setdefault("port_vote_detail", "")
            continue
        n_pass, detail = vote_port_pair(row)
        row["port_vote_pass"] = n_pass
        row["port_vote_detail"] = detail


def _ctn_resolve_duplicate_page_ips(rows: list[dict]) -> None:
    """Strict pages: one drawn IP per page — keep closest column match, strip the rest."""
    from collections import defaultdict

    by_page: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if not _is_strict_page_row(ap):
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page[key].append(ap)

    shape_by_id: dict[str, dict] = {}
    for row in rows or []:
        sid = str(row.get("shape_id") or "")
        if sid and row.get("x") is not None:
            shape_by_id[sid] = row

    for _key, group in by_page.items():
        by_ip: dict[str, list[dict]] = defaultdict(list)
        for ap in group:
            canon = _ip_canon(str(ap.get("visio_ip") or "")) or str(ap.get("visio_ip"))
            if canon:
                by_ip[canon].append(ap)
        for canon, dup_aps in by_ip.items():
            if len(dup_aps) < 2:
                continue
            ranked: list[tuple[float, dict]] = []
            for ap in dup_aps:
                sid = str(ap.get("visio_ip_shape_id") or "")
                holder = shape_by_id.get(sid)
                if holder:
                    ranked.append((_column_dist(ap, holder), ap))
                else:
                    ranked.append((999.0, ap))
            ranked.sort(key=lambda item: item[0])
            for _dist, ap in ranked[1:]:
                _strip_ap_visio_ip(ap, audit="ctn_duplicate_ip_stripped")
                _ip_flag(ap, "ip_ctn_dup_stripped")


# Dense name zone = AP labels packed shoulder-to-shoulder (structural, any site):
# this many neighbours within this radius means name/IP glue is unreliable there.
_DENSE_ZONE_RADIUS = 1.5
_DENSE_ZONE_MIN_NEIGHBOURS = 2


def _ctn_preempt_far_column_holder(rows: list[dict]) -> None:
    """Drop dotted_box IPs when another strict-page AP is clearly closer to that holder."""
    shape_by_id: dict[str, dict] = {}
    for row in rows or []:
        sid = str(row.get("shape_id") or "")
        if sid and row.get("x") is not None:
            shape_by_id[sid] = row
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if not _is_strict_page_row(ap):
            continue
        if str(ap.get("visio_ip_from") or "") != "dotted_box":
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        if not _ctn_page_is_crowded(rows, page, src):
            continue
        sid = str(ap.get("visio_ip_shape_id") or "")
        holder = shape_by_id.get(sid)
        if not holder:
            continue
        own = _column_dist(ap, holder)
        ap_name = str(ap.get("ap_name") or "")
        for other in rows:
            if other is ap or other.get("kind") != "ap" or not _is_strict_page_row(other):
                continue
            if str(other.get("page") or "") != page:
                continue
            if src and str(other.get("source_file") or "") != src:
                continue
            if other.get("x") is None:
                continue
            other_dist = _column_dist(other, holder)
            if other_dist < own - 0.08:
                _strip_ap_visio_ip(ap, audit="ctn_far_column_preempt")
                _ip_flag(ap, "ip_ctn_column_pruned")
                break


def _ctn_refill_single_holder_boxes(
    rows: list[dict], shapes: list[dict], boxes: list[dict], claimed: set[int]
) -> None:
    """Second pass: lone IP in a lone-AP box after preemptive pruning."""
    aps = [
        row
        for row in rows
        if row.get("kind") == "ap"
        and row.get("x") is not None
        and not row.get("visio_ip")
        and _is_strict_page_row(row)
    ]
    for box in boxes:
        inside = [ap for ap in aps if _point_in_box(ap["x"], ap["y"], box)]
        if len(inside) != 1:
            continue
        ap = inside[0]
        if id(ap) in claimed:
            continue
        holders = _box_ip_holders(box, rows)
        if len(holders) != 1:
            continue
        ip, holder = holders[0]
        if not _ctn_sole_page_column_owner(ap, holder, rows):
            continue
        ap["visio_ip"] = ip
        ap["visio_ip_read"] = "exact"
        ap["visio_ip_from"] = "dotted_box"
        ap["visio_ip_shape_id"] = holder.get("shape_id") or ""
        ap["ip_vote_detail"] = "ctn_refill_single_holder"
        claimed.add(id(ap))


def _ctn_strip_dense_name_zones(rows: list[dict]) -> None:
    """Crowded strict pages: flag dotted-box IPs in dense AP-label zones.

    Density is measured geometrically (neighbouring AP icons within
    _DENSE_ZONE_RADIUS), not by room-name tokens — works on any site."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if not _is_strict_page_row(ap):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        if not _ctn_page_is_crowded(rows, page, src):
            continue
        if ap.get("x") is None or ap.get("y") is None:
            continue
        ax, ay = _ap_xy(ap)
        neighbours = 0
        for other in rows or []:
            if other is ap or other.get("kind") != "ap" or other.get("x") is None:
                continue
            if str(other.get("page") or "") != page:
                continue
            if src and str(other.get("source_file") or "") != src:
                continue
            ox, oy = _ap_xy(other)
            if ((ox - ax) ** 2 + (oy - ay) ** 2) ** 0.5 <= _DENSE_ZONE_RADIUS:
                neighbours += 1
        if neighbours < _DENSE_ZONE_MIN_NEIGHBOURS:
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            continue
        _ip_flag(ap, "ip_dense_name_zone")


def _promote_ap_text_ips(rows: list[dict]) -> None:
    """Set visio_ip when exactly one client IPv4 is on the AP label (incl. MK switch line)."""
    scripts = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from common import _ap_ips_on_one_label

    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        if ap.get("visio_ip"):
            continue
        ips = _ap_ips_on_one_label(str(ap.get("text") or ""))
        if len(ips) != 1:
            continue
        name = str(ap.get("ap_name") or "")
        text = str(ap.get("text") or "")
        pm = str(ap.get("pair_method") or "")
        if name and name not in text and normalize_name(name) not in normalize_name(text):
            if pm != "same_label" and not pm.startswith("same_label"):
                continue
            if not re.search(r"/AP\d", name, re.I):
                continue
            blob_n = normalize_name(text)
            name_n = normalize_name(name)
            if name_n not in blob_n and not any(
                tok in blob_n for tok in name_n.replace("/", " ").split() if len(tok) > 4
            ):
                continue
        _commit_ap_visio_ip(
            ap,
            drawn=ips[0],
            from_src="ap_text",
            shape_id=str(ap.get("shape_id") or ""),
        )


def _switch_label_head(text: str) -> str:
    if not _is_portish_line(text or ""):
        return ""
    host, port, _, _ = _port_on_text(text or "")
    if host:
        return re.sub(r"\s+", "", host).strip()
    if not port:
        return ""
    raw = text or ""
    port_key = re.sub(r"\s+", "", port).upper()
    compact = re.sub(r"\s+", "", raw)
    idx = compact.upper().find(port_key)
    if idx <= 0:
        idx = raw.upper().find(port.strip().split()[0].upper())
    if idx <= 0:
        return ""
    return re.sub(r"\s+", "", raw[:idx]).strip()


def _promote_switch_stack_ips(rows: list[dict], *, allow_override_reglue: bool = False) -> None:
    """AP with port: take lone client IP from the matching switch stack label on the page."""
    scripts = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from common import _ap_ips_on_one_label

    iface_by_ap: dict[tuple[str, str, str], dict] = {}
    for row in rows or []:
        if row.get("kind") != "interface":
            continue
        apn = normalize_name(str(row.get("ap_name") or ""))
        if not apn:
            continue
        key = (
            str(row.get("source_file") or ""),
            str(row.get("page") or ""),
            apn,
        )
        iface_by_ap[key] = row

    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        if ap.get("visio_ip"):
            from_src = str(ap.get("visio_ip_from") or "")
            if not allow_override_reglue or from_src not in {"glue_reglue", "under_ap"}:
                continue
        key = (
            str(ap.get("source_file") or ""),
            str(ap.get("page") or ""),
            normalize_name(str(ap.get("ap_name") or "")),
        )
        iface = iface_by_ap.get(key)
        if not iface:
            continue
        head = _switch_label_head(str(iface.get("text") or ""))
        if len(head) < 4:
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        head_compact = re.sub(r"[^A-Za-z0-9]", "", head).upper()
        matches: list[tuple[dict, str]] = []
        for row in rows or []:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            text = str(row.get("text") or "")
            compact = re.sub(r"[^A-Za-z0-9]", "", text).upper()
            if head_compact not in compact:
                continue
            ips = _ap_ips_on_one_label(text)
            if len(ips) == 1:
                matches.append((row, ips[0]))
        if len(matches) != 1:
            continue
        holder, ip = matches[0]
        if _is_strict_page_row(ap):
            page = str(ap.get("page") or "")
            src = str(ap.get("source_file") or "")
            client = _client_segment_prefixes(_page_segment_prefixes(rows, page, src))
            pfx = _ip_prefix24(ip)
            if client and pfx and pfx not in client:
                continue
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="switch_stack",
            shape_id=str(holder.get("shape_id") or ""),
        )


def _sync_alias_ap_ips(rows: list[dict]) -> None:
    """Same canonical ``ap_name`` on a page: share one ``visio_ip`` across alias rows."""
    from collections import defaultdict

    groups: dict[tuple[str, str, str], list[dict]] = defaultdict(list)
    for row in rows or []:
        if row.get("kind") != "ap":
            continue
        key = (
            str(row.get("source_file") or ""),
            str(row.get("page") or ""),
            normalize_name(str(row.get("ap_name") or "")),
        )
        if not key[2]:
            continue
        groups[key].append(row)
    for group in groups.values():
        if len(group) < 2:
            continue
        donor = next((g for g in group if g.get("visio_ip")), None)
        if not donor:
            continue
        ip = str(donor.get("visio_ip") or "")
        from_src = str(donor.get("visio_ip_from") or "ap_alias_sync")
        for row in group:
            if row.get("visio_ip"):
                continue
            _commit_ap_visio_ip(
                row,
                drawn=ip,
                from_src=from_src,
                shape_id=str(row.get("visio_ip_shape_id") or row.get("shape_id") or ""),
            )


def _sync_same_shape_ap_ips(rows: list[dict]) -> None:
    """Duplicate link rows (same shape_id): copy one client IP to all aliases."""
    from collections import defaultdict

    groups: dict[str, list[dict]] = defaultdict(list)
    for row in rows or []:
        if row.get("kind") != "ap":
            continue
        sid = str(row.get("shape_id") or "")
        if sid:
            groups[sid].append(row)
    for group in groups.values():
        if len(group) < 2:
            continue
        donor = next((g for g in group if g.get("visio_ip")), None)
        if not donor:
            _promote_ap_text_ips(group)
            donor = next((g for g in group if g.get("visio_ip")), None)
        if not donor:
            continue
        ip = str(donor.get("visio_ip") or "")
        from_src = str(donor.get("visio_ip_from") or "ap_text_sync")
        for row in group:
            if row.get("visio_ip"):
                continue
            _commit_ap_visio_ip(
                row,
                drawn=ip,
                from_src=from_src if from_src != "ap_text" else "ap_text_sync",
                shape_id=str(row.get("shape_id") or ""),
            )


def _fill_missing_ap_ips(rows: list[dict], shapes: list[dict] | None = None) -> None:
    """All sites: ap_text → switch stack → reglue → under_ap → column fill."""
    _promote_ap_text_ips(rows)
    _promote_switch_stack_ips(rows)
    _sync_same_shape_ap_ips(rows)
    _sync_alias_ap_ips(rows)
    boxes = _all_enclosure_boxes(shapes or [])
    page_aps = [r for r in rows if r.get("kind") == "ap"]
    missing = [ap for ap in (rows or []) if ap.get("kind") == "ap" and not ap.get("visio_ip")]
    for n, ap in enumerate(missing, 1):
        if n == 1 or n % 50 == 0 or n == len(missing):
            print(f"02a IP assign: fill missing {n}/{len(missing)}", flush=True)
        _reglue_lone_ip_under_ap(ap, page_aps, rows, boxes=boxes)
    _assign_ip_under_ap(rows, enclosure_boxes=boxes if boxes else None)
    _promote_ap_text_ips(rows)
    _promote_switch_stack_ips(rows)
    _sync_same_shape_ap_ips(rows)
    _sync_alias_ap_ips(rows)
    _promote_switch_stack_ips(rows, allow_override_reglue=True)


def _ctn_fill_missing_ips(rows: list[dict], shapes: list[dict] | None) -> None:
    """Unused: strict pages prefer blank over a wrong guess (kept for reference)."""
    return
    boxes = _all_enclosure_boxes(shapes or [])
    aps = [
        r
        for r in rows or []
        if r.get("kind") == "ap"
        and _is_strict_page_row(r)
        and not r.get("visio_ip")
        and r.get("x") is not None
    ]
    if not aps:
        return
    page_aps = [r for r in rows if r.get("kind") == "ap"]
    for ap in aps:
        _reglue_lone_ip_under_ap(ap, page_aps, rows, boxes=boxes)
    _assign_ip_under_ap(rows, enclosure_boxes=boxes)
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    for ap in aps:
        if ap.get("visio_ip"):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        ax, ay = _ap_xy(ap)
        ranked: list[tuple[float, str, dict]] = []
        for row in rows:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                str(row.get("text") or "")
            )
            if not ip or _ip_canon(ip) in taken:
                continue
            dx = abs(float(row["x"]) - ax)
            dy = ay - float(row["y"])
            if dx > 0.95 or dy < -0.10 or dy > 2.5:
                continue
            ranked.append((dx + dy, ip, row))
        ranked.sort(key=lambda item: item[0])
        if not ranked:
            continue
        pick = 0
        if len(ranked) > 1 and ranked[1][0] - ranked[0][0] < 0.05:
            pick = 0 if ranked[0][0] + 0.15 < ranked[1][0] else 1
            if len(ranked) <= pick:
                continue
        _score, ip, holder = ranked[pick]
        if not _ctn_sole_page_column_owner(ap, holder, rows):
            continue
        ap["visio_ip"] = _ip_canon(ip) or ip
        ap["visio_ip_read"] = "exact"
        ap["visio_ip_from"] = "ctn_fill_final"
        ap["visio_ip_shape_id"] = holder.get("shape_id") or ""
        ap["ip_vote_detail"] = "ctn_fill_final"
        taken.add(_ip_canon(ip) or ip)


def _ctn_prefer_ap_label_ports(rows: list[dict]) -> None:
    """Strict pages: switch/port on the AP icon label wins over dotted-box geometry guesses."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap):
            continue
        host, port, bracket, missing = _port_on_text(
            join_ap_spaces(ap.get("text") or "")
        )
        if not _is_valid_interface_port(port, ap.get("text") or ""):
            continue
        ap["switch_name"] = host or ap.get("switch_name") or ""
        ap["port"] = port
        ap["bracket"] = bracket or ap.get("bracket") or ""
        ap["has_interface"] = "yes"
        ap["pair_method"] = "same_label"
        ap["pair_confidence"] = "exact"
        ap["pair_score"] = 100
        if missing:
            ap["missing_space"] = True
            ap["follow_up"] = _merge_follow_up_bits(
                ap.get("follow_up") or "", "missing space before port"
            )


def _ctn_drop_untrusted_ips(rows: list[dict]) -> None:
    """Strict pages: keep drawn IPs on Links; subnet mismatches are flagged for 03 review."""
    return


def _ctn_enforce_client_segment(rows: list[dict], shapes: list[dict] | None) -> None:
    """Flag strict-page IPs outside the page client segment (do not blank Links)."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip") or not _is_strict_page_row(ap):
            continue
        if str(ap.get("visio_ip_from") or "") in {"ap_text", "under_ap"}:
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        seg = _page_segment_prefixes(rows, page, src)
        client = _client_segment_prefixes(seg)
        if not client:
            continue
        pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
        if pfx and pfx not in client:
            _ip_flag(ap, "ip_not_client_segment")


def _ctn_refill_voted_column_ips(rows: list[dict], shapes: list[dict] | None) -> None:
    """After strict-page quality strips: dotted-box IP election for APs still missing an IP."""
    boxes = _all_enclosure_boxes(shapes or [])
    if not boxes:
        return
    aps = [
        r
        for r in rows or []
        if r.get("kind") == "ap"
        and _is_strict_page_row(r)
        and not r.get("visio_ip")
        and r.get("x") is not None
    ]
    if not aps:
        return
    claimed: set[int] = set()
    for box in boxes:
        inside = [ap for ap in aps if _point_in_box(ap["x"], ap["y"], box)]
        if len(inside) < 1:
            continue
        _assign_column_ips(box, inside, rows, claimed, shapes)


def _ctn_strip_weak_ip_sources(rows: list[dict]) -> None:
    """Crowded strict pages: drop glue_reglue only (under_ap matches Visio: IP below icon)."""
    from visio_enclosure_ip import is_protected_ip_row

    for ap in rows or []:
        if ap.get("kind") != "ap" or not ap.get("visio_ip"):
            continue
        if is_protected_ip_row(ap):
            continue
        if not _is_strict_page_row(ap):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        if not _ctn_page_is_crowded(rows, page, src):
            continue
        if str(ap.get("visio_ip_from") or "") == "glue_reglue":
            _strip_ap_visio_ip(ap, audit="ctn_weak_ip_source")
            _ip_flag(ap, "ip_ctn_weak_source_stripped")


def _ctn_holder_ipv4(text: str) -> tuple[str, str]:
    """Strict-page IP callouts: lone box, glued repair, or short single-IP label."""
    lone = _lone_box_ipv4(text)
    if lone:
        return lone, _ip_canon(lone) or lone
    rep = _repair_glued_ipv4(text)
    if rep:
        drawn = _drawn_ip_token(text) or rep
        return drawn, _ip_canon(rep) or rep
    raw = (text or "").strip()
    if not raw or len(raw) > 36:
        return "", ""
    matches = IP_ADDR_RE.findall(raw)
    if len(matches) != 1:
        return "", ""
    ip = matches[0]
    if not all(p.isdigit() and 0 <= int(p) <= 255 for p in ip.split(".")):
        return "", ""
    return ip, _ip_canon(ip) or ip


def _ctn_page_ip_holders(rows: list[dict], page: str, src: str) -> list[tuple[str, dict]]:
    out: list[tuple[str, dict]] = []
    for row in rows or []:
        if row.get("kind") == "ap" or row.get("x") is None:
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        drawn, _canon = _ctn_holder_ipv4(str(row.get("text") or ""))
        if not drawn:
            continue
        out.append((drawn, row))
    return out


def _ctn_column_ip_candidates(
    ap: dict,
    holders: list[tuple[str, dict]],
    rows: list[dict],
) -> list[tuple[float, str, dict]]:
    """Strict pages: IP callout directly under the AP icon (same rule as human layout)."""
    ax, ay = _ap_xy(ap)
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    segment_prefixes = _page_segment_prefixes(rows, page, src)
    holder_prefixes = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
    ranked: list[tuple[float, str, dict]] = []
    for ip, row in holders:
        hx, hy = float(row["x"]), float(row["y"])
        dx = abs(hx - ax)
        gap = ay - hy
        vert = abs(gap)
        if dx > 1.05 or vert < 0.02 or vert > 2.65:
            continue
        col_tight = dx <= 0.72 and 0.02 <= vert <= 1.55
        score = vert + dx * 0.42
        if hy > ay + 0.04:
            score += 0.06
        if not col_tight:
            score += _holder_subnet_penalty(
                ip, segment_prefixes, holder_prefixes
            )
        score += _ip_sandwich_score_penalty(ap, row, rows)
        score += _ip_shape_id_score_penalty(ap, row, rows)
        a = _visio_shape_id_int(ap.get("shape_id"))
        h = _visio_shape_id_int(row.get("shape_id"))
        if a is not None and h is not None:
            gap = abs(h - a)
            if gap > 5 and dx > 0.55:
                score += 3.0 + gap * 0.08
            elif gap > 5:
                score += 1.5 + gap * 0.05
        if col_tight and 0.02 <= vert <= 1.55:
            score *= 0.92
        ranked.append((score, ip, row))
    ranked.sort(key=lambda item: item[0])
    return ranked


def _ctn_column_ip_edges(
    rows: list[dict],
    aps: list[dict],
    holders: list[tuple[str, dict]],
    *,
    max_score: float = 4.0,
    max_rank: int = 4,
) -> list[tuple[float, dict, str, dict]]:
    edges: list[tuple[float, dict, str, dict]] = []
    for ap in aps:
        ranked = _ctn_column_ip_candidates(ap, holders, rows)
        for score, ip, holder in ranked[:max_rank]:
            if score > max_score:
                break
            edges.append((score, ap, ip, holder))
    edges.sort(key=lambda item: item[0])
    return edges


def _ctn_greedy_column_assign(
    edges: list[tuple[float, dict, str, dict]],
    *,
    reserved_canon: set[str] | None = None,
    rows: list[dict] | None = None,
) -> set[int]:
    """Greedy 1:1 AP↔IP — lowest column score wins."""
    reserved = set(reserved_canon or set())
    used_ap: set[int] = set()
    used_canon: set[str] = set()
    for score, ap, ip, holder in sorted(edges, key=lambda item: item[0]):
        if id(ap) in used_ap:
            continue
        canon = _ip_canon(ip) or ip
        if canon in used_canon or canon in reserved:
            continue
        used_ap.add(id(ap))
        used_canon.add(canon)
        prev = str(ap.get("visio_ip") or "")
        if prev and _ip_canon(prev) != canon:
            _ip_flag(ap, "ip_ctn_column_override")
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        _ip_flag(ap, "ip_ctn_column_sensed")
    return used_ap


def _ctn_assign_page_column_ips(
    rows: list[dict],
    aps: list[dict],
    holders: list[tuple[str, dict]],
    *,
    max_score: float = 5.5,
    reserved_canon: set[str] | None = None,
) -> None:
    """Strict page: column-under-AP in visual reading order (top→bottom, left→right)."""
    taken_page = set(reserved_canon or set())
    ordered = sorted(
        aps,
        key=lambda row: (
            -(_ap_xy(row)[1] or 0.0),
            _ap_xy(row)[0] or 0.0,
            str(row.get("ap_name") or ""),
        ),
    )
    for ap in ordered:
        if str(ap.get("visio_ip_from") or "") == "ap_text" and ap.get("visio_ip"):
            canon = _ip_canon(str(ap.get("visio_ip") or "")) or str(
                ap.get("visio_ip") or ""
            )
            taken_page.add(canon)
            continue
        pool = [
            (ip, row)
            for ip, row in holders
            if (_ip_canon(ip) or ip) not in taken_page
        ]
        ranked = _ctn_column_ip_candidates(ap, pool, rows)
        picked: tuple[float, str, dict] | None = None
        for score, ip, holder in ranked:
            if score > max_score:
                break
            canon = _ip_canon(ip) or ip
            if canon in taken_page:
                continue
            picked = (score, ip, holder)
            break
        if not picked:
            continue
        _score, ip, holder = picked
        canon = _ip_canon(ip) or ip
        prev = str(ap.get("visio_ip") or "")
        if prev and _ip_canon(prev) != canon:
            _ip_flag(ap, "ip_ctn_column_override")
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        _ip_flag(ap, "ip_ctn_column_sensed")
        taken_page.add(canon)


def _ctn_rebalance_tight_column_ips(
    rows: list[dict],
    aps: list[dict],
    holders: list[tuple[str, dict]],
) -> None:
    """Give tight column matches priority over weaker reading-order steals."""
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    for ap in aps:
        if ap.get("visio_ip") or ap.get("x") is None:
            continue
        ranked = _ctn_column_ip_candidates(ap, holders, rows)
        if not ranked or ranked[0][0] > 1.05:
            continue
        want_score, want_ip, want_holder = ranked[0]
        want_canon = _ip_canon(want_ip) or want_ip
        owner = None
        for other in rows or []:
            if other.get("kind") != "ap" or not other.get("visio_ip"):
                continue
            if (_ip_canon(str(other.get("visio_ip") or "")) or "") != want_canon:
                continue
            if other is ap or other not in aps:
                continue
            owner = other
            break
        if not owner:
            continue
        o_ranked = _ctn_column_ip_candidates(owner, holders, rows)
        o_score = None
        for score, ip, _holder in o_ranked:
            if (_ip_canon(ip) or ip) == want_canon:
                o_score = score
                break
        if o_score is None or o_score <= want_score + 0.12:
            continue
        _strip_ap_visio_ip(owner, audit="ctn_column_rebalance")
        taken.discard(want_canon)
        pool = [
            (ip, row)
            for ip, row in holders
            if (_ip_canon(ip) or ip) not in taken
        ]
        o_ranked = _ctn_column_ip_candidates(owner, pool, rows)
        for score, ip, holder in o_ranked:
            if score > 7.0:
                break
            canon = _ip_canon(ip) or ip
            if canon == want_canon or canon in taken:
                continue
            _commit_ap_visio_ip(
                owner,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            _ip_flag(owner, "ip_ctn_column_sensed")
            taken.add(canon)
            break
        _commit_ap_visio_ip(
            ap,
            drawn=want_ip,
            from_src="under_ap",
            shape_id=str(want_holder.get("shape_id") or ""),
        )
        _ip_flag(ap, "ip_ctn_column_rebalanced")
        _ip_flag(ap, "ip_ctn_column_sensed")
        taken.add(want_canon)
    for ap in aps:
        if ap.get("visio_ip") or ap.get("x") is None:
            continue
        pool = [
            (ip, row)
            for ip, row in holders
            if (_ip_canon(ip) or ip) not in taken
        ]
        ranked = _ctn_column_ip_candidates(ap, pool, rows)
        for score, ip, holder in ranked:
            if score > 7.0:
                break
            canon = _ip_canon(ip) or ip
            if canon in taken:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_ctn_column_sensed")
            taken.add(canon)
            break


def _ctn_resolve_coincident_ap_columns(
    rows: list[dict],
    aps: list[dict],
    holders: list[tuple[str, dict]],
) -> None:
    """Two AP icons share one anchor: assign distinct column IPs by name order."""
    from collections import defaultdict

    groups: dict[tuple[float, float], list[dict]] = defaultdict(list)
    for ap in aps:
        if ap.get("x") is None:
            continue
        ax, ay = _ap_xy(ap)
        groups[(round(ax, 4), round(ay, 4))].append(ap)
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    for _key, group in groups.items():
        if len(group) < 2:
            continue
        group.sort(key=lambda row: str(row.get("ap_name") or ""))
        for ap in group:
            if ap.get("visio_ip"):
                continue
            ranked = _ctn_column_ip_candidates(ap, holders, rows)
            for score, ip, holder in ranked:
                if score > 5.5:
                    break
                canon = _ip_canon(ip) or ip
                if canon in taken:
                    continue
                taken.add(canon)
                _commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src="under_ap",
                    shape_id=str(holder.get("shape_id") or ""),
                )
                _ip_flag(ap, "ip_ctn_coincident_stack")
                break


def _ctn_enforce_wireless_page_subnet(rows: list[dict]) -> None:
    """Replace strict-page visio_ip outside the page wireless /24 with column client IP if found."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or not ap.get("visio_ip"):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        client = _client_segment_prefixes(_page_segment_prefixes(rows, page, src))
        if not client:
            continue
        pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
        if pfx and pfx in client:
            continue
        holders = _holders_in_page_client(
            rows, page, src, _ctn_page_ip_holders(rows, page, src)
        )
        taken = {
            _ip_canon(str(r.get("visio_ip") or ""))
            for r in rows or []
            if r.get("kind") == "ap" and r.get("visio_ip") and r is not ap
        }
        pool = [
            (ip, row)
            for ip, row in holders
            if (_ip_canon(ip) or ip) not in taken
        ]
        from visio_tripod_vote import build_ip_election_context, elect_ip_for_ap

        inside = [
            r
            for r in rows or []
            if r.get("kind") == "ap"
            and r.get("x") is not None
            and str(r.get("page") or "") == page
            and (not src or str(r.get("source_file") or "") == src)
        ]
        holder_pfx = {_ip_prefix24(ip) for ip, _ in pool if _ip_prefix24(ip)}
        multi_holder = len(inside) >= 2 and len(pool) >= 2 and len(holder_pfx) >= 2
        box = _page_vote_box(ap, rows)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=[],
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(_page_segment_prefixes(rows, page, src)),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
        )
        ip, holder, n_pass, _margin, detail = elect_ip_for_ap(ap, pool, ctx)
        min_pass = 8 if multi_holder else 6
        if not ip or int(n_pass or 0) < min_pass:
            _ip_flag(ap, "ip_not_client_segment")
            continue
        _strip_ap_visio_ip(ap, audit="ctn_off_page_client")
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{detail};ctn_subnet_vote"
        _ip_flag(ap, "ip_ctn_column_sensed")


def _ctn_snapshot_wrong_segment_ips(rows: list[dict]) -> None:
    """Remember pre-column strict-page IPs outside page client /24 (may restore if column leaves blank)."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or not ap.get("visio_ip"):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        client = _client_segment_prefixes(_page_segment_prefixes(rows, page, src))
        if not client:
            continue
        pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
        if pfx and pfx in client:
            continue
        ap["_ctn_wrong_seg_ip"] = {
            "visio_ip": str(ap.get("visio_ip") or ""),
            "visio_ip_drawn": str(ap.get("visio_ip_drawn") or ""),
            "visio_ip_from": str(ap.get("visio_ip_from") or "under_ap"),
            "visio_ip_shape_id": str(ap.get("visio_ip_shape_id") or ""),
        }


def _ctn_restore_wrong_segment_fallback(rows: list[dict]) -> None:
    """If column logic left a row blank, keep the old IP for 03 review (flagged)."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or ap.get("visio_ip"):
            continue
        snap = ap.pop("_ctn_wrong_seg_ip", None)
        if not snap or not snap.get("visio_ip"):
            continue
        snap_ip = str(snap.get("visio_ip") or "")
        if _ip_is_management_range(snap_ip):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        client = _client_segment_prefixes(_page_segment_prefixes(rows, page, src))
        pfx = _ip_prefix24(snap_ip)
        if client and pfx and pfx not in client:
            continue
        ap["visio_ip"] = snap["visio_ip"]
        if snap.get("visio_ip_drawn"):
            ap["visio_ip_drawn"] = snap["visio_ip_drawn"]
        ap["visio_ip_from"] = snap.get("visio_ip_from") or "under_ap"
        ap["visio_ip_shape_id"] = snap.get("visio_ip_shape_id") or ""
        _ip_flag(ap, "ip_not_client_segment")
        _ip_flag(ap, "ip_ctn_legacy_segment_keep")


def _ctn_authoritative_column_ips(rows: list[dict]) -> None:
    """Strict pages: final pass — column-under-AP wins over dotted_box / tripod voting."""
    from visio_enclosure_ip import is_protected_ip_row

    _ctn_snapshot_wrong_segment_ips(rows)
    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or ap.get("x") is None:
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        if str(ap.get("visio_ip_from") or "") == "ap_text" and ap.get("visio_ip"):
            by_page.setdefault(key, []).append(ap)
            continue
        by_page.setdefault(key, []).append(ap)
    for key, aps in by_page.items():
        src, page = key
        holders = _holders_in_page_client(
            rows, page, src, _ctn_page_ip_holders(rows, page, src)
        )
        if not holders or not aps:
            continue
        client_pfx = _client_segment_prefixes(
            _page_segment_prefixes(rows, page, src)
        )
        for ap in aps:
            if is_protected_ip_row(ap):
                continue
            if str(ap.get("visio_ip_from") or "") == "ap_text":
                continue
            if client_pfx and ap.get("visio_ip"):
                pfx = _ip_prefix24(str(ap.get("visio_ip") or ""))
                if pfx and pfx not in client_pfx:
                    ranked_fix = _ctn_column_ip_candidates(ap, holders, rows)
                    taken_g = {
                        _ip_canon(str(r.get("visio_ip") or ""))
                        for r in rows or []
                        if r.get("kind") == "ap" and r.get("visio_ip") and r is not ap
                    }
                    taken_g.discard("")
                    can_replace = False
                    for score, fix_ip, _holder in ranked_fix[:4]:
                        if score > 4.0:
                            break
                        fix_canon = _ip_canon(fix_ip) or fix_ip
                        if fix_canon not in taken_g:
                            can_replace = True
                            break
                    _ip_flag(ap, "ip_not_client_segment")
                    if can_replace:
                        _strip_ap_visio_ip(ap, audit="ctn_column_reset")
            ranked_one = _ctn_column_ip_candidates(ap, holders, rows)
            best = (
                ranked_one[0]
                if ranked_one and ranked_one[0][0] <= 5.5
                else None
            )
            cur = _ip_canon(str(ap.get("visio_ip") or "")) or ""
            if best:
                want = _ip_canon(best[1]) or best[1]
                if cur and cur != want:
                    _strip_ap_visio_ip(ap, audit="ctn_column_reset")
            elif str(ap.get("visio_ip_from") or "") in {
                "dotted_box",
                "glue_reglue",
                "switch_stack",
                "catalog",
            }:
                if ap.get("visio_ip"):
                    _strip_ap_visio_ip(ap, audit="ctn_column_reset")
        reserved = {
            _ip_canon(str(ap.get("visio_ip") or ""))
            for ap in aps
            if ap.get("visio_ip")
        }
        reserved.discard("")
        need = [
            ap
            for ap in aps
            if not (
                str(ap.get("visio_ip_from") or "") == "ap_text" and ap.get("visio_ip")
            )
            and not ap.get("visio_ip")
        ]
        if need:
            _ctn_assign_page_column_ips(
                rows, need, holders, reserved_canon=reserved, max_score=5.5
            )
        still = [
            ap
            for ap in aps
            if not ap.get("visio_ip")
            and str(ap.get("visio_ip_from") or "") != "ap_text"
        ]
        if still:
            reserved = {
                _ip_canon(str(ap.get("visio_ip") or ""))
                for ap in rows or []
                if ap.get("kind") == "ap" and ap.get("visio_ip")
            }
            reserved.discard("")
            _ctn_assign_page_column_ips(
                rows, still, holders, reserved_canon=reserved, max_score=6.5
            )
        _ctn_rebalance_tight_column_ips(rows, aps, holders)
        _ctn_resolve_coincident_ap_columns(rows, aps, holders)
        left = [ap for ap in aps if not ap.get("visio_ip") and ap.get("x") is not None]
        if left:
            taken_cur = {
                _ip_canon(str(r.get("visio_ip") or ""))
                for r in rows or []
                if r.get("kind") == "ap" and r.get("visio_ip")
            }
            taken_cur.discard("")
            pool = [
                (ip, row)
                for ip, row in holders
                if (_ip_canon(ip) or ip) not in taken_cur
            ]
            if pool:
                _ctn_assign_page_column_ips(rows, left, pool, max_score=7.0)


def _ctn_fill_remaining_column_ips(rows: list[dict]) -> None:
    """Strict pages: fill APs still missing an IP after authoritative column pass."""
    need: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or ap.get("visio_ip"):
            continue
        if ap.get("x") is None:
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        need.setdefault(key, []).append(ap)
    if not need:
        return
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    for key, aps in need.items():
        src, page = key
        holders = [
            (ip, row)
            for ip, row in _holders_in_page_client(
                rows, page, src, _ctn_page_ip_holders(rows, page, src)
            )
            if (_ip_canon(ip) or ip) not in taken
        ]
        if not holders:
            continue
        edges = _ctn_column_ip_edges(
            rows, aps, holders, max_score=5.5, max_rank=6
        )
        used = _ctn_greedy_column_assign(edges, reserved_canon=taken, rows=rows)
        for ap in aps:
            if id(ap) in used:
                ip = str(ap.get("visio_ip") or "")
                if ip:
                    taken.add(_ip_canon(ip) or ip)
        ordered = sorted(
            aps,
            key=lambda row: (
                -(_ap_xy(row)[1] or 0.0),
                _ap_xy(row)[0] or 0.0,
                str(row.get("ap_name") or ""),
            ),
        )
        for ap in ordered:
            if ap.get("visio_ip"):
                continue
            pool = [
                (ip, row)
                for ip, row in _holders_in_page_client(
                    rows, page, src, _ctn_page_ip_holders(rows, page, src)
                )
                if (_ip_canon(ip) or ip) not in taken
            ]
            ranked = _ctn_column_ip_candidates(ap, pool, rows)
        for score, ip, holder in ranked:
            if score > 7.0:
                break
            canon = _ip_canon(ip) or ip
            if canon in taken:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_ctn_column_sensed")
            taken.add(canon)
            break


def _ctn_ip_in_client_segment(ap: dict, ip: str, rows: list[dict], page: str, src: str) -> bool:
    if not _is_strict_page_row(ap):
        return True
    client = _client_segment_prefixes(_page_segment_prefixes(rows, page, src))
    if not client:
        return True
    pfx = _ip_prefix24(ip)
    return bool(pfx and pfx in client)


def _ctn_purge_off_client_ips(rows: list[dict]) -> None:
    """Drop strict-page visio_ip outside the page client /24 (except ap_text on the label)."""
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap) or not ap.get("visio_ip"):
            continue
        if str(ap.get("visio_ip_from") or "") == "ap_text":
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        if _ctn_ip_in_client_segment(ap, str(ap.get("visio_ip") or ""), rows, page, src):
            continue
        _strip_ap_visio_ip(ap, audit="ctn_off_client_purge")
        _ip_flag(ap, "ip_not_client_segment")


def _ctn_final_blank_ip_pass(
    rows: list[dict], shapes: list[dict] | None
) -> None:
    """Strict-page APs still missing visio_ip: loose column, then dotted-box election."""
    from visio_tripod_vote import build_ip_election_context, elect_ip_for_ap

    enc = [
        r
        for r in rows or []
        if r.get("x") is not None and (r.get("dotted_box") or r.get("four_line_frame"))
    ]
    boxes = _all_enclosure_boxes(enc)
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    need = [
        ap
        for ap in rows or []
        if ap.get("kind") == "ap"
        and _is_strict_page_row(ap)
        and ap.get("x") is not None
        and not ap.get("visio_ip")
        and str(ap.get("visio_ip_from") or "") != "ap_text"
    ]
    for ap in need:
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        pool = [
            (ip, row)
            for ip, row in _holders_in_page_client(
                rows, page, src, _ctn_page_ip_holders(rows, page, src)
            )
            if (_ip_canon(ip) or ip) not in taken
        ]
        ranked = _ctn_column_ip_candidates(ap, pool, rows)
        for score, ip, holder in ranked:
            if score > 7.0:
                break
            canon = _ip_canon(ip) or ip
            if canon in taken:
                continue
            if not _ctn_ip_in_client_segment(ap, ip, rows, page, src):
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            _ip_flag(ap, "ip_ctn_blank_column_fill")
            taken.add(canon)
            break
        ranked_all = _ctn_column_ip_candidates(
            ap,
            _holders_in_page_client(
                rows, page, src, _ctn_page_ip_holders(rows, page, src)
            ),
            rows,
        )
        if not ap.get("visio_ip") and ranked_all:
            page_holders = _holders_in_page_client(
                rows, page, src, _ctn_page_ip_holders(rows, page, src)
            )
            for want_score, want_ip, want_holder in ranked_all:
                if want_score > 7.0:
                    break
                want_canon = _ip_canon(want_ip) or want_ip
                if want_canon in taken:
                    continue
                if not _ctn_ip_in_client_segment(ap, want_ip, rows, page, src):
                    continue
                _commit_ap_visio_ip(
                    ap,
                    drawn=want_ip,
                    from_src="under_ap",
                    shape_id=str(want_holder.get("shape_id") or ""),
                )
                _ip_flag(ap, "ip_ctn_blank_column_fill")
                taken.add(want_canon)
                break
            for want_score, want_ip, want_holder in ranked_all:
                if want_score > 7.0:
                    break
                want_canon = _ip_canon(want_ip) or want_ip
                if not _ctn_ip_in_client_segment(ap, want_ip, rows, page, src):
                    continue
                owner = None
                for other in rows or []:
                    if other.get("kind") != "ap" or not other.get("visio_ip"):
                        continue
                    if (_ip_canon(str(other.get("visio_ip") or "")) or "") != want_canon:
                        continue
                    if other is ap:
                        continue
                    owner = other
                    break
                if owner:
                    o_score = None
                    for os, oip, _ in _ctn_column_ip_candidates(
                        owner, page_holders, rows
                    ):
                        if (_ip_canon(oip) or oip) == want_canon:
                            o_score = os
                            break
                    if o_score is not None and o_score > want_score + 0.08:
                        _strip_ap_visio_ip(owner, audit="ctn_blank_tight_steal")
                        taken.discard(want_canon)
                        for score, ip, holder in _ctn_column_ip_candidates(
                            owner,
                            [
                                (ip, row)
                                for ip, row in page_holders
                                if (_ip_canon(ip) or ip) not in taken
                                and (_ip_canon(ip) or ip) != want_canon
                            ],
                            rows,
                        ):
                            if score > 6.5:
                                break
                            canon = _ip_canon(ip) or ip
                            if canon in taken:
                                continue
                            _commit_ap_visio_ip(
                                owner,
                                drawn=ip,
                                from_src="under_ap",
                                shape_id=str(holder.get("shape_id") or ""),
                            )
                            taken.add(canon)
                            break
                        _commit_ap_visio_ip(
                            ap,
                            drawn=want_ip,
                            from_src="under_ap",
                            shape_id=str(want_holder.get("shape_id") or ""),
                        )
                        _ip_flag(ap, "ip_ctn_blank_tight_steal")
                        taken.add(want_canon)
                elif want_canon not in taken:
                    _commit_ap_visio_ip(
                        ap,
                        drawn=want_ip,
                        from_src="under_ap",
                        shape_id=str(want_holder.get("shape_id") or ""),
                    )
                    _ip_flag(ap, "ip_ctn_blank_tight_steal")
                    taken.add(want_canon)
                if ap.get("visio_ip"):
                    break
        if ap.get("visio_ip") or int(ap.get("ip_vote_pass") or 0) < 6:
            continue
        ap_box = None
        for box in boxes:
            if not _point_in_box(ap["x"], ap["y"], box):
                continue
            if str(box.get("page") or "") != page:
                continue
            if src and str(box.get("source_file") or "") != src:
                continue
            ap_box = box
            break
        if not ap_box:
            continue
        inside = [
            r
            for r in rows or []
            if r.get("kind") == "ap"
            and r.get("x") is not None
            and _point_in_box(r["x"], r["y"], ap_box)
        ]
        holders = _box_ip_holders(ap_box, rows)
        if not holders:
            continue
        segment_prefixes = _page_segment_prefixes(rows, page, src)
        client = _client_segment_prefixes(segment_prefixes)
        holders = _holders_in_page_client(rows, page, src, holders)
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(inside) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=ap_box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
        )
        ip, holder, n_pass, _margin, detail = elect_ip_for_ap(ap, holders, ctx)
        if not ip or int(n_pass or 0) < 6:
            continue
        canon = _ip_canon(ip) or ip
        if canon in taken:
            continue
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="dotted_box",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_detail"] = f"{detail};ctn_blank_vote_fill"
        taken.add(canon)


def _non_ctn_page_column_fill(rows: list[dict]) -> None:
    """Crowded non-strict pages: assign unread APs via tight column-under-AP."""
    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or _is_strict_page_row(ap) or ap.get("visio_ip"):
            continue
        if ap.get("x") is None:
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)
    if not by_page:
        return
    for (src, page), aps in by_page.items():
        holders: list[tuple[str, dict]] = []
        for row in rows or []:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            ip = _lone_box_ipv4(str(row.get("text") or "")) or _repair_glued_ipv4(
                str(row.get("text") or "")
            )
            if ip:
                holders.append((ip, row))
        if not holders:
            continue
        taken = {
            _ip_canon(str(r.get("visio_ip") or ""))
            for r in rows or []
            if r.get("kind") == "ap" and r.get("visio_ip")
        }
        taken.discard("")
        ordered = sorted(
            aps,
            key=lambda row: (
                -(_ap_xy(row)[1] or 0.0),
                _ap_xy(row)[0] or 0.0,
                str(row.get("ap_name") or ""),
            ),
        )
        for ap in ordered:
            if ap.get("visio_ip"):
                continue
            pool = [
                (ip, row)
                for ip, row in holders
                if (_ip_canon(ip) or ip) not in taken
            ]
            ranked = _ctn_column_ip_candidates(ap, pool, rows)
            for score, ip, holder in ranked:
                if score > 7.0:
                    break
                canon = _ip_canon(ip) or ip
                if canon in taken:
                    continue
                _commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src="under_ap",
                    shape_id=str(holder.get("shape_id") or ""),
                )
                _ip_flag(ap, "ip_non_ctn_column_fill")
                taken.add(canon)
                break


def _fill_non_ctn_blank_ap_ips(
    rows: list[dict], shapes: list[dict] | None
) -> None:
    """Non-strict-page AP rows still missing visio_ip (e.g. crowded stack boxes)."""
    boxes = _all_enclosure_boxes(shapes or [])
    page_aps = [r for r in rows or [] if r.get("kind") == "ap"]
    for ap in rows or []:
        if ap.get("kind") != "ap" or ap.get("visio_ip") or ap.get("x") is None:
            continue
        if _is_strict_page_row(ap):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        for box in boxes:
            if not _point_in_box(ap["x"], ap["y"], box):
                continue
            if str(box.get("page") or "") != page:
                continue
            if src and str(box.get("source_file") or "") != src:
                continue
            inside = [
                r
                for r in rows or []
                if r.get("kind") == "ap"
                and r.get("x") is not None
                and _point_in_box(r["x"], r["y"], box)
            ]
            holders = _box_ip_holders(box, rows)
            if not holders:
                continue
            if _assign_single_ap_box_ip_by_vote(
                ap, box, inside, rows, shapes or [], holders
            ):
                break
        if not ap.get("visio_ip"):
            _reglue_lone_ip_under_ap(ap, page_aps, rows, boxes=boxes)
    _non_ctn_page_column_fill(rows)
    _assign_ip_under_ap(rows, enclosure_boxes=boxes)
    non_ctn_aps = [
        r for r in rows or [] if r.get("kind") == "ap" and not _is_strict_page_row(r)
    ]
    _promote_switch_stack_ips(non_ctn_aps)
    _promote_ap_text_ips(non_ctn_aps)
    _sync_same_shape_ap_ips(rows)
    _sync_alias_ap_ips(rows)


def _ctn_column_fill_blanks(rows: list[dict]) -> None:
    """Strict pages: column pairing for APs still missing visio_ip (client segment only)."""
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    need = [
        ap
        for ap in rows or []
        if ap.get("kind") == "ap"
        and _is_strict_page_row(ap)
        and ap.get("x") is not None
        and not ap.get("visio_ip")
        and str(ap.get("visio_ip_from") or "") != "ap_text"
    ]
    if not need:
        return
    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in need:
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)
    for key, aps in by_page.items():
        src, page = key
        holders = _holders_in_page_client(
            rows, page, src, _ctn_page_ip_holders(rows, page, src)
        )
        if not holders:
            continue
        _ctn_assign_page_column_ips(
            rows,
            aps,
            [(ip, row) for ip, row in holders if (_ip_canon(ip) or ip) not in taken],
            reserved_canon=set(taken),
            max_score=6.5,
        )
        for ap in aps:
            ip = str(ap.get("visio_ip") or "")
            if ip:
                taken.add(_ip_canon(ip) or ip)


def _ctn_recommit_passed_votes(rows: list[dict], shapes: list[dict] | None) -> None:
    """Strict pages: restore dotted-box election winners stripped by older export rules."""
    from visio_tripod_vote import build_ip_election_context, elect_ip_for_ap

    boxes = _all_enclosure_boxes(shapes or [])
    if not boxes:
        return
    taken = {
        _ip_canon(str(r.get("visio_ip") or ""))
        for r in rows or []
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    need = [
        ap
        for ap in rows or []
        if ap.get("kind") == "ap"
        and _is_strict_page_row(ap)
        and ap.get("x") is not None
        and not ap.get("visio_ip")
        and int(ap.get("ip_vote_pass") or 0) >= 6
        and "pass" in str(ap.get("ip_vote_detail") or "")
    ]
    if not need:
        return
    for box in boxes:
        inside = [ap for ap in need if _point_in_box(ap["x"], ap["y"], box)]
        if not inside:
            continue
        holders = _box_ip_holders(box, rows)
        if not holders:
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        segment_prefixes = _page_segment_prefixes(rows, page, src)
        client = _client_segment_prefixes(segment_prefixes)
        holder_pfx = {_ip_prefix24(ip) for ip, _ in holders if _ip_prefix24(ip)}
        multi_holder = len(inside) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=box,
            inside=inside,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=_tripod_vote_helpers(),
            ctn_fill_all=True,
        )
        for ap in inside:
            if ap.get("visio_ip"):
                continue
            ip, holder, n_pass, _margin, detail = elect_ip_for_ap(ap, holders, ctx)
            if not ip or int(n_pass or 0) < 6:
                continue
            canon = _ip_canon(ip) or ip
            if canon in taken:
                continue
            _commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="dotted_box",
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_vote_pass"] = n_pass
            ap["ip_vote_detail"] = f"{detail};ctn_recommit"
            taken.add(canon)
            pfx = _ip_prefix24(ip)
            if client and pfx and pfx not in client:
                _ip_flag(ap, "ip_not_client_segment")
    still = [
        ap
        for ap in need
        if not ap.get("visio_ip")
        and int(ap.get("ip_vote_pass") or 0) >= 6
    ]
    for ap in still:
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        holders = [
            (ip, row)
            for ip, row in _ctn_page_ip_holders(rows, page, src)
            if (_ip_canon(ip) or ip) not in taken
        ]
        ranked = _ctn_column_ip_candidates(ap, holders, rows)
        pick = None
        for score, ip, holder in ranked:
            if score > 6.5:
                break
            if (_ip_canon(ip) or ip) in taken:
                continue
            pick = (score, ip, holder)
            break
        if not pick:
            continue
        _score, ip, holder = pick
        canon = _ip_canon(ip) or ip
        _commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail') or ''};ctn_column_recommit"
        _ip_flag(ap, "ip_ctn_column_sensed")
        taken.add(canon)


def _ctn_promote_under_ap_over_dotted(
    rows: list[dict], shapes: list[dict] | None = None
) -> None:
    """Strict pages: prefer IP below the AP icon; keep dotted_box IP when under_ap cannot pair."""
    boxes = _all_enclosure_boxes(shapes or [])
    _assign_ip_under_ap(rows, enclosure_boxes=boxes)
    saved: dict[int, dict] = {}
    for ap in rows or []:
        if ap.get("kind") != "ap" or not _is_strict_page_row(ap):
            continue
        if str(ap.get("visio_ip_from") or "") != "dotted_box" or not ap.get("visio_ip"):
            continue
        saved[id(ap)] = {
            "visio_ip": ap.get("visio_ip"),
            "visio_ip_read": ap.get("visio_ip_read"),
            "visio_ip_from": ap.get("visio_ip_from"),
            "visio_ip_shape_id": ap.get("visio_ip_shape_id"),
        }
        _strip_ap_visio_ip(ap, audit="ctn_try_under_ap")
    if saved:
        _assign_ip_under_ap(rows, enclosure_boxes=boxes)
        for ap in rows or []:
            snap = saved.get(id(ap))
            if not snap:
                continue
            if ap.get("visio_ip") and str(ap.get("visio_ip_from") or "") == "under_ap":
                continue
            ap["visio_ip"] = snap["visio_ip"]
            ap["visio_ip_read"] = snap.get("visio_ip_read") or ""
            ap["visio_ip_from"] = snap.get("visio_ip_from") or "dotted_box"
            ap["visio_ip_shape_id"] = snap.get("visio_ip_shape_id") or ""


def _ctn_strict_blank_uncertain_ips(rows: list[dict]) -> None:
    """Strict pages only: drop IP when crowded-box geometry is not sole-owner confident."""
    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        if not _is_strict_page_row(ap):
            continue
        if not ap.get("visio_ip"):
            continue
        flags = str(ap.get("visio_ip_flags") or "")
        from_src = str(ap.get("visio_ip_from") or "")
        if from_src == "ap_text":
            continue
        if "ip_multi_holder_box" in flags:
            _strip_ap_visio_ip(ap, audit="ctn_uncertain_ip_pairing")
            _ip_flag(ap, "ip_ctn_strict_blank")
            extra = list(ap.pop("_visio_ip_flags_extra", None) or [])
            if extra:
                merged = sorted(set(flags.split(";") + extra))
                ap["visio_ip_flags"] = ";".join(x for x in merged if x)


def _pair_potential_ports(rows: list[dict], shapes: list[dict]) -> None:
    """Pair potential-ap rows to unused port labels → potential-interface.

    Confirmed interfaces are never reused. Results are for human verification.
    """
    MARGIN = 0.12
    aps = [row for row in rows if row.get("kind") == "potential-ap" and row.get("x") is not None]
    if not aps:
        return
    for ap in aps:
        ap.setdefault("pair_method", "")
        ap.setdefault("pair_confidence", "")
        ap.setdefault("pair_score", "")
        ap.setdefault("has_interface", "no")
        ap["_anchor"] = _image_center(ap, shapes) or (ap["x"], ap["y"])

    labels = []
    for row in rows:
        # Only free port-like labels (never confirmed interface / potential-interface)
        if row.get("kind") not in {"switch-port", "switch-link"} or row.get("x") is None:
            continue
        if not row.get("port"):
            host_probe, port_probe, bracket_probe, missing_probe = _port_on_text(row.get("text") or "")
            if not port_probe:
                continue
            row["switch_name"] = host_probe or row.get("switch_name") or ""
            row["port"] = port_probe
            row["bracket"] = bracket_probe or row.get("bracket") or ""
            row["missing_space"] = missing_probe
            row["model_only"] = _is_switch_model(row["switch_name"])
            row["kind"] = "switch-port" if row["switch_name"] else "switch-link"
        labels.append(row)

    used_aps: set[int] = set()
    used_labels: set[int] = set()
    boxes = _collect_dotted_boxes(shapes)

    def _give(ap: dict, label: dict, method: str, score: int) -> None:
        if label.get("model_only") or _is_switch_model(label.get("switch_name") or ""):
            score = min(int(score), 48)
            if "model" not in method:
                method = f"{method}_model"
        score = max(0, min(100, int(score)))
        confidence = _score_to_confidence(score)
        used_aps.add(id(ap))
        used_labels.add(id(label))
        ap["switch_name"] = label.get("switch_name") or ap.get("switch_name") or ""
        ap["port"] = label.get("port") or ""
        ap["bracket"] = label.get("bracket") or ""
        ap["pair_method"] = f"potential_{method}"
        ap["pair_confidence"] = confidence
        ap["pair_score"] = score
        ap["has_interface"] = "yes"
        ap["follow_up"] = _merge_follow_up_bits(
            ap.get("follow_up") or "",
            label.get("follow_up") or "",
            "VERIFY potential AP<->interface pair",
        )
        label["kind"] = "potential-interface"
        label["ap_name"] = ap.get("ap_name") or ""
        label["switch_name"] = ap["switch_name"]
        label["port"] = ap["port"]
        label["bracket"] = ap.get("bracket") or label.get("bracket") or ""
        label["pair_method"] = ap["pair_method"]
        label["pair_confidence"] = confidence
        label["pair_score"] = score
        label["has_interface"] = "yes"
        label["follow_up"] = ap["follow_up"]

    # Tier A: unique 1 AP + 1 free port inside same dashed / 4-line box
    for box in sorted(boxes, key=lambda b: (b.get("w") or 0) * (b.get("h") or 0)):
        box_aps = [ap for ap in aps if id(ap) not in used_aps and _point_in_box(ap["x"], ap["y"], box)]
        box_labels = [lb for lb in labels if id(lb) not in used_labels and _point_in_box(lb["x"], lb["y"], box)]
        if len(box_aps) == 1 and len(box_labels) == 1:
            bonus = _label_format_bonus(box_labels[0])
            _give(box_aps[0], box_labels[0], "box_1x1", 88 + min(5, bonus // 10))

    # Tier B: column match inside a box
    for box in boxes:
        free_aps = [ap for ap in aps if id(ap) not in used_aps and _point_in_box(ap["x"], ap["y"], box)]
        free_labels = [lb for lb in labels if id(lb) not in used_labels and _point_in_box(lb["x"], lb["y"], box)]
        for ap in list(free_aps):
            if id(ap) in used_aps:
                continue
            candidates = []
            for label in free_labels:
                if id(label) in used_labels or not _column_match(ap, label):
                    continue
                gap = _distance((label["x"], label["y"]), (ap["x"], ap["y"]))
                candidates.append((gap, label))
            candidates.sort(key=lambda item: item[0])
            if not candidates:
                continue
            if len(candidates) > 1 and candidates[1][0] - candidates[0][0] < MARGIN:
                continue
            label = candidates[0][1]
            rivals = [
                (_distance((label["x"], label["y"]), (other["x"], other["y"])), other)
                for other in free_aps
                if id(other) not in used_aps and _column_match(other, label)
            ]
            rivals.sort(key=lambda item: item[0])
            if not rivals or rivals[0][1] is not ap:
                continue
            if len(rivals) > 1 and rivals[1][0] - rivals[0][0] < MARGIN:
                continue
            _give(ap, label, "box_column", 78 + min(4, _label_format_bonus(label) // 10))

    # Tier C: nearest unique port above/beside the potential AP
    nearest: list[tuple] = []
    for ap in aps:
        if id(ap) in used_aps:
            continue
        anchor = ap.get("_anchor") or (ap["x"], ap["y"])
        ranked = []
        for label in labels:
            if id(label) in used_labels:
                continue
            gap = _distance(anchor, (label["x"], label["y"]))
            if gap > 1.35:
                continue
            ranked.append((gap, -_label_format_bonus(label), label))
        ranked.sort(key=lambda item: (item[0], item[1]))
        if not ranked:
            continue
        if len(ranked) > 1 and ranked[1][0] - ranked[0][0] < 0.22:
            continue
        label = ranked[0][2]
        ap_rivals = sorted(
            (
                (_distance(other.get("_anchor") or (other["x"], other["y"]), (label["x"], label["y"])), other)
                for other in aps
                if id(other) not in used_aps
            ),
            key=lambda item: item[0],
        )
        if not ap_rivals or ap_rivals[0][1] is not ap:
            continue
        if len(ap_rivals) > 1 and ap_rivals[1][0] - ap_rivals[0][0] < 0.22:
            continue
        fmt = _label_format_bonus(label)
        score = 28 + min(8, fmt // 4) - min(10, int(ranked[0][0] * 5))
        nearest.append((ranked[0][0], -score, ap, label, max(14, min(40, score))))

    nearest.sort(key=lambda item: (item[0], item[1]))
    for _gap, _ns, ap, label, score in nearest:
        if id(ap) in used_aps or id(label) in used_labels:
            continue
        _give(ap, label, "nearest_location", score)

    for ap in aps:
        ap["has_interface"] = "yes" if ap.get("port") else "no"


def _vsd_stream(document: bytes, parser: VsdParser, ptr) -> bytes:
    if ptr.fmt & 2:
        return parser._decompress_stream(document, ptr.offset, ptr.length)
    end = min(ptr.offset + ptr.length, len(document))
    return document[ptr.offset:end]


def _vsd_pointer_block(stream: bytes, compressed: bool) -> tuple[list, list[int]]:
    shift = 4 if compressed else 0
    if len(stream) < shift + 4:
        return [], []
    offset_val = struct.unpack_from("<I", stream, shift)[0]
    seek = offset_val + shift - 4
    if seek < 0 or seek + 8 > len(stream):
        return [], []
    list_size = struct.unpack_from("<I", stream, seek)[0]
    count = struct.unpack_from("<i", stream, seek + 4)[0]
    pos = seek + 12
    pointers = []
    for _ in range(max(0, count)):
        if pos + 18 > len(stream):
            break
        ptr, pos = _read_pointer(stream, pos)
        pointers.append(ptr)
    order = []
    if 0 < list_size <= len(pointers) and pos + list_size * 4 <= len(stream):
        order = [struct.unpack_from("<I", stream, pos + 4 * item)[0] for item in range(list_size)]
        if any(slot >= len(pointers) for slot in order):
            order = []
    return pointers, order


def _vsd_text(blob: bytes, fmt: int) -> str:
    start = 8 if fmt & 2 else 4
    chars = []
    index = start
    while index + 1 < len(blob):
        code = struct.unpack_from("<H", blob, index)[0]
        index += 2
        if code == 0:
            break
        chars.append(chr(code) if 32 <= code < 0x300 else " ")
    return clean("".join(chars))


def _vsd_name_index(blob: bytes) -> dict[int, int]:
    if len(blob) < 8:
        return {}
    _size, count = struct.unpack_from("<II", blob, 0)
    start = 8
    if not (0 < count <= 400 and start + count * 13 <= len(blob) + 1):
        count = struct.unpack_from("<I", blob, 0)[0]
        start = 4
        if not (0 < count <= 400 and start + count * 13 <= len(blob) + 1):
            return {}
    mapping = {}
    pos = start
    for _ in range(count):
        if pos + 12 > len(blob):
            break
        name_id, _other, element_id = struct.unpack_from("<III", blob, pos)
        mapping[element_id] = name_id
        pos += 13
    return mapping


def vsd_page_labels(path: Path) -> list[dict]:
    raw = path.read_bytes()
    ole = olefile.OleFileIO(BytesIO(raw))
    try:
        document = ole.openstream("VisioDocument").read()
    finally:
        ole.close()
    parser = VsdParser(raw)
    trailer_ptr, _ = _read_pointer(document, 0x24)
    trailer, _order = _vsd_pointer_block(_vsd_stream(document, parser, trailer_ptr), bool(trailer_ptr.fmt & 2))
    name_ptr = next((ptr for ptr in trailer if ptr.ptr_type == VSD_NAME_LIST2), None)
    pages_ptr = next((ptr for ptr in trailer if ptr.ptr_type == VSD_PAGES), None)
    if pages_ptr is None:
        return []
    titles = {}
    if name_ptr is not None:
        name_ptrs, _name_order = _vsd_pointer_block(_vsd_stream(document, parser, name_ptr), bool(name_ptr.fmt & 2))
        for index, ptr in enumerate(name_ptrs):
            if ptr.ptr_type == VSD_NAME2 and ptr.length:
                try:
                    titles[index] = _vsd_text(_vsd_stream(document, parser, ptr), ptr.fmt)
                except Exception:
                    continue
    page_ptrs, tab_order = _vsd_pointer_block(_vsd_stream(document, parser, pages_ptr), bool(pages_ptr.fmt & 2))
    names_by_slot = {}
    for ptr in page_ptrs:
        if ptr.ptr_type != VSD_NAMEIDX or not ptr.length:
            continue
        try:
            blob = _vsd_stream(document, parser, ptr)
        except Exception:
            continue
        for slot, name_id in _vsd_name_index(blob).items():
            title = titles.get(name_id, "")
            if title:
                names_by_slot[slot] = title
    tab_number = {}
    shown = 0
    ordered_slots = [
        slot for slot in tab_order
        if slot < len(page_ptrs) and page_ptrs[slot].ptr_type == VSD_PAGE and page_ptrs[slot].length
    ]
    if not ordered_slots:
        ordered_slots = [
            slot for slot, ptr in enumerate(page_ptrs)
            if ptr.ptr_type == VSD_PAGE and ptr.length and (ptr.fmt & 1)
        ]
    for slot in ordered_slots:
        shown += 1
        tab_number[slot] = shown
    labels = []
    for slot, ptr in enumerate(page_ptrs):
        if ptr.ptr_type != VSD_PAGE or ptr.length == 0:
            continue
        if slot not in tab_number:
            shown += 1
            tab_number[slot] = shown
        number = tab_number[slot]
        labels.append({"name": names_by_slot.get(slot) or f"Page {number}", "index": number})
    return labels


def _walk_vsd(shapes, origin, found: list[dict]) -> None:
    for shape in shapes:
        pin = shape.xform
        pin_x = (pin.pin_x or 0.0) if pin else 0.0
        pin_y = (pin.pin_y or 0.0) if pin else 0.0
        abs_x = pin_x if origin is None else origin[0] + pin_x
        abs_y = pin_y if origin is None else origin[1] + pin_y
        text = clean(shape.text)
        width = (pin.width or 0.0) if pin else 0.0
        height = (pin.height or 0.0) if pin else 0.0
        one = getattr(shape, "xform_1d", None)
        begin = end = None
        if one is not None:
            raw = ((one.begin_x, one.begin_y), (one.end_x, one.end_y))
            if origin is None:
                begin, end = raw
            else:
                shifted = (
                    (origin[0] + one.begin_x, origin[1] + one.begin_y),
                    (origin[0] + one.end_x, origin[1] + one.end_y),
                )
                raw_mid = ((raw[0][0] + raw[1][0]) / 2, (raw[0][1] + raw[1][1]) / 2)
                shifted_mid = ((shifted[0][0] + shifted[1][0]) / 2, (shifted[0][1] + shifted[1][1]) / 2)
                begin, end = raw if _distance(raw_mid, (abs_x, abs_y)) <= _distance(shifted_mid, (abs_x, abs_y)) else shifted
        left = abs_x - ((pin.loc_pin_x or 0.0) if pin else 0.0)
        bottom = abs_y - ((pin.loc_pin_y or 0.0) if pin else 0.0)
        if text or begin:
            found.append({
                "id": str(getattr(shape, "shape_id", "") or len(found)),
                "text": text,
                "w": width,
                "h": height,
                "center": (left + width / 2.0, bottom + height / 2.0),
                "left": left,
                "bottom": bottom,
                "begin": begin,
                "end": end,
                "arrow": False,
                "begin_arrow": False,
                "end_arrow": False,
                "type": "",
                "nameu": "",
                "line_pattern": None,
                "fill_pattern": None,
                "dotted_box": False,
            })
        _walk_vsd(shape.sub_shapes, (left, bottom), found)


def pages_from_vsd(path: Path) -> list[dict]:
    labels = vsd_page_labels(path)
    document = VsdParser(path.read_bytes()).parse()
    pages = []
    for index, page in enumerate(document.pages, 1):
        label = labels[index - 1] if index - 1 < len(labels) else {"name": f"Page {index}", "index": index}
        shapes = []
        _walk_vsd(page.shapes, None, shapes)
        pages.append({"name": label["name"], "index": label["index"], "shapes": shapes})
    return pages


def _shape_text(shape: ET.Element) -> str:
    parts = []
    for child in shape:
        if _local(child.tag) == "Text":
            parts.append("".join(child.itertext()))
    return clean(" ".join(parts))


def _cells(shape: ET.Element) -> dict:
    found = {}
    for child in shape:
        if _local(child.tag) == "Cell":
            found[child.attrib.get("N")] = child.attrib.get("V")
    return found


def _num(cells: dict, name: str):
    try:
        return float(cells[name])
    except (KeyError, TypeError, ValueError):
        return None


def _line_pattern_value(cells: dict):
    raw = cells.get("LinePattern")
    if raw is None or raw == "":
        return None
    try:
        return int(float(raw))
    except (TypeError, ValueError):
        return None


def _is_dotted_box_shape(width: float, height: float, begin, text: str, line_pattern, fill_pattern) -> bool:
    """Dashed/dotted rectangle used to group an AP with its access port."""
    if begin is not None:
        return False
    if width < 0.55 or height < 0.35:
        return False
    # Skip full-page frames
    if width > 10.5 or height > 10.5:
        return False
    if len((text or "").strip()) > 12:
        return False
    # Visio: 1 = solid, 2 = dash, 16 = another dash style used on these drawings
    if line_pattern is None or line_pattern in (0, 1):
        return False
    return True


def _walk_vsdx(
    element: ET.Element,
    origin,
    found: list[dict],
    pictures: list[dict] | None = None,
) -> None:
    for child in list(element):
        tag = _local(child.tag)
        if tag == "Shapes":
            _walk_vsdx(child, origin, found, pictures)
            continue
        if tag != "Shape":
            continue
        cells = _cells(child)
        pin_x = _num(cells, "PinX") or 0.0
        pin_y = _num(cells, "PinY") or 0.0
        loc_x = _num(cells, "LocPinX") or 0.0
        loc_y = _num(cells, "LocPinY") or 0.0
        width = _num(cells, "Width") or 0.0
        height = _num(cells, "Height") or 0.0
        abs_x = pin_x if origin is None else origin[0] + pin_x
        abs_y = pin_y if origin is None else origin[1] + pin_y
        left, bottom = abs_x - loc_x, abs_y - loc_y
        begin_x, begin_y = _num(cells, "BeginX"), _num(cells, "BeginY")
        end_x, end_y = _num(cells, "EndX"), _num(cells, "EndY")
        ox, oy = (0.0, 0.0) if origin is None else origin
        begin = end = None
        if None not in (begin_x, begin_y, end_x, end_y):
            begin = (ox + begin_x, oy + begin_y)
            end = (ox + end_x, oy + end_y)
        begin_arrow_raw = cells.get("BeginArrow") or ""
        end_arrow_raw = cells.get("EndArrow") or ""
        begin_arrow = begin_arrow_raw not in {"", "0"}
        end_arrow = end_arrow_raw not in {"", "0"}
        text = _shape_text(child)
        line_pattern = _line_pattern_value(cells)
        fill_pattern = cells.get("FillPattern")
        dotted = _is_dotted_box_shape(width, height, begin, text, line_pattern, fill_pattern)
        shape_type = child.attrib.get("Type") or ""
        shape_name = child.attrib.get("NameU") or child.attrib.get("Name") or ""
        # Pictures stay off the pairing list. IP assignment used to scan every
        # shape; putting AP photos in that list made step 02a look stuck.
        preview = {"w": width, "h": height, "type": shape_type, "nameu": shape_name}
        silent_symbol = (
            not text
            and begin is None
            and not dotted
            and 0.12 <= width <= 3.2
            and 0.12 <= height <= 3.8
            and (
                shape_type.casefold() == "foreign"
                or (_is_icon(preview) and _icon_name_hint_score(preview) > 0)
            )
        )
        record = {
                "id": child.attrib.get("ID", "") or str(len(found)),
                "text": text,
                "w": width,
                "h": height,
                "center": (left + width / 2.0, bottom + height / 2.0),
                "left": left,
                "bottom": bottom,
                "begin": begin,
                "end": end,
                # True for --> / <-- / <--> (any arrowhead). Plain ----- keeps False.
                "arrow": begin is not None and (begin_arrow or end_arrow),
                "begin_arrow": begin_arrow,
                "end_arrow": end_arrow,
                "type": shape_type,
                "nameu": shape_name,
                "line_pattern": line_pattern,
                "fill_pattern": fill_pattern,
                "dotted_box": dotted,
                "unique_id": child.attrib.get("UniqueID") or "",
            }
        if text or begin or dotted:
            found.append(record)
        elif silent_symbol and pictures is not None:
            pictures.append(record)
        for nested in child:
            if _local(nested.tag) == "Shapes":
                _walk_vsdx(nested, (left, bottom), found, pictures)


def _page_names(package: zipfile.ZipFile) -> list[str]:
    names = {name.lower(): name for name in package.namelist()}
    actual = names.get("visio/pages/pages.xml")
    if not actual:
        return []
    root = ET.fromstring(package.read(actual))
    found = []
    for page in root.iter():
        if _local(page.tag) == "Page" and page.attrib.get("Name"):
            found.append(page.attrib["Name"])
    return found


def pages_from_vsdx(path: Path) -> list[dict]:
    pages = []
    with zipfile.ZipFile(path) as package:
        titles = _page_names(package)
        files = sorted(
            (name for name in package.namelist() if re.fullmatch(r"visio/pages/page\d+\.xml", name, re.I)),
            key=lambda name: int(re.search(r"(\d+)", name).group(1)),
        )
        for index, page_file in enumerate(files, 1):
            root = ET.fromstring(package.read(page_file))
            shapes: list[dict] = []
            pictures: list[dict] = []
            _walk_vsdx(root, None, shapes, pictures)
            pages.append({
                "name": titles[index - 1] if index - 1 < len(titles) else f"Page {index}",
                "index": index,
                "shapes": shapes,
                "pictures": pictures,
            })
    return pages


def read_drawing(path: Path) -> tuple[list[dict], str]:
    if path.suffix.casefold() == ".vsd":
        return pages_from_vsd(path), "vsd"
    return pages_from_vsdx(path), "vsdx"


def _file_site(path: Path, folder_name: str) -> str:
    match = re.match(r"^([A-Za-z0-9]+)", path.stem)
    file_code = match.group(1).upper() if match else ""
    folder = folder_name.strip()
    paren = re.match(r"^([A-Za-z0-9]+(?:-[A-Za-z0-9]+)*)\s*[\(\[]", folder)
    if paren:
        folder_code = paren.group(1).upper()
    elif re.fullmatch(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*", folder):
        folder_code = folder.upper()
    else:
        folder_code = folder.upper()
    if file_code and folder_code and file_code != folder_code and file_code in folder.upper():
        return file_code
    return folder_code or file_code


def current_drawings(folder: Path) -> tuple[list[Path], list[str]]:
    drawings = sorted(
        path for path in folder.rglob("*")
        if path.suffix.casefold() in {".vsdx", ".vsd"} and not path.name.startswith("~$")
    )
    if not drawings:
        raise FileNotFoundError(f"No .vsdx or .vsd files under {folder}")
    kept = []
    notes = []
    for drawing in drawings:
        reason = _skip_reason(drawing, folder)
        if reason:
            notes.append(f"{drawing}: skipped, {reason}")
            continue
        kept.append(drawing)
    grouped: dict[Path, list[Path]] = {}
    for path in kept:
        grouped.setdefault(path.parent, []).append(path)
    chosen = []
    for directory, paths in sorted(grouped.items(), key=lambda item: str(item[0]).lower()):
        vsdx = [path for path in paths if path.suffix.casefold() == ".vsdx"]
        vsd = [path for path in paths if path.suffix.casefold() == ".vsd"]
        if vsdx:
            chosen.extend(sorted(vsdx, key=lambda path: path.name.lower()))
            if len(vsdx) > 1:
                try:
                    shown = directory.relative_to(folder)
                except ValueError:
                    shown = directory
                notes.append(
                    f"{shown}: more than one unmarked drawing ({len(vsdx)} files). "
                    "Apply still writes the ready rows on the drawings that were read."
                )
            if vsd:
                notes.append(f"{directory.name}: skipped {len(vsd)} older .vsd copy file(s)")
            continue
        by_site: dict[str, list[Path]] = {}
        for path in vsd:
            by_site.setdefault(_file_site(path, directory.name), []).append(path)
        for site, site_paths in by_site.items():
            newest = max(site_paths, key=lambda path: path.stat().st_mtime)
            chosen.append(newest)
            if len(site_paths) > 1:
                notes.append(f"{site}: skipped {len(site_paths) - 1} older copy file(s)")
    if not chosen:
        raise FileNotFoundError(f"No current .vsdx or .vsd files under {folder}")
    return chosen, notes



def rows_from_pages(drawing: Path, pages: list[dict], reader: str, notes: list[str]) -> list[dict]:
    rows = []
    for page in pages:
        page_name = page["name"] or ""
        if MARKED.search(page_name) or DECOM_PAGE.search(page_name):
            notes.append(f"{drawing}: skipped page {page_name}, marked (old) or (decom)")
            continue
        if FLOOR_PAGE.search(page_name):
            notes.append(f"{drawing}: skipped page {page_name}, floor plan")
            continue
        page_rows = []
        for shape in page["shapes"]:
            raw_text = shape.get("text") or ""
            if not raw_text:
                continue
            tight = join_ap_spaces(raw_text)
            kind = describe(tight, shape.get("w") or 0, shape.get("h") or 0)
            labels = _drop_combined_ap_labels(
                [n for n in full_ap_names(raw_text) if _is_valid_confirmed_ap_name(n)]
            )
            if not labels:
                labels = [
                    display_name(n)
                    for n in _ap_labels(tight)
                    if not re.search(r"(?i)AP[-_\s]*\d{1,3}-$", display_name(n))
                    and _is_valid_confirmed_ap_name(display_name(n))
                ]
            center = shape.get("center") or (None, None)
            base = {
                "source_file": str(drawing),
                "page": page["name"],
                "page_index": page["index"],
                "shape_id": shape["id"],
                "text": raw_text,
                "switch_name": "",
                "port": "",
                "bracket": "",
                "has_interface": "no",
                "pair_method": "",
                "pair_confidence": "",
                "pair_score": "",
                "repeat": "",
                "follow_up": "",
                "missing_space": False,
                "model_only": False,
                "reader": reader,
                "x": center[0],
                "y": center[1],
                "w": shape.get("w") or 0,
                "h": shape.get("h") or 0,
            }
            if len(labels) > 1 and (shape.get("w") or 0) <= LIST_WIDTH:
                for name in labels:
                    if not _is_valid_confirmed_ap_name(name):
                        continue
                    row = dict(base)
                    row["kind"] = "ap"
                    row["ap_name"] = name
                    page_rows.append(row)
                continue
            row = dict(base)
            if len(labels) == 1 and _is_valid_confirmed_ap_name(labels[0]):
                row["kind"] = "ap"
                row["ap_name"] = labels[0]
                host, port, bracket, missing = _port_on_text(tight)
                row["switch_name"] = host
                row["port"] = port
                row["bracket"] = bracket
                row["missing_space"] = missing
                row["model_only"] = _is_switch_model(host)
                if missing:
                    row["follow_up"] = "missing space before port"
            else:
                row["kind"] = kind["kind"]
                row["ap_name"] = best_ap_name(raw_text, kind.get("ap_name") or "") if kind["kind"] == "ap" else (kind.get("ap_name") or "")
                row["switch_name"] = kind["switch_name"]
                row["port"] = kind["port"]
                row["bracket"] = kind["bracket"]
                row["missing_space"] = bool(kind.get("missing_space"))
                row["model_only"] = bool(kind.get("model_only")) or _is_switch_model(row["switch_name"])
                if row["missing_space"]:
                    row["follow_up"] = "missing space before port"
                if row["kind"] == "ap" and not row["ap_name"]:
                    row["ap_name"] = best_ap_name(raw_text, "")
            page_rows.append(row)
        saved = [shape.get("text") for shape in page["shapes"]]
        for shape in page["shapes"]:
            if shape.get("text"):
                shape["text"] = join_ap_spaces(shape["text"])
        try:
            _pair_ports(page_rows, page["shapes"], reader == "vsdx")
            _ctn_prefer_ap_label_ports(page_rows)
            _stamp_tripod_port_votes(page_rows)
            # After confirmed AP↔interface pairing: find misnamed APs (no APn) and
            # pair them to remaining free ports as potential-interface.
            detect_potential_aps(page_rows, page["shapes"])
            _pair_potential_ports(page_rows, page["shapes"])
            enc = _all_enclosure_boxes(page["shapes"])
            tagged = []
            for box in enc:
                marked = dict(box)
                marked["_page"] = page["name"]
                marked["_source"] = str(drawing)
                tagged.append(marked)
            PAGE_ENCLOSURE_BOXES[(str(drawing), page["name"])] = tagged
            symbols: list[dict] = []
            for shape in page["shapes"]:
                if not _is_device_symbol(shape):
                    continue
                center = shape.get("center")
                if not center or center[0] is None or center[1] is None:
                    continue
                symbols.append(
                    {
                        "x": float(center[0]),
                        "y": float(center[1]),
                        "id": str(shape.get("id") or ""),
                    }
                )
            PAGE_DEVICE_SYMBOLS[(str(drawing), page["name"])] = symbols
            # A .vsd read keeps a shape only when it has text or is a line.
            # A blank AP icon never appears, so "no icon" would be a false
            # missing-icon review. Leave ap_icon blank on .vsd. A .vsdx read
            # does see pictures, and a real miss stays ap_icon no.
            if reader != "vsd":
                _stamp_ap_icon_layout(page_rows, page["shapes"], page.get("pictures") or [])
            _assign_ip_under_ap(
                page_rows,
                include_high_potential=True,
                enclosure_boxes=enc,
            )
            _clear_shared_ap_ips(page_rows)
            _second_pass_column_ips(page_rows)
        finally:
            for shape, old in zip(page["shapes"], saved):
                shape["text"] = old
        for row in page_rows:
            if row.get("kind") in {"ap", "potential-ap"}:
                row["has_interface"] = "yes" if row.get("port") else "no"
            elif row.get("kind") in {"interface", "potential-interface"}:
                row["has_interface"] = "yes"
        rows.extend(page_rows)
    return rows


def _identity(row: dict) -> tuple:
    source = str(row["source_file"]).casefold()
    kind = row["kind"]
    if kind in {"ap", "potential-ap"}:
        name = normalize_name(row["ap_name"])
        if GENERIC.match(name):
            return (source, kind, name, clean(row.get("page")).casefold())
        return (source, kind, name)
    if kind in {"dr-switch", "switch"}:
        return (source, kind, (row["switch_name"] or "").upper())
    if kind in {"interface", "potential-interface"}:
        return (source, kind, (row["switch_name"] or "").upper(), (row["port"] or "").upper(), (row["bracket"] or "").upper())
    if kind == "switch-port":
        return (source, kind, (row["switch_name"] or "").upper(), (row["port"] or "").upper())
    if kind == "switch-link":
        return (source, kind, (row["port"] or "").upper(), (row["bracket"] or "").upper(), clean(row["text"]).casefold())
    text = row.get("text") or ""
    # The same address typed on two sheets is two records. Collapsing them
    # made the second sheet look like it had no IP, and the later check
    # then threw away the address that was actually drawn there.
    if _lone_box_ipv4(text) or _own_label_ips(text):
        return (source, kind, clean(row.get("page")).casefold(), clean(text).casefold())
    return (source, kind, clean(text).casefold())


def _richness(row: dict) -> tuple:
    return (
        int(bool(row.get("port"))),
        int(bool(row.get("switch_name"))),
        int(bool(row.get("bracket"))),
        -int(row.get("page_index") or 0),
        -len(clean(row.get("text"))),
    )


def ap_parts(name: str) -> tuple[str, str]:
    match = re.search(r"(AP\d{1,3})[-_/]?(.*)$", name, re.I)
    if not match:
        return "", ""
    return match.group(1).upper(), match.group(2).upper()


def _room_related(short: str, longer: str) -> bool:
    """True when one room label is a truncated form of the other.

    ``STORE`` and ``STORE_RM`` count as the same room. ``TRAIN_RM_2`` and
    ``TRAIN_RM_2_2`` do not: both already end with a number, and the longer
    name only adds another ``_digit`` group.
    """
    if not short and longer:
        return True
    if not short or not longer:
        return False
    if short == longer:
        return True

    def extends(base: str, full: str) -> bool:
        if not full.startswith(base):
            return False
        rest = full[len(base) :]
        if re.match(r"^_\d+", rest) and re.search(r"_\d+$", base):
            return False
        return True

    return extends(short, longer) or extends(longer, short)


def covered_by_longer(name: str, folded: list[str]) -> bool:
    """A short label is the same AP only when a longer path is clearly that same AP.

    Same AP number and room alone is not enough. The path in front of the AP
    token must match, or the longer name must end with the short name.
    """
    if not name:
        return False
    ap_id, tail = ap_parts(name)
    for other in folded:
        if other == name or len(other) <= len(name):
            continue
        other_id, other_tail = ap_parts(other)
        if not ap_id or ap_id != other_id:
            continue
        if other.endswith(name) and other[-len(name) - 1] in "/-_":
            return True
        short_prefix = name[: name.upper().find(ap_id)].rstrip("/-_")
        other_prefix = other[: other.upper().find(other_id)].rstrip("/-_")
        if not short_prefix or short_prefix != other_prefix:
            continue
        if _room_related(tail, other_tail):
            return True
    return False


def _site_key(row: dict) -> str:
    return str(Path(row["source_file"]).parent).casefold()


def _unique_aps(rows: list[dict]) -> list[dict]:
    """One access point for each site and name. The copy that has a port is kept."""
    chosen: dict[tuple, dict] = {}
    for row in rows:
        name = normalize_name(row.get("ap_name"))
        if not name:
            continue
        if GENERIC.match(name):
            key = (_site_key(row), name, clean(row.get("page")).casefold())
        else:
            key = (_site_key(row), name)
        current = chosen.get(key)
        if current is None or _richness(row) > _richness(current):
            chosen[key] = row
    return list(chosen.values())


def _drop_shorter(rows: list[dict]) -> list[dict]:
    """Drop a short name when this site has the longer path. Copy a port onto that longer name first."""
    grouped: dict[str, list[dict]] = {}
    for row in rows:
        grouped.setdefault(_site_key(row), []).append(row)
    kept = []
    for items in grouped.values():
        folded = [normalize_name(row["ap_name"]) for row in items]
        covered = []
        for row, name in zip(items, folded):
            if covered_by_longer(name, folded):
                covered.append(row)
            else:
                kept.append(row)
        by_name = {normalize_name(row["ap_name"]): row for row in kept if _site_key(row) == _site_key(items[0])}
        for short in covered:
            short_name = normalize_name(short["ap_name"])
            if not short.get("port"):
                continue
            for name, longer in by_name.items():
                if covered_by_longer(short_name, [name]) and not longer.get("port"):
                    longer["switch_name"] = short.get("switch_name") or ""
                    longer["port"] = short.get("port") or ""
                    longer["bracket"] = short.get("bracket") or ""
                    break
    return kept


def _interface_for(ap: dict) -> dict:
    row = {key: ap.get(key, "") for key in COLUMNS}
    row["kind"] = "interface"
    row["text"] = " ".join(part for part in (ap.get("switch_name"), ap.get("port"), ap.get("bracket")) if part)
    row["has_interface"] = "yes"
    row["pair_method"] = ap.get("pair_method") or ""
    row["pair_confidence"] = ap.get("pair_confidence") or ""
    row["pair_score"] = ap.get("pair_score") or ""
    row["repeat"] = ""
    row["follow_up"] = ""
    return row


def dedupe(rows: list[dict]) -> list[dict]:
    """One AP per site and name. One interface for each of those APs that has a port."""
    aps = _drop_shorter(_unique_aps([row for row in rows if row["kind"] == "ap"]))
    kept_names = {(_site_key(row), normalize_name(row.get("ap_name"))): row for row in aps}
    interfaces = []
    seen = set()
    others: dict[tuple, dict] = {}
    for row in rows:
        if row["kind"] == "ap":
            continue
        if row["kind"] == "interface":
            key = (_site_key(row), normalize_name(row.get("ap_name")))
            kept = kept_names.get(key)
            same_port = kept is not None and (row.get("port") or "").upper() == (kept.get("port") or "").upper() and kept.get("port")
            if same_port and key not in seen:
                seen.add(key)
                interfaces.append(row)
                continue
            row["kind"] = "switch-port" if row.get("switch_name") else "switch-link"
        key = _identity(row)
        if not key[-1]:
            continue
        current = others.get(key)
        if current is None or _richness(row) > _richness(current):
            others[key] = row
    for ap in aps:
        key = (_site_key(ap), normalize_name(ap.get("ap_name")))
        if ap.get("port") and key not in seen:
            interfaces.append(_interface_for(ap))
            seen.add(key)
    return aps + interfaces + list(others.values())


def mark_repeats(rows: list[dict]) -> None:
    """Flag an AP with the same name, or an interface with the same switch and port, inside one site."""
    ap_counts: Counter = Counter()
    interface_counts: Counter = Counter()
    for row in rows:
        site = str(Path(row["source_file"]).parent).casefold()
        if row["kind"] == "ap":
            name = normalize_name(row.get("ap_name"))
            if name:
                ap_counts[(site, name)] += 1
        elif row["kind"] == "interface":
            switch = (row.get("switch_name") or "").upper()
            port = (row.get("port") or "").upper()
            if switch and port:
                interface_counts[(site, switch, port)] += 1
    for row in rows:
        site = str(Path(row["source_file"]).parent).casefold()
        row["repeat"] = ""
        if row["kind"] == "ap":
            name = normalize_name(row.get("ap_name"))
            if name and ap_counts[(site, name)] > 1:
                row["repeat"] = "repeated"
        elif row["kind"] == "interface":
            switch = (row.get("switch_name") or "").upper()
            port = (row.get("port") or "").upper()
            if switch and port and interface_counts[(site, switch, port)] > 1:
                row["repeat"] = "repeated"
        kept = (row.get("follow_up") or "").strip()
        row["follow_up"] = kept
        if row["kind"] == "ap" and row.get("ap_name") and display_name(row.get("text")) != row["ap_name"]:
            if kept and "check naming" not in kept:
                row["follow_up"] = f"{kept}; check naming"
            elif not kept:
                row["follow_up"] = "check naming"
        if row.get("missing_space") and "missing space before port" not in (row.get("follow_up") or ""):
            row["follow_up"] = (
                f"{row['follow_up']}; missing space before port" if row.get("follow_up") else "missing space before port"
            )


def file_counts(rows: list[dict], seen: list[dict]) -> list[dict]:
    """``seen`` is one record per drawing, including a drawing that failed to open."""
    aps = Counter()
    potential_aps = Counter()
    interfaces = Counter()
    potential_interfaces = Counter()
    shapes = Counter()
    for row in rows:
        shapes[row["source_file"]] += 1
        kind = row["kind"]
        if kind == "ap":
            aps[row["source_file"]] += 1
        elif kind == "potential-ap":
            potential_aps[row["source_file"]] += 1
        elif kind == "interface":
            interfaces[row["source_file"]] += 1
        elif kind == "potential-interface":
            potential_interfaces[row["source_file"]] += 1
    files = []
    for item in seen:
        source = item["source_file"]
        files.append({
            "source_file": source,
            "aps": aps.get(source, 0),
            "potential_aps": potential_aps.get(source, 0),
            "interfaces": interfaces.get(source, 0),
            "potential_interfaces": potential_interfaces.get(source, 0),
            "shapes": shapes.get(source, 0),
            "reader": item["reader"],
        })
    return files


def _visio_02a_worker_count(drawing_count: int) -> int:
    """How many drawings to read at once. Same answers; wall clock only.

    Set VISIO_02A_WORKERS=1 to force the old one-file-at-a-time read.
    """
    if drawing_count <= 1:
        return 1
    raw = (os.environ.get("VISIO_02A_WORKERS") or "").strip()
    if raw.isdigit():
        return max(1, min(int(raw), drawing_count))
    cpu = os.cpu_count() or 4
    return max(1, min(drawing_count, max(2, min(8, cpu))))


def _read_one_drawing_job(path_str: str) -> dict:
    """Process worker: parse one Visio file. Parent merges in file order."""
    drawing = Path(path_str)
    local_notes: list[str] = []
    PAGE_ENCLOSURE_BOXES.clear()
    PAGE_DEVICE_SYMBOLS.clear()
    reader = drawing.suffix.casefold().lstrip(".")
    try:
        pages, reader = read_drawing(drawing)
        rows = rows_from_pages(drawing, pages, reader, local_notes)
        return {
            "ok": True,
            "path": path_str,
            "reader": reader,
            "rows": rows,
            "notes": local_notes,
            "enc": dict(PAGE_ENCLOSURE_BOXES),
            "sym": dict(PAGE_DEVICE_SYMBOLS),
        }
    except Exception as exc:
        return {
            "ok": False,
            "path": path_str,
            "reader": reader,
            "rows": [],
            "notes": [f"{drawing}: {exc}"],
            "enc": {},
            "sym": {},
        }


def collect(folder: Path) -> tuple[list[dict], list[dict], list[str]]:
    PAGE_ENCLOSURE_BOXES.clear()
    PAGE_DEVICE_SYMBOLS.clear()
    drawings, notes = current_drawings(folder)
    rows: list[dict] = []
    seen: list[dict] = []
    failed: set[str] = set()
    total = len(drawings)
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

    workers = _visio_02a_worker_count(total)
    print(
        f"02a reading {total} drawing(s) with {workers} worker(s) "
        f"(set VISIO_02A_WORKERS=1 for one-at-a-time)",
        flush=True,
    )
    _progress_emit("02a", f"reading drawings ({workers} workers)", done=0, total=total)

    payloads: list[dict | None] = [None] * total
    if workers == 1:
        for index, drawing in enumerate(drawings):
            print(f"Reading {index + 1}/{total}: {drawing.name}", flush=True)
            _progress_emit("02a", f"reading {drawing.name}", done=index + 1, total=total)
            payloads[index] = _read_one_drawing_job(str(drawing))
    else:
        done_n = 0
        with heartbeat("02a", "02a reading Visio drawings", 15):
            with ProcessPoolExecutor(max_workers=workers) as pool:
                future_map = {
                    pool.submit(_read_one_drawing_job, str(drawing)): index
                    for index, drawing in enumerate(drawings)
                }
                for fut in as_completed(future_map):
                    index = future_map[fut]
                    payloads[index] = fut.result()
                    done_n += 1
                    name = Path(payloads[index]["path"]).name
                    print(f"Reading {done_n}/{total}: {name}", flush=True)
                    _progress_emit("02a", f"reading {name}", done=done_n, total=total)

    for index, drawing in enumerate(drawings):
        payload = payloads[index] or {
            "ok": False,
            "path": str(drawing),
            "reader": drawing.suffix.casefold().lstrip("."),
            "rows": [],
            "notes": [f"{drawing}: worker returned nothing"],
            "enc": {},
            "sym": {},
        }
        notes.extend(payload.get("notes") or [])
        rows.extend(payload.get("rows") or [])
        for key, boxes in (payload.get("enc") or {}).items():
            PAGE_ENCLOSURE_BOXES[key] = boxes
        for key, symbols in (payload.get("sym") or {}).items():
            PAGE_DEVICE_SYMBOLS[key] = symbols
        if not payload.get("ok"):
            failed.add(str(drawing))
        seen.append(
            {
                "source_file": str(drawing),
                "reader": payload.get("reader")
                or drawing.suffix.casefold().lstrip("."),
            }
        )

    print("02a dedupe and file counts", flush=True)
    rows = dedupe(rows)
    mark_repeats(rows)
    files = file_counts(rows, seen)
    for item in files:
        mark = "  FAILED" if item["source_file"] in failed else ""
        if item["aps"] == 0 and not mark:
            mark = "  no AP data"
        print(
            f"APs {item['aps']:5}  PotAP {item.get('potential_aps', 0):4}  "
            f"Interfaces {item['interfaces']:5}  PotIface {item.get('potential_interfaces', 0):4}  "
            f"{Path(item['source_file']).name}{mark}",
            flush=True,
        )
    return rows, files, notes


def _header(sheet, columns: list[str]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF")
    for col, name in enumerate(columns, 1):
        cell = sheet.cell(1, col, name)
        cell.fill = header_fill
        cell.font = header_font


def _ap_readiness_score(row: dict) -> tuple[int, str, str]:
    """Four checks: text, valid hostname, nearby IP, switch+port (Links).

    4/4 exact, 3/4 high, 1–2/4 ignore.
    """
    hits: list[str] = []
    text = (row.get("text") or "").strip()
    if text:
        hits.append("text")
    name = display_name(row.get("ap_name") or best_ap_name(text) or "")
    if name and _is_valid_confirmed_ap_name(name):
        hits.append("name")
    if not row.get("ap_name") and name:
        row["ap_name"] = name
    if clean(row.get("visio_ip") or ""):
        hits.append("ip")
    if clean(row.get("port") or ""):
        hits.append("port")
    score = len(hits)
    if score >= 4:
        tier = "exact"
    elif score == 3:
        tier = "high"
    else:
        tier = "ignore"
    return score, tier, "+".join(hits) if hits else "none"


def _apply_ap_readiness(ordered: list[dict]) -> None:
    """Score each AP row; demote 1–2/4 to kind=other (ignored inventory)."""
    for row in ordered:
        if row.get("kind") != "ap":
            continue
        score, tier, detail = _ap_readiness_score(row)
        row["readiness_score"] = score
        row["readiness_tier"] = tier
        row["readiness_detail"] = detail
        if tier == "ignore" and str(row.get("own_icon") or "") != "yes":
            row["kind"] = "other"
            row["follow_up"] = _merge_follow_up_bits(
                row.get("follow_up") or "", f"readiness_ignore {score}/4 ({detail})"
            )


def _rescore_ap_readiness_after_ip(ordered: list[dict]) -> None:
    """Score again once the address column is final.

    A borrowed address can make a row look like text+name+ip and then be
    removed. The score is taken again after that removal, so the label matches
    the blank IP. A sensed AP icon keeps the name as an AP record even when
    this sheet has no address and no port. Rows without an icon stay ignored.
    """
    for row in ordered or []:
        if (
            row.get("kind") == "other"
            and str(row.get("ap_icon") or "") == "yes"
            and "readiness_ignore" in str(row.get("follow_up") or "")
        ):
            row["kind"] = "ap"
        if row.get("kind") != "ap":
            continue
        score, tier, detail = _ap_readiness_score(row)
        row["readiness_score"] = score
        row["readiness_tier"] = tier
        row["readiness_detail"] = detail
        if tier != "ignore":
            continue
        if str(row.get("ap_icon") or "") == "yes" or str(row.get("own_icon") or "") == "yes":
            continue
        row["kind"] = "other"
        note = f"readiness_ignore {score}/4 ({detail})"
        if note not in str(row.get("follow_up") or ""):
            row["follow_up"] = _merge_follow_up_bits(row.get("follow_up") or "", note)


# Unknown-layout page safety net. When a busy page has no firm box and almost
# every IP it produced scraped through at the minimum vote, the drawing habit
# is one the rules have never seen (a new CTN). Withhold those thin IPs and
# mark the page for a person instead of shipping possibly-wrong pairs.
PAGE_REVIEW_MIN_APS = 8
PAGE_REVIEW_MIN_ASSIGNED = 4
PAGE_REVIEW_THIN_VOTE = 6  # IP_MIN_PASS — a pass at exactly the bar is thin
PAGE_REVIEW_THIN_RATIO = 0.7
PAGE_REVIEW_TIER = "page_review"


def _park_unknown_layout_pages(rows: list[dict]) -> int:
    """Withhold thin vote IPs on busy, firm-less, thin-only pages.

    A page parks only when ALL of these hold: at least PAGE_REVIEW_MIN_APS AP
    shapes, no firm dotted-box/frame pair anywhere on the page, at least
    PAGE_REVIEW_MIN_ASSIGNED produced IPs from a vote, and at least
    PAGE_REVIEW_THIN_RATIO of those voted IPs passed at PAGE_REVIEW_THIN_VOTE
    or less. An IP printed in the same text box as the AP name and the port
    is not a voted IP and is not removed. Parked rows keep name and
    port; step 03 sees them as glue review instead of clean pairs.
    """
    from visio_enclosure_ip import is_firm_ap_ip

    pages: dict[tuple[str, str], list[dict]] = {}
    for ap in rows:
        if ap.get("kind") != "ap" or ap.get("x") is None:
            continue
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        pages.setdefault(key, []).append(ap)

    parked = 0
    for (src, page), aps in sorted(pages.items()):
        if len(aps) < PAGE_REVIEW_MIN_APS:
            continue
        if any(is_firm_ap_ip(ap) for ap in aps):
            continue
        assigned = [ap for ap in aps if str(ap.get("visio_ip") or "")]
        # A name/port/one-IP text box is a printed address, not a thin vote.
        voted = [ap for ap in assigned if not _printed_same_label_ip(ap)]
        if len(voted) < PAGE_REVIEW_MIN_ASSIGNED:
            continue

        def _pass_count(ap: dict) -> int:
            try:
                return int(ap.get("ip_vote_pass") or 0)
            except (TypeError, ValueError):
                return 0

        thin = [ap for ap in voted if _pass_count(ap) <= PAGE_REVIEW_THIN_VOTE]
        if len(thin) < len(voted) * PAGE_REVIEW_THIN_RATIO:
            continue
        for ap in thin:
            _strip_ap_visio_ip(ap, audit="page_review_unknown_layout", force=True)
            ap["ip_pair_tier"] = PAGE_REVIEW_TIER
            _ip_flag(ap, "page_review")
        parked += len(thin)
        print(
            f"02a page review: {Path(src).name} / {page} — {len(thin)} thin IP(s) "
            f"withheld ({len(aps)} APs, no firm box); check this page by hand",
            flush=True,
        )
    return parked


def write_workbook(
    rows: list[dict],
    files: list[dict],
    xlsx_path: Path,
    notes: list[str],
    *,
    soft: bool = False,
) -> Path:
    print("02a writing inventory (IP assign, then Excel)...", flush=True)

    def _ip_pass(label: str, count: int) -> None:
        print(f"02a IP assign: {label} ({count} APs)", flush=True)
    book = Workbook()
    links = book.active
    links.title = "Links"
    ordered = sorted(rows, key=lambda row: (str(row["source_file"]).lower(), int(row["page_index"] or 0), str(row["shape_id"])))
    _stamp_strict_page_flags(ordered)

    # ---- IP fill (must run before Shapes/Links export) ----
    scripts = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from common import (
        apply_visio_ip_geom_grades,
        assign_visio_ap_ips,
        normalize_port,
        visio_port_linkage_tier,
    )

    ap_only = [row for row in ordered if row.get("kind") == "ap"]
    # Late box rules keep the historical shape list. Real dashed rectangles are
    # cached during read and used only by the local column repair and the audit.
    enc_shapes = [
        r
        for r in ordered
        if r.get("x") is not None and (r.get("dotted_box") or r.get("four_line_frame"))
    ]
    enclosure_boxes: list[dict] = []
    for boxes in PAGE_ENCLOSURE_BOXES.values():
        enclosure_boxes.extend(boxes)
    _ip_pass("name, port, and IP glue", len(ap_only))
    reconcile_ap_name_ip_port_glue(ordered, shapes=enc_shapes, skip_port_recheck=True)
    _ip_pass("fill missing IPs", len(ap_only))
    _fill_missing_ap_ips(ordered, enc_shapes)
    from visio_enclosure_ip import apply_enclosure_tiered_ip_assignment

    _ip_pass("enclosure boxes", len(ap_only))
    apply_enclosure_tiered_ip_assignment(ordered, enc_shapes)
    _ip_pass("strict page: IP under the AP name", len(ap_only))
    _ctn_promote_under_ap_over_dotted(ordered, enc_shapes)
    _ip_pass("clear an IP shared by two APs", len(ap_only))
    _clear_shared_ap_ips(ordered)
    _ip_pass("rebind IP shapes", len(ap_only))
    rebind_visio_ip_shapes_page_rows(ordered)
    _ip_pass("IP written on the AP label", len(ap_only))
    assign_visio_ap_ips(
        ap_only,
        text_key="text",
        name_key="ap_name",
        file_key="source_file",
    )
    _ip_pass("same shape, same IP", len(ap_only))
    _sync_same_shape_ap_ips(ordered)
    _ip_pass("alias names, same IP", len(ap_only))
    _sync_alias_ap_ips(ordered)
    _ip_pass("IP written in the AP text", len(ap_only))
    _promote_ap_text_ips(ordered)
    _ip_pass("rebind IP shapes again", len(ap_only))
    rebind_visio_ip_shapes_page_rows(ordered)
    _ip_pass("stamp IP flags", len(ap_only))
    stamp_visio_ip_flags(ordered)
    _ip_pass("strict page: client segment", len(ap_only))
    _ctn_enforce_client_segment(ordered, enc_shapes)
    stamp_visio_ip_flags(ordered)
    _ip_pass("strict page: drop untrusted IPs", len(ap_only))
    _ctn_drop_untrusted_ips(ordered)
    _ip_pass("strict page: strip weak IP sources", len(ap_only))
    _ctn_strip_weak_ip_sources(ordered)
    _ip_pass("strict page: dense name zones", len(ap_only))
    _ctn_strip_dense_name_zones(ordered)
    _ip_pass("strict page: duplicate IP on one page", len(ap_only))
    _ctn_resolve_duplicate_page_ips(ordered)
    _ip_pass("strict page: blank uncertain IPs", len(ap_only))
    _ctn_strict_blank_uncertain_ips(ordered)
    _ctn_strip_weak_ip_sources(ordered)
    _ctn_strip_dense_name_zones(ordered)
    _ip_pass("stamp IP flags", len(ap_only))
    stamp_visio_ip_flags(ordered)
    _ip_pass("IP geometry grade", len(ap_only))
    apply_visio_ip_geom_grades(ap_only)

    by_shape: dict[str, dict] = {
        str(r.get("shape_id") or ""): r for r in ordered if r.get("shape_id")
    }

    def _drawn_ip_for_export(row: dict) -> str:
        """Literal IPv4 token on the AP label when it maps to the assigned address."""
        ip = str(row.get("visio_ip") or "")
        sid = str(row.get("visio_ip_shape_id") or "")
        holder = by_shape.get(sid)
        if not holder or not ip:
            return ""
        drawn = _drawn_ip_token(str(holder.get("text") or ""))
        if not drawn:
            return ""
        if (_ip_canon(drawn) or drawn) == (_ip_canon(ip) or ip):
            return drawn
        return ""

    def _link_visio_ip_canon(row: dict) -> str:
        ip = str(row.get("visio_ip") or "")
        drawn = _drawn_ip_for_export(row)
        if drawn and ip and drawn != ip:
            return ip
        return ""

    link_cols = [
        "source_file", "page", "page_index", "ap_name", "switch_name", "port", "port_compare_key",
        "bracket",
        "has_interface", "pair_method", "pair_confidence", "pair_score",
        "ap_shape_id", "interface_shape_id", "ap_text", "interface_text",
        "ap_icon", "visio_layout",
        "port_connector_id", "port_connector_kind", "port_connector_port", "port_connector_vs_paired",
        "visio_ip", "visio_ip_canon", "visio_ip_drawn", "visio_ip_shape_id", "visio_ip_from",
        "visio_ip_flags", "visio_ip_geom", "ip_sandwich_margin", "ip_shape_id_gap",
        "ip_vote_pass", "ip_vote_detail", "ip_pair_tier",
        "port_vote_pass", "port_vote_detail",
        "port_linkage_tier",
        "readiness_score", "readiness_tier", "readiness_detail",
        "glue_audit", "tripod_ok",
        "audit_shape_signed_delta", "audit_nearest_ip_gap", "audit_nearest_signed_delta",
        "audit_column_under_ap", "audit_hv_both", "audit_heatmap_cell",
        "audit_heatmap_same_cell", "audit_election_effective", "audit_column_partition",
        "audit_box_inversions", "audit_h_reconcile_skip", "audit_ip_vote_failed",
        "audit_candidate_rank1",
    ]

    def _link_port_linkage_tier(ap_row: dict, iface: dict | None, readiness: str) -> str:
        pm = clean(ap_row.get("pair_method") or (iface or {}).get("pair_method") or "")
        tier = clean(ap_row.get("port_linkage_tier") or "")
        if pm == "loose_harvest":
            return tier or "loose_drawn"
        if pm == "readiness_3of4":
            return tier or "soft_3of4"
        if tier and tier not in {readiness, "exact", "high", "ignore"}:
            return tier
        return visio_port_linkage_tier(pm) if pm else "none"
    _ip_pass("strict page: column IPs", len(ap_only))
    _ctn_authoritative_column_ips(ordered)
    _ctn_fill_remaining_column_ips(ordered)
    _ctn_column_fill_blanks(ordered)
    _ip_pass("strict page: keep passed votes", len(ap_only))
    _ctn_recommit_passed_votes(ordered, enc_shapes)
    _ip_pass("strict page: wireless page subnet", len(ap_only))
    _ctn_enforce_wireless_page_subnet(ordered)
    _ctn_fill_remaining_column_ips(ordered)
    _ctn_column_fill_blanks(ordered)
    _ip_pass("strict page: restore a wrong segment", len(ap_only))
    _ctn_restore_wrong_segment_fallback(ordered)
    from visio_enclosure_screen import apply_full_ctn_page_screens

    _ip_pass("enclosure boxes again", len(ap_only))
    apply_enclosure_tiered_ip_assignment(ordered, enc_shapes)
    _ip_pass("strict page: page screen", len(ap_only))
    apply_full_ctn_page_screens(ordered, enc_shapes)
    stamp_visio_ip_flags(ordered)
    _ip_pass("readiness score", len(ap_only))
    _apply_ap_readiness(ordered)
    _ip_pass("strict page: last blank IPs", len(ap_only))
    _ctn_final_blank_ip_pass(ordered, enc_shapes)
    _ip_pass("non-strict blank IPs", len(ap_only))
    _fill_non_ctn_blank_ap_ips(ordered, enc_shapes)
    _ctn_recommit_passed_votes(ordered, enc_shapes)
    _ctn_enforce_wireless_page_subnet(ordered)
    _ctn_final_blank_ip_pass(ordered, enc_shapes)
    _ip_pass("strict page: IP between name and port", len(ap_only))
    _ctn_refine_ips_by_sandwich(ordered)
    _ip_pass("strict page: IP by shape order", len(ap_only))
    _ctn_refine_ips_by_shape_id(ordered)
    apply_full_ctn_page_screens(ordered, enc_shapes)
    _ip_pass("recheck a suspect IP", len(ap_only))
    _vote_refine_suspect_ap_ips(ordered, enc_shapes)
    _ip_pass("multi-subnet column", len(ap_only))
    _refine_multi_subnet_column_ips(ordered, enc_shapes)
    _ip_pass("fill a blank IP from the page", len(ap_only))
    _vote_fill_blank_ap_ips(ordered, enc_shapes)
    from visio_enclosure_screen import final_scrub_off_client_ips

    _ip_pass("drop an off-client IP", len(ap_only))
    final_scrub_off_client_ips(ordered, enc_shapes)
    from visio_enclosure_screen import _ctn_rf_fixup_all_wireless_pages

    _ip_pass("strict page: wireless page fix", len(ap_only))
    _ctn_rf_fixup_all_wireless_pages(ordered, enc_shapes)
    _strip_ap_ip_on_self_shape(ordered)
    _strip_off_page_visio_ips(ordered)
    _fill_blank_ap_ips_from_page_voters(ordered, enc_shapes)
    _ip_pass("IP on a combined label", len(ap_only))
    _enforce_composite_same_label_ips(ordered)
    _sync_composite_label_shape_ips(ordered)
    _sync_same_label_port_stack_ips(ordered)
    _promote_ap_text_ips(ordered)
    _sync_alias_ap_ips(ordered)
    _ip_pass("one IP per AP in a box", len(ap_only))
    _enforce_multi_ap_box_ip_rules(ordered, enc_shapes)
    _finalize_page_duplicate_ip_columns(ordered, enc_shapes)
    _dedupe_page_ap_visio_ips(ordered)
    _fill_blank_ap_ips_from_page_voters(ordered, enc_shapes)
    rebind_visio_ip_shapes_page_rows(ordered)
    _enforce_multi_ap_box_ip_rules(ordered, enc_shapes)
    _ip_pass("fix a crossed shape order", len(ap_only))
    _fix_page_shape_id_crossings(ordered, enc_shapes)
    _dedupe_page_ap_visio_ips(ordered)
    _ip_pass("column IP reconcile", len(ap_only))
    _horizontal_column_ip_reconcile(ordered, enc_shapes)
    _repair_local_column_ip_assignment(ordered, enclosure_boxes or enc_shapes)
    _ip_pass("icon took another AP IP", len(ap_only))
    _reconcile_icon_snatch_ips(ordered, enclosure_boxes or enc_shapes)
    _ip_pass("suspect IP geometry refine", len(ap_only))
    _refine_phs_psdc_geometry_ips(ordered)
    _assign_name_icon_gap_ips(ordered)
    _enforce_composite_same_label_ips(ordered)
    _sync_composite_label_shape_ips(ordered)
    _sync_same_label_port_stack_ips(ordered)
    _dedupe_page_ap_visio_ips(ordered)
    _ip_pass("drop an IP not written on the page", len(ap_only))
    _drop_visio_ips_missing_from_page(ordered)
    _second_pass_column_ips(ordered)
    _ip_pass("readiness score again", len(ap_only))
    _rescore_ap_readiness_after_ip(ordered)
    _ip_pass("unknown-layout page review", len(ap_only))
    _park_unknown_layout_pages(ordered)
    stamp_visio_ip_flags(ordered)

    from visio_tripod_audit import (
        IP_AUDIT_COLUMNS,
        RULES_REFERENCE_ROWS,
        audit_link_fields,
        build_ip_pairing_audit,
        voter_weight_reference,
    )

    print(f"02a IP pairing audit ({len(ap_only)} APs)", flush=True)
    ip_audit_rows, ip_audit_lookup = build_ip_pairing_audit(
        ordered, enc_shapes, page_enclosures=PAGE_ENCLOSURE_BOXES
    )
    for row in ordered:
        if row.get("kind") != "ap" or row.get("x") is None:
            continue
        row["shape_x"] = round(float(row["x"]), 4)
        row["shape_y"] = round(float(row["y"]), 4)
        lkey = (
            str(row.get("source_file") or ""),
            str(row.get("page") or ""),
            str(row.get("ap_name") or "").strip(),
            str(row.get("shape_id") or ""),
        )
        aud = ip_audit_lookup.get(lkey)
        if not aud:
            continue
        row["audit_shape_signed_delta"] = aud.get("shape_id_signed_delta", "")
        row["audit_nearest_abs_gap"] = aud.get("nearest_abs_gap", "")
        row["audit_column_under_ap"] = aud.get("vote_column_under_ap", "")
        row["audit_heatmap_cell"] = aud.get("heatmap_ap_cell", "")
        row["audit_heatmap_same_cell"] = aud.get("heatmap_same_cell", "")
        row["audit_box_inversions"] = aud.get("box_shape_id_inversions", "")
        row["audit_h_reconcile_skip"] = aud.get("horizontal_column_reconcile_skipped", "")
        row["audit_election_effective"] = aud.get("election_effective", "")

    shapes = book.create_sheet("Shapes", 1)
    _header(shapes, SHEET_COLUMNS)
    shape_total = len(ordered)
    print(f"02a writing sheet Shapes 0/{shape_total}", flush=True)
    for row_index, row in enumerate(ordered, 2):
        done = row_index - 1
        if done == 1 or done % 2000 == 0 or done == shape_total:
            print(f"02a writing sheet Shapes {done}/{shape_total}", flush=True)
        for col, name in enumerate(SHEET_COLUMNS, 1):
            shapes.cell(row_index, col, row.get(name, ""))
    shapes.auto_filter.ref = f"A1:{get_column_letter(len(SHEET_COLUMNS))}{max(1, len(ordered) + 1)}"
    shapes.freeze_panes = "A2"
    widths = {
        "source_file": 56, "page": 36, "text": 56, "ap_name": 40, "switch_name": 28, "port": 16,
        "has_interface": 14, "pair_method": 18, "pair_confidence": 14, "pair_score": 12,
        "repeat": 12, "follow_up": 14,
    }
    for col, name in enumerate(SHEET_COLUMNS, 1):
        shapes.column_dimensions[get_column_letter(col)].width = widths.get(name, 16)

    ip_audit = book.create_sheet("IP pairing audit", 2)
    _header(ip_audit, IP_AUDIT_COLUMNS)
    for row_index, aud in enumerate(ip_audit_rows, 2):
        for col, name in enumerate(IP_AUDIT_COLUMNS, 1):
            ip_audit.cell(row_index, col, aud.get(name, ""))
    ip_audit.auto_filter.ref = f"A1:{get_column_letter(len(IP_AUDIT_COLUMNS))}{max(1, len(ip_audit_rows) + 1)}"
    ip_audit.freeze_panes = "A2"
    for col, name in enumerate(IP_AUDIT_COLUMNS, 1):
        ip_audit.column_dimensions[get_column_letter(col)].width = 18 if "candidate" in name else 14

    rules_ref = book.create_sheet("Pairing rules ref", 3)
    for row_index, rule_row in enumerate(RULES_REFERENCE_ROWS, 1):
        for col, val in enumerate(rule_row, 1):
            rules_ref.cell(row_index, col, val)
    rules_ref.column_dimensions["A"].width = 14
    rules_ref.column_dimensions["B"].width = 22
    rules_ref.column_dimensions["C"].width = 48
    rules_ref.column_dimensions["D"].width = 12
    rules_ref.column_dimensions["E"].width = 42
    if rules_ref.max_row >= 1:
        for col in range(1, 6):
            rules_ref.cell(1, col).font = Font(bold=True)

    voter_ref = book.create_sheet("Voter weights", 4)
    _header(voter_ref, ["panel", "voter_id", "pass_pct_each", "notes"])
    for row_index, vw in enumerate(voter_weight_reference(), 2):
        for col, val in enumerate(vw, 1):
            voter_ref.cell(row_index, col, val)
    voter_ref.column_dimensions["A"].width = 8
    voter_ref.column_dimensions["B"].width = 24
    voter_ref.column_dimensions["C"].width = 14
    voter_ref.column_dimensions["D"].width = 52

    def _link_audit_payload(ap_row: dict) -> dict:
        lkey = (
            str(ap_row.get("source_file") or ""),
            str(ap_row.get("page") or ""),
            str(ap_row.get("ap_name") or "").strip(),
            str(ap_row.get("shape_id") or ""),
        )
        return audit_link_fields(ip_audit_lookup.get(lkey))

    def _link_visio_ip(row: dict) -> str:
        ip = str(row.get("visio_ip") or "")
        drawn = _drawn_ip_for_export(row)
        display = drawn or ip
        if _is_strict_page_row(row):
            if display and str(row.get("visio_ip_from") or "") != "glue_reglue":
                return display
            return ""
        if display:
            return display
        key = (
            str(row.get("source_file") or ""),
            str(row.get("page") or ""),
            normalize_name(str(row.get("ap_name") or "")),
        )
        return ip_by_ap.get(key, "")

    _header(links, link_cols)
    link_rows = []
    _link_emit_rank: dict[tuple[str, str], tuple] = {}
    ip_by_ap: dict[tuple[str, str, str], str] = {}
    for row in ordered:
        if not row.get("visio_ip"):
            continue
        apn = normalize_name(str(row.get("ap_name") or ""))
        if not apn:
            continue
        key = (
            str(row.get("source_file") or ""),
            str(row.get("page") or ""),
            apn,
        )
        ip_by_ap[key] = str(row.get("visio_ip") or "")
    interfaces_by_key = {}
    for row in ordered:
        if row.get("kind") == "interface" and row.get("ap_name") and row.get("port"):
            key = (
                str(row.get("source_file")),
                normalize_name(row.get("ap_name")),
                (row.get("port") or "").upper(),
            )
            prev = interfaces_by_key.get(key)
            if prev is None:
                interfaces_by_key[key] = row
                continue
            cur_ok = _is_valid_interface_port(
                str(row.get("port") or ""), str(row.get("text") or "")
            )
            prev_ok = _is_valid_interface_port(
                str(prev.get("port") or ""), str(prev.get("text") or "")
            )
            if cur_ok and not prev_ok:
                interfaces_by_key[key] = row
    def _emit_link_row(row: dict, payload: dict) -> None:
        """Skip duplicate same-label rows on one shape_id (rule 8 Links dedupe)."""
        sid = clean(row.get("shape_id"))
        src = str(row.get("source_file") or "")
        if not sid:
            link_rows.append(payload)
            return
        rank = _canonical_ap_name_rank(str(row.get("ap_name") or ""))
        has_ip = 0 if clean(row.get("visio_ip") or payload.get("visio_ip")) else 1
        has_port = 0 if clean(row.get("port") or row.get("soft_port")) else 1
        iface = 0 if payload.get("has_interface") == "yes" else 1
        # Different AP names on one Visio shape must both export. Collapsing
        # on shape id alone dropped ~600 Links rows (1215 vs 1847).
        key = (src, sid, normalize_name(str(row.get("ap_name") or "")))
        score = (has_ip, rank, has_port, iface)
        prev = _link_emit_rank.get(key)
        if prev is not None and score >= prev:
            return
        if prev is not None:
            for i, existing in enumerate(link_rows):
                if (
                    str(existing.get("source_file") or "") == src
                    and str(existing.get("ap_shape_id") or "") == sid
                    and normalize_name(str(existing.get("ap_name") or ""))
                    == normalize_name(str(row.get("ap_name") or ""))
                ):
                    link_rows[i] = payload
                    _link_emit_rank[key] = score
                    return
        _link_emit_rank[key] = score
        link_rows.append(payload)

    ap_link_order = sorted(
        [r for r in ordered if r.get("kind") == "ap"],
        key=lambda r: (
            _canonical_ap_name_rank(str(r.get("ap_name") or "")),
            _visio_shape_id_int(r.get("shape_id")),
        ),
    )
    for row in ap_link_order:
        soft_p = clean(row.get("soft_port") or "")
        has_iface = "yes" if row.get("port") else "no"
        row["has_interface"] = has_iface
        tier = clean(row.get("readiness_tier"))
        if has_iface == "no" and soft_p:
            sid = clean(row.get("soft_interface_shape_id"))
            iface = by_shape.get(sid) if sid else None
            _emit_link_row(row, {
                "source_file": row.get("source_file"),
                "page": row.get("page"),
                "page_index": row.get("page_index"),
                "ap_name": row.get("ap_name"),
                "switch_name": row.get("soft_switch") or row.get("switch_name") or "",
                "port": soft_p,
                "port_compare_key": normalize_port(soft_p) if soft_p else "",
                "bracket": row.get("soft_bracket") or row.get("bracket") or "",
                "has_interface": "yes",
                "pair_method": row.get("soft_pair_method") or "soft_port_link",
                "pair_confidence": row.get("soft_pair_confidence") or "loose",
                "pair_score": row.get("soft_pair_score") if row.get("soft_pair_score") != "" else 52,
                "ap_shape_id": row.get("shape_id"),
                "interface_shape_id": sid or (iface or {}).get("shape_id") or "",
                "ap_text": row.get("text"),
                "interface_text": _interface_label_text(iface, row),
                "visio_ip": _link_visio_ip(row),
                "visio_ip_canon": _link_visio_ip_canon(row),
                "visio_ip_drawn": "",
                "ap_icon": row.get("ap_icon") or "",
                "visio_layout": row.get("visio_layout") or "",
                "port_connector_id": row.get("port_connector_id") or "",
                "port_connector_kind": row.get("port_connector_kind") or "",
                "port_connector_port": row.get("port_connector_port") or "",
                "port_connector_vs_paired": row.get("port_connector_vs_paired") or "",
                "visio_ip_read": row.get("visio_ip_read") or "",
                "visio_ip_shape_id": row.get("visio_ip_shape_id") or "",
                "visio_ip_from": row.get("visio_ip_from") or "",
                "visio_ip_flags": row.get("visio_ip_flags") or "",
                "visio_ip_geom": row.get("visio_ip_geom") or "",
                "ip_sandwich_margin": row.get("ip_sandwich_margin") or "",
                "ip_shape_id_gap": row.get("ip_shape_id_gap") or "",
                "ip_vote_pass": row.get("ip_vote_pass") or "",
                "ip_vote_detail": row.get("ip_vote_detail") or "",
                "ip_pair_tier": row.get("ip_pair_tier") or "",
                "port_vote_pass": row.get("port_vote_pass") or "",
                "port_vote_detail": row.get("port_vote_detail") or "",
                "port_linkage_tier": "loose_drawn",
                "readiness_score": row.get("readiness_score"),
                "readiness_tier": tier or "high",
                "readiness_detail": row.get("readiness_detail") or "",
                "glue_audit": row.get("glue_audit") or "",
                "tripod_ok": row.get("tripod_ok") or "",
                **_link_audit_payload(row),
            })
            continue
        if has_iface == "yes":
            key = (
                str(row.get("source_file")),
                normalize_name(row.get("ap_name")),
                (row.get("port") or "").upper(),
            )
            iface = interfaces_by_key.get(key)
            _port_raw = row.get("port") or ""
            if iface and not _is_valid_interface_port(
                str(iface.get("port") or _port_raw),
                str(iface.get("text") or ""),
            ):
                iface = None
            _iface_export = (
                _interface_label_text(iface, row)
                or _interface_label_text(None, row)
            )
            if _is_ip_line(str(_iface_export).strip()):
                _iface_export = _interface_label_text(None, row)
            if not _iface_export and _port_raw:
                _iface_export = " ".join(
                    str(part).strip()
                    for part in (
                        row.get("switch_name"),
                        _port_raw,
                        row.get("bracket"),
                    )
                    if clean(str(part or ""))
                )
            _emit_link_row(row, {
                "source_file": row.get("source_file"),
                "page": row.get("page"),
                "page_index": row.get("page_index"),
                "ap_name": row.get("ap_name"),
                "switch_name": row.get("switch_name"),
                "port": _port_raw,
                "port_compare_key": normalize_port(_port_raw) if _port_raw else "",
                "bracket": row.get("bracket"),
                "has_interface": "yes",
                "pair_method": row.get("pair_method") or (iface or {}).get("pair_method") or "",
                "pair_confidence": row.get("pair_confidence") or (iface or {}).get("pair_confidence") or "",
                "pair_score": row.get("pair_score") if row.get("pair_score") != "" else (iface or {}).get("pair_score") or "",
                "ap_shape_id": row.get("shape_id"),
                "interface_shape_id": _resolve_interface_shape_id(row, iface, ordered),
                "ap_text": row.get("text"),
                "interface_text": _iface_export,
                "visio_ip": _link_visio_ip(row),
                "visio_ip_canon": _link_visio_ip_canon(row),
                "visio_ip_drawn": "",
                "ap_icon": row.get("ap_icon") or "",
                "visio_layout": row.get("visio_layout") or "",
                "port_connector_id": row.get("port_connector_id") or "",
                "port_connector_kind": row.get("port_connector_kind") or "",
                "port_connector_port": row.get("port_connector_port") or "",
                "port_connector_vs_paired": row.get("port_connector_vs_paired") or "",
                "visio_ip_read": row.get("visio_ip_read") or "",
                "visio_ip_shape_id": row.get("visio_ip_shape_id") or "",
                "visio_ip_from": row.get("visio_ip_from") or "",
                "visio_ip_flags": row.get("visio_ip_flags") or "",
                "visio_ip_geom": row.get("visio_ip_geom") or "",
                "ip_sandwich_margin": row.get("ip_sandwich_margin") or "",
                "ip_shape_id_gap": row.get("ip_shape_id_gap") or "",
                "ip_vote_pass": row.get("ip_vote_pass") or "",
                "ip_vote_detail": row.get("ip_vote_detail") or "",
                "ip_pair_tier": row.get("ip_pair_tier") or "",
                "port_vote_pass": row.get("port_vote_pass") or "",
                "port_vote_detail": row.get("port_vote_detail") or "",
                "port_linkage_tier": _link_port_linkage_tier(row, iface, tier or ""),
                "readiness_score": row.get("readiness_score"),
                "readiness_tier": tier or "exact",
                "readiness_detail": row.get("readiness_detail") or "",
                "glue_audit": row.get("glue_audit") or "",
                "tripod_ok": row.get("tripod_ok") or "",
                **_link_audit_payload(row),
            })
            continue
        if tier == "high":
            _emit_link_row(row, {
                "source_file": row.get("source_file"),
                "page": row.get("page"),
                "page_index": row.get("page_index"),
                "ap_name": row.get("ap_name"),
                "switch_name": "",
                "port": "",
                "port_compare_key": "",
                "bracket": "",
                "has_interface": "no",
                "pair_method": "readiness_3of4",
                "pair_confidence": "high",
                "pair_score": 75,
                "ap_shape_id": row.get("shape_id"),
                "interface_shape_id": "",
                "ap_text": row.get("text"),
                "interface_text": "",
                "visio_ip": _link_visio_ip(row),
                "visio_ip_canon": _link_visio_ip_canon(row),
                "visio_ip_drawn": "",
                "ap_icon": row.get("ap_icon") or "",
                "visio_layout": row.get("visio_layout") or "",
                "port_connector_id": row.get("port_connector_id") or "",
                "port_connector_kind": row.get("port_connector_kind") or "",
                "port_connector_port": row.get("port_connector_port") or "",
                "port_connector_vs_paired": row.get("port_connector_vs_paired") or "",
                "visio_ip_read": row.get("visio_ip_read") or "",
                "visio_ip_shape_id": row.get("visio_ip_shape_id") or "",
                "visio_ip_from": row.get("visio_ip_from") or "",
                "visio_ip_flags": row.get("visio_ip_flags") or "",
                "visio_ip_geom": row.get("visio_ip_geom") or "",
                "ip_sandwich_margin": row.get("ip_sandwich_margin") or "",
                "ip_shape_id_gap": row.get("ip_shape_id_gap") or "",
                "ip_vote_pass": row.get("ip_vote_pass") or "",
                "ip_vote_detail": row.get("ip_vote_detail") or "",
                "ip_pair_tier": row.get("ip_pair_tier") or "",
                "port_vote_pass": row.get("port_vote_pass") or "",
                "port_vote_detail": row.get("port_vote_detail") or "",
                "port_linkage_tier": "soft_3of4",
                "readiness_score": row.get("readiness_score"),
                "readiness_tier": "high",
                "readiness_detail": row.get("readiness_detail") or "",
                **_link_audit_payload(row),
            })
            continue
        # A sensed AP name and AP icon is a Visio record on any drawing,
        # even when the sheet has no address and no port. The IP column
        # stays blank unless this sheet writes an address for that AP.
        if str(row.get("ap_icon") or "") == "yes" or str(row.get("own_icon") or "") == "yes":
            _emit_link_row(row, {
                "source_file": row.get("source_file"),
                "page": row.get("page"),
                "page_index": row.get("page_index"),
                "ap_name": row.get("ap_name"),
                "switch_name": "",
                "port": "",
                "port_compare_key": "",
                "bracket": "",
                "has_interface": "no",
                "pair_method": "drawn_icon",
                "pair_confidence": "drawn",
                "pair_score": 70,
                "ap_shape_id": row.get("shape_id"),
                "interface_shape_id": "",
                "ap_text": row.get("text"),
                "interface_text": "",
                "visio_ip": _link_visio_ip(row),
                "visio_ip_canon": _link_visio_ip_canon(row),
                "visio_ip_drawn": "",
                "ap_icon": row.get("ap_icon") or "yes",
                "visio_layout": row.get("visio_layout") or "good",
                "port_connector_id": row.get("port_connector_id") or "",
                "port_connector_kind": row.get("port_connector_kind") or "",
                "port_connector_port": row.get("port_connector_port") or "",
                "port_connector_vs_paired": row.get("port_connector_vs_paired") or "",
                "visio_ip_read": row.get("visio_ip_read") or "",
                "visio_ip_shape_id": row.get("visio_ip_shape_id") or "",
                "visio_ip_from": row.get("visio_ip_from") or "",
                "visio_ip_flags": row.get("visio_ip_flags") or "",
                "visio_ip_geom": row.get("visio_ip_geom") or "",
                "ip_sandwich_margin": row.get("ip_sandwich_margin") or "",
                "ip_shape_id_gap": row.get("ip_shape_id_gap") or "",
                "ip_vote_pass": row.get("ip_vote_pass") or "",
                "ip_vote_detail": row.get("ip_vote_detail") or "",
                "ip_pair_tier": row.get("ip_pair_tier") or "",
                "port_vote_pass": row.get("port_vote_pass") or "",
                "port_vote_detail": row.get("port_vote_detail") or "",
                "port_linkage_tier": "none",
                "readiness_score": row.get("readiness_score"),
                "readiness_tier": tier or "ignore",
                "readiness_detail": row.get("readiness_detail") or "",
                **_link_audit_payload(row),
            })
    soft_port_rows: list[dict] = []
    seen_soft_ap: set[str] = set()
    for row in ap_only:
        if not clean(row.get("soft_port")):
            continue
        key = normalize_name(row.get("ap_name") or "")
        if not key or key in seen_soft_ap:
            continue
        seen_soft_ap.add(key)
        _sp = row.get("soft_port") or ""
        iface_row = None
        sid = clean(row.get("soft_interface_shape_id"))
        if sid:
            iface_row = by_shape.get(sid)
        soft_port_rows.append(
            {
                "source_file": row.get("source_file"),
                "page": row.get("page"),
                "page_index": row.get("page_index"),
                "ap_name": row.get("ap_name"),
                "switch_name": row.get("soft_switch") or "",
                "port": _sp,
                "port_compare_key": normalize_port(_sp) if _sp else "",
                "bracket": row.get("soft_bracket") or "",
                "pair_method": row.get("soft_pair_method") or "soft_port_link",
                "pair_confidence": row.get("soft_pair_confidence") or "soft",
                "pair_score": row.get("soft_pair_score") or "",
                "why_not_certified": row.get("soft_port_reason") or "",
                "glue_audit": row.get("glue_audit") or "",
                "ap_shape_id": row.get("shape_id"),
                "interface_shape_id": sid,
                "ap_text": row.get("text"),
                "interface_text": (iface_row or {}).get("text") or "",
                "visio_ip": row.get("visio_ip") or "",
                "visio_ip_read": row.get("visio_ip_read") or "",
                "readiness_tier": clean(row.get("readiness_tier")),
                "readiness_detail": row.get("readiness_detail") or "",
                "used_in_step_03": "only with run --soft (trust soft port links)",
            }
        )
    for link in link_rows:
        if not clean(str(link.get("interface_text") or "")) and clean(
            str(link.get("port") or "")
        ):
            link["interface_text"] = " ".join(
                str(part).strip()
                for part in (
                    link.get("switch_name"),
                    link.get("port"),
                    link.get("bracket"),
                )
                if clean(str(part or ""))
            )
        if _is_ip_line(str(link.get("interface_text") or "").strip()):
            link["interface_text"] = ""
            if clean(str(link.get("port") or "")):
                link["interface_text"] = " ".join(
                    str(part).strip()
                    for part in (
                        link.get("switch_name"),
                        link.get("port"),
                        link.get("bracket"),
                    )
                    if clean(str(part or ""))
                )
    for row_index, row in enumerate(link_rows, 2):
        for col, name in enumerate(link_cols, 1):
            links.cell(row_index, col, row.get(name, ""))
    links.auto_filter.ref = f"A1:{get_column_letter(len(link_cols))}{max(1, len(link_rows) + 1)}"
    links.freeze_panes = "A2"
    for col, name in enumerate(link_cols, 1):
        links.column_dimensions[get_column_letter(col)].width = {
            "source_file": 56, "ap_name": 40, "switch_name": 36, "ap_text": 48, "interface_text": 36,
            "has_interface": 14, "pair_method": 18, "pair_confidence": 14, "pair_score": 12,
            "visio_ip_geom": 14, "ip_sandwich_margin": 14, "ip_shape_id_gap": 12,
            "port_linkage_tier": 16, "visio_ip_from": 14,
        }.get(name, 14)

    soft_sheet = book.create_sheet("Soft port links", 1)
    _header(soft_sheet, SOFT_PORT_LINKS_COLS)
    for row_index, row in enumerate(soft_port_rows, 2):
        for col, name in enumerate(SOFT_PORT_LINKS_COLS, 1):
            soft_sheet.cell(row_index, col, row.get(name, ""))
    soft_sheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(SOFT_PORT_LINKS_COLS))}"
        f"{max(1, len(soft_port_rows) + 1)}"
    )
    soft_sheet.freeze_panes = "A2"
    for col, name in enumerate(SOFT_PORT_LINKS_COLS, 1):
        soft_sheet.column_dimensions[get_column_letter(col)].width = {
            "source_file": 56,
            "ap_name": 40,
            "port": 16,
            "why_not_certified": 52,
            "ap_text": 48,
            "interface_text": 36,
            "used_in_step_03": 44,
        }.get(name, 16)

    # All APs with has_interface yes/no (easy filter), plus the no-only sheet
    all_aps = [row for row in ordered if row.get("kind") == "ap"]
    ap_status = book.create_sheet("AP interface status", 2)
    status_cols = [
        "source_file", "page", "ap_name", "has_interface", "switch_name", "port",
        "pair_method", "pair_confidence", "pair_score", "text", "shape_id",
        "visio_ip", "visio_ip_read", "visio_ip_shape_id", "follow_up",
        "readiness_score", "readiness_tier", "readiness_detail",
    ]
    _header(ap_status, status_cols)
    for row_index, row in enumerate(all_aps, 2):
        payload = dict(row)
        payload["has_interface"] = "yes" if row.get("port") else "no"
        for col, name in enumerate(status_cols, 1):
            ap_status.cell(row_index, col, payload.get(name, ""))
    ap_status.auto_filter.ref = f"A1:{get_column_letter(len(status_cols))}{max(1, len(all_aps) + 1)}"
    ap_status.freeze_panes = "A2"

    unpaired_ap = [row for row in all_aps if (row.get("has_interface") or ("yes" if row.get("port") else "no")) != "yes"]
    up_ap = book.create_sheet("AP without interface", 2)
    up_cols = [
        "source_file", "page", "ap_name", "has_interface", "text", "shape_id", "follow_up",
    ]
    _header(up_ap, up_cols)
    for row_index, row in enumerate(unpaired_ap, 2):
        payload = dict(row)
        payload["has_interface"] = "no"
        for col, name in enumerate(up_cols, 1):
            up_ap.cell(row_index, col, payload.get(name, ""))
    up_ap.auto_filter.ref = f"A1:{get_column_letter(len(up_cols))}{max(1, len(unpaired_ap) + 1)}"
    up_ap.freeze_panes = "A2"

    unpaired_port = [
        row for row in ordered
        if row.get("kind") in {"switch-port", "switch-link"} and row.get("port")
    ]
    up_pt = book.create_sheet("Port without AP", 3)
    pt_cols = ["source_file", "page", "switch_name", "port", "bracket", "text", "shape_id"]
    _header(up_pt, pt_cols)
    for row_index, row in enumerate(unpaired_port, 2):
        for col, name in enumerate(pt_cols, 1):
            up_pt.cell(row_index, col, row.get(name, ""))
    up_pt.auto_filter.ref = f"A1:{get_column_letter(len(pt_cols))}{max(1, len(unpaired_port) + 1)}"
    up_pt.freeze_panes = "A2"

    # ---- Potential AP / potential interface (human verification) ----
    pot_fill = PatternFill("solid", fgColor="FFF2CC")
    pot_low_fill = PatternFill("solid", fgColor="E2EFDA")
    pot_links = book.create_sheet("Potential Links", 4)
    pot_link_cols = [
        "source_file", "page", "page_index", "ap_name", "switch_name", "port", "bracket",
        "has_interface", "pair_method", "pair_confidence", "pair_score",
        "ap_shape_id", "interface_shape_id", "ap_text", "interface_text",         "follow_up",
        "potential_tier", "potential_score", "potential_reasons",
        "visio_ip", "visio_ip_read",
    ]
    _header(pot_links, pot_link_cols)
    pot_iface_by_key = {}
    for row in ordered:
        if row.get("kind") == "potential-interface" and row.get("ap_name") and row.get("port"):
            key = (
                str(row.get("source_file")),
                normalize_name(row.get("ap_name")),
                (row.get("port") or "").upper(),
            )
            pot_iface_by_key[key] = row
    pot_link_rows = []
    for row in ordered:
        # Default review sheet: High tier only (IP + port stacks)
        if row.get("kind") != "potential-ap" or (row.get("potential_tier") or "high") != "high":
            continue
        key = (
            str(row.get("source_file")),
            normalize_name(row.get("ap_name")),
            (row.get("port") or "").upper(),
        )
        iface = pot_iface_by_key.get(key) if row.get("port") else None
        pot_link_rows.append({
            "source_file": row.get("source_file"),
            "page": row.get("page"),
            "page_index": row.get("page_index"),
            "ap_name": row.get("ap_name"),
            "switch_name": row.get("switch_name"),
            "port": row.get("port"),
            "bracket": row.get("bracket"),
            "has_interface": "yes" if row.get("port") else "no",
            "pair_method": row.get("pair_method") or "",
            "pair_confidence": row.get("pair_confidence") or "",
            "pair_score": row.get("pair_score") if row.get("pair_score") != "" else "",
            "ap_shape_id": row.get("shape_id"),
            "interface_shape_id": (iface or {}).get("shape_id") or "",
            "ap_text": row.get("text"),
            "interface_text": (iface or {}).get("text") or "",
            "follow_up": row.get("follow_up") or "",
            "potential_tier": row.get("potential_tier") or "high",
            "potential_score": row.get("potential_score") or "",
            "potential_reasons": row.get("potential_reasons") or "",
            "visio_ip": row.get("visio_ip") or "",
            "visio_ip_read": row.get("visio_ip_read") or "",
        })
    for row_index, row in enumerate(pot_link_rows, 2):
        for col, name in enumerate(pot_link_cols, 1):
            cell = pot_links.cell(row_index, col, row.get(name, ""))
            cell.fill = pot_fill
    pot_links.auto_filter.ref = (
        f"A1:{get_column_letter(len(pot_link_cols))}{max(1, len(pot_link_rows) + 1)}"
    )
    pot_links.freeze_panes = "A2"

    pot_aps_sheet = book.create_sheet("Potential APs", 5)
    pot_ap_cols = [
        "source_file", "page", "ap_name", "has_interface", "switch_name", "port",
        "pair_method", "pair_confidence", "pair_score", "text", "shape_id",
        "follow_up", "potential_tier", "potential_score", "potential_reasons",
        "visio_ip", "visio_ip_read",
    ]
    _header(pot_aps_sheet, pot_ap_cols)
    pot_aps_high = [
        row for row in ordered
        if row.get("kind") == "potential-ap" and (row.get("potential_tier") or "high") == "high"
    ]
    for row_index, row in enumerate(pot_aps_high, 2):
        payload = dict(row)
        payload["has_interface"] = "yes" if row.get("port") else "no"
        payload["potential_tier"] = row.get("potential_tier") or "high"
        for col, name in enumerate(pot_ap_cols, 1):
            cell = pot_aps_sheet.cell(row_index, col, payload.get(name, ""))
            cell.fill = pot_fill
    pot_aps_sheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(pot_ap_cols))}{max(1, len(pot_aps_high) + 1)}"
    )
    pot_aps_sheet.freeze_panes = "A2"

    pot_aps_low_sheet = book.create_sheet("Potential APs (low)", 6)
    pot_ap_cols_low = [
        name for name in pot_ap_cols if name not in {"visio_ip", "visio_ip_read"}
    ]
    _header(pot_aps_low_sheet, pot_ap_cols_low)
    pot_aps_low = [
        row for row in ordered
        if row.get("kind") == "potential-ap" and (row.get("potential_tier") or "") == "low"
    ]
    for row_index, row in enumerate(pot_aps_low, 2):
        payload = dict(row)
        payload["has_interface"] = "yes" if row.get("port") else "no"
        payload["potential_tier"] = "low"
        for col, name in enumerate(pot_ap_cols_low, 1):
            cell = pot_aps_low_sheet.cell(row_index, col, payload.get(name, ""))
            cell.fill = pot_low_fill
    pot_aps_low_sheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(pot_ap_cols_low))}{max(1, len(pot_aps_low) + 1)}"
    )
    pot_aps_low_sheet.freeze_panes = "A2"

    pot_if_sheet = book.create_sheet("Potential Interfaces", 7)
    pot_if_cols = [
        "source_file", "page", "ap_name", "switch_name", "port", "bracket",
        "pair_method", "pair_confidence", "pair_score", "text", "shape_id", "follow_up",
    ]
    _header(pot_if_sheet, pot_if_cols)
    pot_ifs = [row for row in ordered if row.get("kind") == "potential-interface"]
    for row_index, row in enumerate(pot_ifs, 2):
        for col, name in enumerate(pot_if_cols, 1):
            cell = pot_if_sheet.cell(row_index, col, row.get(name, ""))
            cell.fill = pot_fill
    pot_if_sheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(pot_if_cols))}{max(1, len(pot_ifs) + 1)}"
    )
    pot_if_sheet.freeze_panes = "A2"

    file_sheet = book.create_sheet("Files")
    _header(file_sheet, FILE_COLUMNS)
    by_count = sorted(files, key=lambda item: (item["aps"], str(item["source_file"]).lower()))
    for row_index, item in enumerate(by_count, 2):
        for col, name in enumerate(FILE_COLUMNS, 1):
            file_sheet.cell(row_index, col, item.get(name, ""))
    file_sheet.auto_filter.ref = f"A1:{get_column_letter(len(FILE_COLUMNS))}{max(1, len(files) + 1)}"
    file_sheet.freeze_panes = "A2"
    file_sheet.column_dimensions["A"].width = 72

    sites = book.create_sheet("Sites")
    site_header = ["site", *[SITE_LABEL[kind] for kind in SITE_ORDER]]
    _header(sites, site_header)
    grouped = site_tally(rows, files)
    for row_index, site in enumerate(sorted(grouped, key=str.lower), 2):
        tally_site = grouped[site]
        sites.cell(row_index, 1, site)
        for col, kind in enumerate(SITE_ORDER, 2):
            sites.cell(row_index, col, tally_site.get(kind, 0))
    sites.auto_filter.ref = f"A1:{get_column_letter(len(site_header))}{max(1, len(grouped) + 1)}"
    sites.freeze_panes = "A2"
    sites.column_dimensions["A"].width = 28

    counts = book.create_sheet("Kinds")
    _header(counts, ["kind", "shapes"])
    tally = Counter(row["kind"] for row in rows)
    for offset, kind in enumerate(KINDS, 2):
        counts.cell(offset, 1, kind)
        counts.cell(offset, 2, tally.get(kind, 0))

    notes_sheet = book.create_sheet("Read notes")
    notes_sheet["A1"] = "Shapes"
    notes_sheet["B1"] = len(rows)
    notes_sheet["A2"] = "Access points (confirmed)"
    notes_sheet["B2"] = sum(item["aps"] for item in files)
    notes_sheet["A3"] = "Potential APs (verify)"
    notes_sheet["B3"] = sum(item.get("potential_aps", 0) for item in files)
    notes_sheet["A4"] = "Drawings with no confirmed access points"
    notes_sheet["B4"] = sum(1 for item in files if item["aps"] == 0)
    notes_sheet["A5"] = "Potential AP High / Low"
    notes_sheet["B5"] = (
        f"High={len(pot_aps_high)} (review first); Low={len(pot_aps_low)} "
        "(weaker: IP+box no port, or icon+IP+sibling)."
    )
    notes_sheet["A6"] = "AP <-> interface rule"
    notes_sheet["B6"] = (
        "Noise-cut edition: confirmed AP pairing unchanged from Link_better. "
        "Potential AP (Visio-only): MUST be SITE/FLOOR/CLOSET-Rn/location missing APn, "
        "plus IP+(port|box) or icon+IP+sibling. Hard-veto ETH-trunk, stack, CR/DR site "
        "or segment, bare interface-only, APCSW/ACSW/…, UPS/PDU/CCTV/NVR. "
        "High → Potential Links/APs; Low → Potential APs (low). No auto-rename."
    )
    notes_sheet["A7"] = "AP readiness (4 steps)"
    notes_sheet["B7"] = (
        "text + valid hostname + nearby IP + switch/port. "
        "4/4 exact; 3/4 high; 1–2/4 ignored (kind→other), except a sensed AP name and AP icon, which stays on Links with a blank IP when the sheet has no address. "
        "Certified pairs → Links. Uncertain geometry → Soft port links "
        "(port kept for humans). Step 03 uses soft rows only when you run "
        "with --soft / --trust-soft-port-links. "
        + (
            "--soft-inventory: 3/4 APs also on Links (readiness_3of4)."
            if soft
            else "3/4 without port stay on Links as readiness_3of4. "
        )
        + "loose_harvest is detect-only for auto Visio writes."
    )
    notes_sheet["A11"] = "Soft port links"
    notes_sheet["B11"] = len(soft_port_rows)
    from collections import Counter as _Ctr

    _pm = _Ctr(clean(r.get("pair_method") or "") or "(none)" for r in link_rows)
    _detect = sum(
        1
        for r in link_rows
        if clean(r.get("pair_method") or "")
        in {"loose_harvest", "readiness_3of4", "drawn_icon"}
        or "nearest" in clean(r.get("pair_method") or "").lower()
    )
    notes_sheet["A12"] = "IP pairing audit sheets"
    notes_sheet["B12"] = (
        "IP pairing audit: full voters, shape-ID deltas, heatmap 5x5 cells, "
        "k-means cluster, top-3 election candidates. "
        "Pairing rules ref + Voter weights document tiers and 9.09% per voter. "
        "Links + Shapes include compact audit_* columns."
    )
    notes_sheet["A8"] = "Links pairing stats (audit)"
    notes_sheet["B8"] = (
        f"rows={len(link_rows)}; detect-only-ish={_detect}; "
        f"loose_harvest={_pm.get('loose_harvest', 0)}; "
        f"readiness_3of4={_pm.get('readiness_3of4', 0)}; "
        f"certified-ish={_pm.get('same_label', 0) + sum(v for k, v in _pm.items() if '1x1' in k)}"
    )
    notes_sheet["A9"] = "port_compare_key"
    notes_sheet["B9"] = (
        "Normalized port for step 03 compare only — Visio ``port`` column stays as drawn."
    )
    notes_sheet["A10"] = "Skipped or unreadable"
    notes_sheet["A1"].font = Font(bold=True)
    for offset, note in enumerate(notes or ["None"], 1):
        cell = notes_sheet.cell(10 + offset, 1, note)
        cell.alignment = Alignment(wrap_text=True)
    notes_sheet.column_dimensions["A"].width = 110
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    print(f"02a saving Excel: {xlsx_path.name}", flush=True)
    stop_save = threading.Event()

    def _save_heartbeat() -> None:
        started = time.time()
        while not stop_save.wait(20):
            waited = int(time.time() - started)
            print(f"02a still saving Excel ({waited}s)", flush=True)

    threading.Thread(target=_save_heartbeat, daemon=True).start()
    try:
        book.save(xlsx_path)
    except PermissionError:
        saved = None
        for suffix in ("_new", "_new2", "_new3"):
            fallback = xlsx_path.with_name(xlsx_path.stem + suffix + xlsx_path.suffix)
            try:
                book.save(fallback)
                saved = fallback
                break
            except PermissionError:
                continue
        if saved is None:
            raise
        print(f"Excel is open, so this run was saved as {saved}")
        return saved
    finally:
        stop_save.set()
    return xlsx_path


def site_tally(rows: list[dict], files: list[dict]) -> dict[str, Counter]:
    grouped: dict[str, Counter] = {}
    for row in rows:
        site = Path(row["source_file"]).parent.name
        grouped.setdefault(site, Counter())[row["kind"]] += 1
    for item in files:
        grouped.setdefault(Path(item["source_file"]).parent.name, Counter())
    return grouped


def print_site_counts(rows: list[dict], files: list[dict]) -> None:
    grouped = site_tally(rows, files)
    print("")
    print("Elements in each site")
    for site in sorted(grouped, key=str.lower):
        tally = grouped[site]
        parts = [f"{SITE_LABEL[kind]} {tally.get(kind, 0)}" for kind in SITE_ORDER]
        print(f"{site}  " + "  ".join(parts))


def print_file_counts(files: list[dict]) -> None:
    print("")
    print("Access points in each drawing")
    for item in sorted(files, key=lambda row: (row["aps"], Path(row["source_file"]).name.lower())):
        name = Path(item["source_file"]).name
        mark = "  no AP data" if item["aps"] == 0 else ""
        print(f"APs {item['aps']:5}  {name}{mark}")
    print("")
    print("Interfaces in each drawing")
    for item in sorted(files, key=lambda row: (row["interfaces"], Path(row["source_file"]).name.lower())):
        name = Path(item["source_file"]).name
        mark = "  no interface data" if item["interfaces"] == 0 else ""
        print(f"Interfaces {item['interfaces']:5}  {name}{mark}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Visio.py: stricter AP↔interface linker + potential-AP "
            "detection (experimental; Visio.py unchanged; no DNAC)."
        )
    )
    parser.add_argument(
        "folder_pos",
        nargs="?",
        default=None,
        help="CDN/Visio root folder (optional positional; same as --folder)",
    )
    parser.add_argument("--folder", default=None, help="CDN/Visio root folder")
    parser.add_argument(
        "--xlsx",
        default=str(
            Path(__file__).resolve().parent
            / "Visio.xlsx"
        ),
    )
    parser.add_argument(
        "--soft",
        action="store_true",
        help="Treat 3/4 readiness APs (text+name+IP, no port) as real APs on Links.",
    )
    args = parser.parse_args(argv)
    folder = Path(args.folder_pos or args.folder or DEFAULT_FOLDER)
    rows, files, notes = collect(folder)
    saved = write_workbook(rows, files, Path(args.xlsx), notes, soft=bool(args.soft))
    print("")
    print(f"Shapes: {len(rows)}")
    ap_rows = [r for r in rows if r.get("kind") == "ap"]
    pot_aps = [r for r in rows if r.get("kind") == "potential-ap"]
    pot_high = [r for r in pot_aps if (r.get("potential_tier") or "high") == "high"]
    pot_low = [r for r in pot_aps if (r.get("potential_tier") or "") == "low"]
    linked = [r for r in ap_rows if (r.get("has_interface") == "yes") or r.get("port")]
    pot_linked = [r for r in pot_high if (r.get("has_interface") == "yes") or r.get("port")]
    exact = [r for r in ap_rows if clean(r.get("readiness_tier")) == "exact"]
    high = [r for r in ap_rows if clean(r.get("readiness_tier")) == "high"]
    ignored = sum(
        1 for r in rows if "readiness_ignore" in (r.get("follow_up") or "")
    )
    print(f"APs: {len(ap_rows)}")
    print(
        f"Readiness tiers: exact(4/4)={len(exact)}  high(3/4)={len(high)}  "
        f"ignored(1-2/4)={ignored}"
    )
    if args.soft and high:
        print(f"  --soft: {len(high)} high-readiness AP(s) also on Links (no port yet)")
    print(f"APs with interface (has_interface=yes): {len(linked)}")
    print(f"APs without interface (has_interface=no): {len(ap_rows) - len(linked)}")
    print(f"Potential APs total: {len(pot_aps)}")
    print(f"Potential APs High (review first): {len(pot_high)}")
    print(f"Potential APs Low (weaker): {len(pot_low)}")
    print(f"Potential APs High with potential interface: {len(pot_linked)}")
    print(f"Potential APs High without interface: {len(pot_high) - len(pot_linked)}")
    methods = Counter(r.get("pair_method") or "none" for r in linked)
    for method, count in sorted(methods.items()):
        print(f"  link {method}: {count}")
    pot_methods = Counter(r.get("pair_method") or "none" for r in pot_linked)
    for method, count in sorted(pot_methods.items()):
        print(f"  potential link {method}: {count}")
    print(f"Interfaces: {sum(1 for r in rows if r.get('kind') == 'interface')}")
    print(
        f"Potential interfaces: "
        f"{sum(1 for r in rows if r.get('kind') == 'potential-interface')}"
    )
    print(f"Excel: {saved}")
    print_site_counts(rows, files)
    print_file_counts(files)
    for note in notes:
        if "skipped, old" in note or "skipped, decommissioned" in note or "skipped, marked" in note or "skipped page" in note:
            continue
        print("NOTE:", note)
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
