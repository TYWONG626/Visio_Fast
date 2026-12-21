# -*- coding: utf-8 -*-
"""KeepStyle + unpaired-only nearest Visio suggestion (standalone).

Based on Compare_Visio_AP_Switch_Port_to_FINAL_DNAC_Recommend_KeepStyle.py.
Does not import that file.

Nearest / near-miss behavior
----------------------------
When a DNAC AP is not paired, ``nearest_visio_ap_name`` is chosen only from
Visio APs that are still unpaired (already-paired Visio names are never reused).
Among candidates, string similarity still wins; same site, then same floor,
then same closet/rack get a slight priority boost for ties / near-ties.
The same path bonuses are used when building real pairs.

Standalone. Needs: openpyxl, aspose-diagram-python, Python stdlib.

    python Compare_Visio_AP_Switch_Port_to_FINAL_DNAC_Recommend_KeepStyle_UnpairedNearest.py
    python Compare_Visio_AP_Switch_Port_to_FINAL_DNAC_Recommend_KeepStyle_UnpairedNearest.py --cdn "CDN\\CDN_TEST"
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from collections import Counter, defaultdict
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
DEFAULT_CDN_TEST = ROOT / "work" / "CDN"
DEFAULT_LICENSE = ROOT / "Aspose.License.txt"

_SCRIPTS = ROOT / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
try:
    from common import (
        canonical_visio_ip,
        grade_visio_ip_for_edit,
        name_matches_through_ap_index,
        normalize_ip,
        port_drawing_typo_target,
        visio_ip_auto_ok_flag,
        visio_link_auto_edit_ok,
        visio_pair_detect_only,
    )
except Exception:  # pragma: no cover - standalone copy without scripts/common
    canonical_visio_ip = None  # type: ignore
    grade_visio_ip_for_edit = None  # type: ignore
    name_matches_through_ap_index = None  # type: ignore
    normalize_ip = None  # type: ignore
    port_drawing_typo_target = None  # type: ignore
    visio_ip_auto_ok_flag = None  # type: ignore
    visio_link_auto_edit_ok = None  # type: ignore
    visio_pair_detect_only = None  # type: ignore

COMPARE_SHEETS = [
    "02  Same name",
    "03  Small difference",
    "03A  Cisco, CDP off",
    "04  Names crossed",
    "05  Port wording",
    "06  KTO labels",
    "07 SSP 4F C1 and C2",
    "08 Follow up",
    "09 Testing, decom or dead",
]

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

PAIR_MIN = 0.90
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

REC_AP_PREFIX = "Update Visio AP name to match DNAC: "
REC_AP_COSMETIC_PREFIX = "Update Visio AP name (cosmetic spacing/symbol): "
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
            HERE / "FINAL_Visio_AP_Interface_Link.xlsx",
            HERE / "FINAL_Visio_to_AP.xlsx",
        ]
    )
    return found or (HERE / "FINAL_Visio_AP_Interface_Link.xlsx")


def default_final_xlsx() -> Path:
    preferred = [
        HERE / "FINAL AP LIST.xlsx",
        HERE / "FINAL AP LIST 1.xlsx",
        *sorted(HERE.glob("FINAL AP LIST*.xlsx")),
    ]
    return _pick_existing(preferred) or (HERE / "FINAL AP LIST.xlsx")


def default_out_xlsx() -> Path:
    return HERE / "Compare_Visio_AP_Switch_Port_to_FINAL_DNAC_KeepStyle_UnpairedNearest.xlsx"


def default_actions_xlsx() -> Path:
    return HERE / "Compare_Visio_AP_Switch_Port_to_FINAL_DNAC_Actions_KeepStyle_UnpairedNearest.xlsx"


def default_log_stem() -> Path:
    return HERE / "Visio_DNAC_fix_log_KeepStyle_UnpairedNearest"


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


def similarity(left: str, right: str) -> float:
    a = normalize_name(left)
    b = normalize_name(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def switch_similarity(left: str, right: str) -> float:
    a = normalize_switch(left)
    b = normalize_switch(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def port_exact_match(left: str, right: str) -> bool:
    try:
        from common import port_exact_match as _pem

        return _pem(left, right)
    except ImportError:
        lk, ln = parse_port(left)
        rk, rn = parse_port(right)
        if not lk or not rk or not ln or not rn:
            a = normalize_port(left)
            b = normalize_port(right)
            return bool(a) and a == b
        return lk == rk and ln == rn


_PORT_TOKEN_RE = re.compile(
    r"(?i)\b("
    r"(?:MultiGE|TwoGigabitEthernet|FiveGigabitEthernet|TenGigabitEthernet|"
    r"GigabitEthernet|TwentyFiveGigE|TwentyFiveGigabitEthernet|FastEthernet|"
    r"TW|TWE|TE|FI|MU|GE|Gi|Te|Fi|FA|Ten)"
    r"[ \t]*/?[ \t]*\d+(?:[ \t]*[/\-][ \t]*\d+){0,3}"
    r")\b"
)


def extract_visio_port_token(text: str) -> str:
    """Return the interface port token only (drop switch path and ``(notes)``).

    Brackets after the port (e.g. ``Gi1/0/46( A19 – A20)``) are normal Visio
    annotation and are stripped before spacing checks.
    """
    raw = clean(text)
    if not raw:
        return ""
    # Prefer an explicit port match inside longer interface labels
    matches = list(_PORT_TOKEN_RE.finditer(raw))
    if matches:
        # Last match is usually the real port after a switch hostname path
        return matches[-1].group(1).strip()
    # Short cell already is a port (+ optional bracket note)
    head = re.split(r"[\(\[]", raw, maxsplit=1)[0].strip()
    kind, numbers = parse_port(head)
    if kind and numbers:
        # Reject switch/AP hostname paths mistaken for ports
        if re.search(r"(?i)(?:ST\d+|SWS)|C\d{4}|AP\d{1,3}", head):
            return ""
        if head.count("/") > 3:
            return ""
        return head
    return ""


def visio_port_has_cosmetic_spacing(port: str) -> bool:
    """True when the *port token* has unnecessary spaces (info may still be exact).

    Examples flagged: ``TE2/0/ 48``, ``GE1 / 0 / 24``, ``Gi1/0/ 1``.
    Not flagged: ``TE2/0/48``, ``Gi1/0/46( A19 – A20)`` (bracket note is normal),
    clean ``MU1/0/1`` / ``GE1/0/46``.
    """
    token = extract_visio_port_token(port)
    if not token:
        # Fall back only when the whole string is already a short port body
        head = re.split(r"[\(\[]", clean(port), maxsplit=1)[0].strip()
        kind, numbers = parse_port(head)
        if not (kind and numbers):
            return False
        token = head
    # Never consider bracket/note tails
    token = re.split(r"[\(\[]", token, maxsplit=1)[0].strip()
    if not token:
        return False
    # Real spacing quirks inside the port token only
    if re.search(r"\d[ \t]+[/\-]|[/\-][ \t]+\d", token):
        return True
    if re.search(
        r"(?i)\b(?:TE|TW|TWE|GE|Gi|Fi|FA|MU|Ten|MultiGE|TwoGigabitEthernet|"
        r"FiveGigabitEthernet|TenGigabitEthernet|GigabitEthernet|"
        r"TwentyFiveGigE|FastEthernet)[ \t]+\d",
        token,
    ):
        return True
    return False


def annotate_port_cosmetic_flags(rows: list[dict]) -> list[dict]:
    """Tag rows whose Visio *port token* has spacing quirks (flag only; no auto-edit).

    Ignores normal ``(cabinet / jack)`` notes after the port. Does not flag clean
    ports. Sets:
      port_cosmetic_followup, port_cosmetic_tag, port_cosmetic_reason,
      port_cosmetic_suggested (compact Visio-style port token)
    """
    for row in rows or []:
        candidates = [
            clean(row.get("visio_port") or ""),
            clean(row.get("interface_text") or ""),
        ]
        probe = ""
        for cand in candidates:
            if cand and visio_port_has_cosmetic_spacing(cand):
                probe = extract_visio_port_token(cand) or re.split(
                    r"[\(\[]", cand, maxsplit=1
                )[0].strip()
                break
        if not probe or not visio_port_has_cosmetic_spacing(probe):
            row["port_cosmetic_followup"] = False
            row["port_cosmetic_tag"] = ""
            row["port_cosmetic_reason"] = ""
            row["port_cosmetic_suggested"] = ""
            continue
        suggested = to_visio_port_style(probe) or re.sub(r"[ \t]+", "", probe)
        # Safety: suggested must look like a port, not a hostname path
        sk, sn = parse_port(suggested)
        if not (sk and sn) or suggested.count("/") > 3:
            row["port_cosmetic_followup"] = False
            row["port_cosmetic_tag"] = ""
            row["port_cosmetic_reason"] = ""
            row["port_cosmetic_suggested"] = ""
            continue
        dnac = clean(row.get("dnac_port") or "")
        same_info = (not dnac) or port_exact_match(probe, dnac)
        typo_target = ""
        if port_drawing_typo_target is not None and dnac:
            typo_target = port_drawing_typo_target(probe, dnac)
        row["port_cosmetic_followup"] = True
        row["port_cosmetic_tag"] = "PORT_COSMETIC_SPACING"
        row["port_cosmetic_suggested"] = suggested
        if typo_target:
            row["port_cosmetic_reason"] = (
                f"Visio port token {probe!r} has a space or an extra slash; "
                f"step 04 replaces it with {typo_target!r}."
            )
        elif same_info:
            row["port_cosmetic_reason"] = (
                f"Visio port spacing quirk ({probe!r} → prefer {suggested!r}); "
                "port identity matches catalog — Visio editor cleanup only (not auto-edited). "
                "Bracket notes after the port are normal and are not the issue."
            )
        else:
            row["port_cosmetic_reason"] = (
                f"Visio port spacing quirk ({probe!r} → prefer {suggested!r}); "
                "also check catalog port value."
            )
    return rows


def port_similarity(left: str, right: str) -> float:
    if not _port_body(left) or not _port_body(right):
        return 0.0
    return 1.0 if port_exact_match(left, right) else 0.0


def site_code(name: str) -> str:
    key = normalize_name(name)
    return key.split("-", 1)[0] if key else ""


def ap_path_parts(name: str) -> dict[str, str]:
    """Pull site / floor / closet-rack tokens from an AP hostname.

    Examples (after normalize):
      YTB-4F-C1-R1-AP10-5F-CONF-RM-2
        site=YTB, floor=4F, closet_rack=C1-R1
      CLKTWR-2F-TB-R1-AP1-...
        site=CLKTWR, floor=2F, closet_rack=TB-R1
    """
    key = normalize_name(name)
    parts = [p for p in key.split("-") if p]
    out = {"site": "", "floor": "", "closet_rack": ""}
    if not parts:
        return out
    out["site"] = parts[0]
    floor = ""
    floor_idx = -1
    for i, part in enumerate(parts[1:], start=1):
        if re.fullmatch(r"\d{1,2}F", part) or re.fullmatch(r"G?F", part) or part in {"GF", "BF", "RF", "UG"}:
            floor = part
            floor_idx = i
            break
    out["floor"] = floor
    # Closet + rack: tokens after floor until APxx (e.g. C1-R1, TB-R1, AC-R2)
    start = floor_idx + 1 if floor_idx >= 0 else 1
    closet_bits: list[str] = []
    for part in parts[start:]:
        if re.fullmatch(r"AP\d{1,3}", part):
            break
        closet_bits.append(part)
        if len(closet_bits) >= 3:
            break
    out["closet_rack"] = "-".join(closet_bits)
    return out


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


def recommend_visio_ap_name(paired: bool, visio_ap: str, dnac_ap: str) -> str:
    """Recommend writing the catalog hostname into Visio.

    When logical names match (``normalize_name``) but the raw string differs
    (e.g. Visio ``/`` vs DNAC/LLDP/NCE ``_``), still recommend the catalog
    string so separators stick to the source of truth.
    """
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
    return f"{REC_AP_PREFIX}{dnac}"


def is_valid_dnac_port(port: str) -> bool:
    """True when DNAC has a real access port worth writing into Visio.

    Rejects blank / missing values and placeholder ports such as GigabitEthernet0 / GE0
    (no slot/module path). Valid examples: GigabitEthernet1/0/24, TwentyFiveGigE1/0/1.
    """
    raw = clean(port)
    if not raw:
        return False
    kind, numbers = parse_port(raw)
    if not kind or not numbers:
        return False
    # Placeholder / chassis-only ports (…0 with no /x/y)
    if re.fullmatch(r"0+", numbers.replace("/", "").replace("-", "")) and "/" not in numbers and "-" not in numbers:
        return False
    if numbers in {"0", "0/0", "0/0/0"}:
        return False
    return True


def recommend_visio_port(paired: bool, port_status: str, dnac_port: str, visio_port: str) -> str:
    if not paired:
        return ""
    if port_status == "exact":
        return ""
    if not is_valid_dnac_port(dnac_port):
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
    """Pull the AP hostname out of a recommend_* cell.

    Accepts the canonical KeepStyle prefix and a few historical variants so a
    wrong wording (e.g. 'catalog' vs 'DNAC') cannot silently yield '' and wipe
    Visio text.
    """
    raw = (text or "").strip()
    if not raw:
        return ""
    prefixes = (
        REC_AP_PREFIX,
        REC_AP_COSMETIC_PREFIX,
        "Update Visio AP name to match catalog: ",
        "Update Visio AP name to match DNAC:",  # missing trailing space
        "Update Visio AP name to match catalog:",
        "Update Visio AP name (cosmetic spacing/symbol):",
    )
    for prefix in prefixes:
        if raw.startswith(prefix):
            return raw[len(prefix) :].strip()
    # Bare hostname already (no prefix)
    if _has_ap_token(raw) and "\n" not in raw and len(raw) < 200:
        return raw
    return ""


def _ap_content_lines(text: str) -> list[str]:
    """Non-empty lines from an AP label (hard Visio line breaks)."""
    return [ln for ln in re.split(r"\r\n|\n|\r", text or "") if ln.strip()]


def _ap_hostname_has_description(hostname: str) -> bool:
    """True when APx has a room/desc suffix (``AP12-Male-toilet``), not bare ``AP12``.

    Bare path+APx names stay on one line with the path. A break before bare APx
    overflows dotted boxes when the same shape also holds IP and port lines.
    """
    flat = re.sub(
        r"[\r\n]+",
        "",
        normalize_visio_label_text(hostname or ""),
    ).strip()
    if not flat:
        return False
    m = re.search(r"(?i)AP\d{1,3}(.*)$", flat)
    if not m:
        return False
    rest = (m.group(1) or "").strip()
    # Desc after APx: -Lobby, _Store, (note). Trailing slash or space alone is not a desc.
    return bool(rest) and bool(re.search(r"[A-Za-z0-9(]", rest))


def _hinge_ap_hostname(new_flat: str) -> str | None:
    """Insert a hard break after the last path '/' (or '_') immediately before APx.

    Returns None when the name has no safe hinge point, or when APx has no
    description (bare ``…/AP4`` stays on the path line).
    """
    flat = (new_flat or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not flat or "\n" in flat:
        # Already multi-line — normalize to a single hinge before APx if possible.
        collapsed = collapse_ap_layout_hinges(flat).replace("\n", "")
        flat = collapsed or flat
    if not _ap_hostname_has_description(flat):
        return None
    # Prefer …/APx-  (slash path). Keep '/' on line 1.
    m = re.search(r"(?i)/(AP\d{1,3}(?:-|\b))", flat)
    if m and m.start(1) > 0:
        return flat[: m.start(1)] + "\n" + flat[m.start(1) :]
    # Underscore path still used on some drawings: …_APx-
    m = re.search(r"(?i)_(AP\d{1,3}(?:-|\b))", flat)
    if m and m.start(1) > 0:
        return flat[: m.start(1)] + "\n" + flat[m.start(1) :]
    return None


def _trailing_break_count(text: str) -> tuple[int, bool]:
    """Return (count of trailing line breaks, prefer_crlf) after normalizing to \\n."""
    raw = text or ""
    prefer_crlf = "\r\n" in raw
    t = raw.replace("\r\n", "\n").replace("\r", "\n")
    n = 0
    while t.endswith("\n"):
        n += 1
        t = t[:-1]
    return n, prefer_crlf


def _apply_trailing_newlines(body: str, old_raw: str) -> str:
    """Strip trailing breaks on body, then re-apply exactly old_raw's trailing count.

    Prevents growing ``\\r\\n`` into ``\\r\\n\\r\\n`` when a writer both keeps the
    original trailer and also appends another. Combined AP+IP boxes only need
    newlines *between* fields — not an extra blank line at the end.
    """
    n, prefer_old = _trailing_break_count(old_raw)
    prefer_crlf = prefer_old or ("\r\n" in (body or ""))
    core = (body or "").replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    if prefer_crlf:
        core = core.replace("\n", "\r\n")
    if n <= 0:
        return core
    nl = "\r\n" if prefer_crlf else "\n"
    return core + (nl * n)


def format_ap_name_like_old(old_text: str, new_ap: str) -> str:
    """Format the new AP hostname for Visio write.

    Accuracy: hostname characters match catalog/new_ap (layout only differs).
    Layout: a hard break after the last path '/' (or '_') and before APx is used
    only when APx has a description (``AP12-Male-toilet``). Bare ``…/AP4`` stays
    on that same line so IP and port lines below are not pushed down.

    Also preserves hinge-only / old 2-line habits and the YTB safety case where the
    old span is a bare APx line (do not paste a full Site/…/APx into that line).

    Does not append trailing newlines — callers use ``_apply_trailing_newlines``
    so the full label keeps the original trailing count (no double blank line).
    """
    new_flat = (new_ap or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not new_flat:
        return new_flat

    old = old_text or ""
    prefer_crlf = "\r\n" in old or "\r\n" in (new_ap or "")
    # Default to CRLF for Visio when old had no newline cue (common on Windows drawings).
    if not re.search(r"[\r\n]", old) and not prefer_crlf:
        prefer_crlf = True
    content = _ap_content_lines(old)

    def _finish(body: str) -> str:
        body = body.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
        if prefer_crlf:
            body = body.replace("\n", "\r\n")
        return body

    # Safety: never paste a full Site/Floor/.../APx into a bare APx-desc line.
    # That is what doubled YTB paths (path line + full name on line 2).
    if len(content) >= 1:
        old_one = content[0]
        if re.match(r"(?i)^AP(?:-\d{1,3}|\d{1,3})", old_one.strip()) and (
            len(content) == 1
            or all(re.match(r"(?i)^AP\d{1,3}", ln.strip()) for ln in content)
        ):
            # Only when the AP *span* itself is bare APx (not a full path label).
            if not re.search(r"[/]", old_one):
                m = re.search(r"(?i)(?:^|/)(AP\d{1,3}-.*)$", new_flat)
                if m and not re.match(r"(?i)^AP\d{1,3}", new_flat):
                    return _finish(m.group(1))

    hinged = _hinge_ap_hostname(new_flat)
    if hinged:
        return _finish(hinged)
    return _finish(new_flat)


_IP_ADDR_RE = re.compile(r"\b\d{1,3}(?:\.\d{1,3}){3}\b")
_MAC_ADDR_RE = re.compile(
    r"\b[0-9a-f]{4}(?:\.[0-9a-f]{4}){2}\b|\b[0-9a-f]{2}(?::[0-9a-f]{2}){5}\b",
    re.I,
)
_IFACE_TOKEN_RE = re.compile(
    r"(?i)\b(?:MultiGE|TwoGigabitEthernet|FiveGigabitEthernet|TenGigabitEthernet|"
    r"GigabitEthernet|TwentyFiveGigE|TwentyFiveGigabitEthernet|FastEthernet|"
    r"TW|TWE|TE|FI|MU|GE|Gi|Te|Fi|FA|Ten)\s*/?\s*\d+(?:[/\-]\d+){0,3}\b"
)
_NON_AP_PORT_LINE_RE = re.compile(
    r"(?i)^\s*(?:MultiGE|TwoGigabitEthernet|FiveGigabitEthernet|TenGigabitEthernet|"
    r"GigabitEthernet|TwentyFiveGigE|TwentyFiveGigabitEthernet|FastEthernet|"
    r"TW|TWE|TE|FI|MU|GE|Gi|Te|Fi|FA|Ten)\s*/?\s*\d+(?:[/\-]\d+){0,3}\s*$"
)
_SAME_LINE_EXTRA_RE = re.compile(
    r"(?is)^(?P<ap>.*?)(?P<extra>(?:\s+\d{1,3}(?:\.\d{1,3}){3}\b.*|"
    r"\s+(?:MultiGE|TwoGigabitEthernet|FiveGigabitEthernet|TenGigabitEthernet|"
    r"GigabitEthernet|TwentyFiveGigE|TW|TWE|TE|FI|MU|GE|Gi|Te|Fi|FA|Ten)"
    r"\s*/?\s*\d+(?:[/\-]\d+){0,3}\b.*))$"
)
# Same-line peel: hostname … then IP and/or interface (allow thin separators).
_EMBEDDED_EXTRA_TAIL_RE = re.compile(
    r"(?is)^(?P<ap>.*?(?:AP\d{1,3}\b[-A-Za-z0-9_/]*))"
    r"(?P<sep>[\s,;|/]+)"
    r"(?P<extra>(?:"
    r"\d{1,3}(?:\.\d{1,3}){3}"
    r"|(?:MultiGE|TwoGigabitEthernet|FiveGigabitEthernet|TenGigabitEthernet|"
    r"GigabitEthernet|TwentyFiveGigE|TW|TWE|TE|FI|MU|GE|Gi|Te|Fi|FA|Ten)"
    r"\s*/?\s*\d+(?:[/\-]\d+){0,3}"
    r").*)$"
)


# After APx digits: end, or ASCII sep / whitespace (Visio often has "AP11 - desc").
_AP_HOST_TOKEN_RE = re.compile(r"(?i)(?<![A-Za-z0-9])AP\d{1,3}(?=(?:$|[-_/\s]))")
# Visio sometimes writes the AP number as AP-11. Used only when the text has no APn.
_AP_HYPHEN_NUMBER_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])AP-\d{1,3}(?=(?:$|[-_/\s]))"
)
_SWITCH_HOSTNAME_LINE_RE = re.compile(
    r"(?i)(?:^|/)(?:ST\d+|SWS\d*)-|C2960|C9300|C9200|C3750|C3650|C3850|"
    r"C9130|C9120|C9115|C2802|C3802|AIR-"
)
# Visio/Word: line separator, paragraph separator, en/em/minus dashes
_VISIO_UNICODE_DASHES = (
    "\u2010\u2011\u2012\u2013\u2014\u2015\u2212\ufe58\ufe63\uff0d"
)


def normalize_visio_label_text(text: str) -> str:
    """Normalize Visio quirks so APx detection and AP rewrites can succeed.

    - U+2028 / U+2029 → normal newlines
    - Typographic dashes → ASCII '-'
    - 'AP11 - Desc' / 'AP11–Desc' → 'AP11-Desc'
    - '/ AP1-' / '_ AP3-' → '/AP1-' / '_AP3-' (horizontal space only)
    - Does NOT collapse a layout hinge newline after '/' before APx
      (…/\\r\\nAPx stays two lines for Visio write layout).
    """
    if not text:
        return ""
    t = str(text).replace("\u2028", "\n").replace("\u2029", "\n")
    for ch in _VISIO_UNICODE_DASHES:
        t = t.replace(ch, "-")
    # Horizontal whitespace only — \\s would eat the path/APx layout \\n hinge.
    t = re.sub(r"(?i)([/_-])[^\S\r\n]+(AP\d{1,3}\b)", r"\1\2", t)
    t = re.sub(r"(?i)\b(AP\d{1,3})[^\S\r\n]*-[^\S\r\n]*", r"\1-", t)
    return t


def _alnum_skeleton(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "", (text or "").upper())


def _newlines_to_lf(text: str) -> str:
    """Unify Visio hard breaks to \\n (including U+2028 / U+2029)."""
    t = (text or "").replace("\u2028", "\n").replace("\u2029", "\n")
    return t.replace("\r\n", "\n").replace("\r", "\n")


def collapse_ap_layout_hinges(text: str) -> str:
    """Remove only layout breaks after the last path '/' and/or before APx.

    Classic human-readable Visio pattern:
        ST1/11F/C1-R1/
        AP11-Lift_Lobby
    Those newlines are presentation, not hostname content.
    """
    t = _newlines_to_lf(text)
    # …/\\nAPx  or  …/\\n  APx
    t = re.sub(r"(?i)(/\s*)\n+(\s*)(?=AP\d{1,3}\b)", r"\1", t)
    # newline immediately before APx (path already ended on prior line)
    t = re.sub(r"(?i)\n+(?=AP\d{1,3}(?:-|\b))", "", t)
    return t


def is_ap_layout_hinge_only(text: str) -> bool:
    """True when every hard break is a path/APx layout hinge (plus trailing NL).

    Used to leave correct 2-line AP names alone so they stay inside dotted boxes.
    Requires a real ``…/\\nAPx`` (or ``…_\\nAPx``) break — trailing ``\\r\\n`` alone
    on a single-line hostname is not a layout hinge.
    """
    s = text or ""
    if not s or not re.search(r"[\r\n\u2028\u2029]", s):
        return False
    if not _has_ap_token(s):
        return False
    lf = _newlines_to_lf(s)
    if not (
        re.search(r"(?i)/\s*\n\s*AP\d{1,3}\b", lf)
        or re.search(r"(?i)_\s*\n\s*AP\d{1,3}\b", lf)
    ):
        return False
    body = lf.strip("\n")
    collapsed = collapse_ap_layout_hinges(body).strip("\n")
    if "\n" in collapsed:
        return False
    return bool(collapsed.strip()) and _has_ap_token(collapsed)


def ap_label_missing_path_ap_hinge(text: str) -> bool:
    """True when Site/…/closet can hinge before APx but Visio text does not.

    Expectation: hard break after the last path '/' (or '_') so ``APxx-desc`` is
    on the next line. Single-line ``SSP/4F/C2-R2/AP12-Male-toilet`` needs a rewrite;
    already-hinged forms and bare ``…/AP4`` (no description) do not.
    """
    raw = text or ""
    if not raw.strip() or not _has_ap_token(raw):
        return False
    ap_part, _extras = _split_ap_label_and_extras(raw, "")
    probe = (ap_part or raw).strip()
    if not probe or not _has_ap_token(probe):
        return False
    lf = _newlines_to_lf(probe)
    # Already has the standard path → APx layout break
    if re.search(r"(?i)/\s*\n\s*AP\d{1,3}\b", lf) or re.search(
        r"(?i)_\s*\n\s*AP\d{1,3}\b", lf
    ):
        return False
    if is_ap_layout_hinge_only(probe):
        return False
    flat = re.sub(
        r"[\r\n]+",
        "",
        display_name(collapse_ap_layout_hinges(normalize_visio_label_text(probe))),
    )
    # Bare APx stays on the path line. Never promote a layout-only hinge.
    if not flat or not _ap_hostname_has_description(flat):
        return False
    if not _hinge_ap_hostname(flat):
        return False
    return True


def combined_label_has_bare_ap_line_break(text: str) -> bool:
    """True when a combined box still breaks a bare APx onto its own line.

    Example::

        LGM/2F/C3-R2/
        AP4
        10.240.196.116 TE2/0/48

    The hostname has no ``-desc`` / ``_desc``, so path and ``APx`` should be one
    line. IP and port lines are not part of the hostname.
    """
    raw = text or ""
    if not raw.strip() or not _has_ap_token(raw):
        return False
    if len(_unique_ap_ids(raw)) != 1:
        return False
    text_lf = _newlines_to_lf(normalize_visio_label_text(raw))
    lines = text_lf.split("\n")
    for i, ln in enumerate(lines):
        if i == 0 or not _is_path_prefix_line(lines[i - 1]):
            continue
        if not _has_ap_token(ln) or _is_switch_line(ln):
            continue
        core = _hostname_core_in_line(ln)
        host_line = (core[0] if core else ln).strip()
        if not re.fullmatch(r"(?i)AP\d{1,3}", host_line):
            continue
        flat = re.sub(r"[\s\r\n]+", "", (lines[i - 1] or "") + host_line)
        if _ap_hostname_has_description(flat):
            continue
        return True
    return False


def visio_text_has_non_hinge_cosmetic_quirks(text: str) -> bool:
    """Spacing/symbol quirks that are NOT the path/APx layout hinge."""
    s = text or ""
    if not s:
        return False
    # Inspect after removing path/APx layout breaks so '\r\n' before APx is not
    # mistaken for a horizontal space (\\s matches newlines).
    probe = collapse_ap_layout_hinges(s)
    if any(ch in probe for ch in _VISIO_UNICODE_DASHES) or any(
        ch in s for ch in _VISIO_UNICODE_DASHES
    ):
        return True
    # Horizontal space only (not \\n) between path sep and APx.
    if re.search(r"(?i)[/_-][^\S\r\n]+AP\d{1,3}\b", probe):
        return True
    if re.search(r"(?i)\bAP\d{1,3}[^\S\r\n]*-[^\S\r\n]+", probe) or re.search(
        r"(?i)\bAP\d{1,3}[^\S\r\n]+-[^\S\r\n]*", probe
    ):
        return True
    # Soft line separators count as quirks only when they are not a pure hinge.
    if ("\u2028" in s or "\u2029" in s) and not is_ap_layout_hinge_only(s):
        return True
    raw_n = _newlines_to_lf(probe).strip("\n")
    norm_n = _newlines_to_lf(normalize_visio_label_text(probe)).strip("\n")
    if "\n" in raw_n:
        # Non-hinge breaks inside the label → treat as needing cleanup.
        return True
    if raw_n != norm_n and _alnum_skeleton(raw_n) == _alnum_skeleton(norm_n):
        return True
    return False


def visio_text_has_cosmetic_quirks(text: str) -> bool:
    """True when Visio label text has spacing/symbol quirks worth rewriting.

    A hard break after the last '/' / before APx alone is layout — not a quirk.
    """
    if is_ap_layout_hinge_only(text) and not visio_text_has_non_hinge_cosmetic_quirks(
        text
    ):
        return False
    return visio_text_has_non_hinge_cosmetic_quirks(text)


def cosmetic_clean_ap_hostname(name: str) -> tuple[str, bool]:
    """Return (cleaned_hostname, changed) for high-confidence spacing/symbol cleanup.

    Refuses when the alphanumeric skeleton would change (not a rename).
    Layout hinges (\\\\r\\\\n before APx) alone do not count as a change.
    """
    raw = (name or "").strip()
    if not raw or not _has_ap_token(raw):
        return raw, False
    if is_ap_layout_hinge_only(raw) and not visio_text_has_non_hinge_cosmetic_quirks(
        raw
    ):
        # Keep multi-line presentation; logical hostname unchanged.
        return display_name(collapse_ap_layout_hinges(raw)), False
    flat = normalize_visio_label_text(collapse_ap_layout_hinges(raw))
    flat = re.sub(r"[\r\n]+", "", flat)
    cleaned = display_name(flat)
    if not cleaned or not _has_ap_token(cleaned):
        return raw, False
    if _alnum_skeleton(raw) != _alnum_skeleton(cleaned):
        return raw, False
    changed = cleaned != display_name(collapse_ap_layout_hinges(raw)) or (
        visio_text_has_non_hinge_cosmetic_quirks(raw)
    )
    return cleaned, changed


def cosmetic_ap_edit_target(row: dict) -> tuple[str, bool]:
    """Hostname to write for cosmetic-only Visio quirks, if any.

    When catalog (DNAC/LLDP/NCE) name already matches Visio by normalize_name,
    prefer the catalog hostname as the write target — except when the only
    difference in live text is a path/APx layout hinge (\\\\r\\\\n), which is
    left alone (good / no change) so labels stay inside dotted boxes.

    Missing hinge (single-line ``…/APxx-…`` when a path hinge is possible) is
    treated as a cosmetic layout edit so 04_1 writes the standard 2-line form.

    Returns ("", False) when no safe cosmetic edit is needed.
    """
    visio = display_name(
        row.get("visio_ap_name") or row.get("nearest_visio_ap_name") or ""
    )
    dnac = display_name(row.get("dnac_ap_name") or "")
    ap_text = row.get("ap_text") or ""

    # Combined box: path/\\n bare APx + IP/port. Collapse only the hostname lines.
    combo_src = ap_text if (ap_text and _has_ap_token(ap_text)) else ""
    if combo_src and combined_label_has_bare_ap_line_break(combo_src):
        if dnac and visio and normalize_name(dnac) == normalize_name(visio):
            return dnac, True
        if visio and not _ap_hostname_has_description(visio):
            return visio, True
        if dnac and not _ap_hostname_has_description(dnac):
            return dnac, True

    # Pure layout hinge + name already matches catalog → do not rewrite,
    # unless raw separators differ (_ vs /) — then catalog hostname wins.
    # Exception: bare APx (no desc) should stay one line — collapse an unnecessary hinge.
    hinge_src = ap_text if re.search(r"[\r\n\u2028\u2029]", ap_text or "") else visio
    if hinge_src and is_ap_layout_hinge_only(hinge_src):
        flat = display_name(collapse_ap_layout_hinges(hinge_src))
        if flat and not _ap_hostname_has_description(flat):
            if dnac and normalize_name(dnac) == normalize_name(flat or visio):
                return dnac, True
            if visio and normalize_name(visio) == normalize_name(flat):
                return (
                    dnac
                    if dnac and normalize_name(dnac) == normalize_name(visio)
                    else visio
                ), True
        if not visio_text_has_non_hinge_cosmetic_quirks(hinge_src):
            if dnac and normalize_name(dnac) == normalize_name(flat or visio):
                if display_name(dnac) == display_name(flat or visio):
                    return "", False
                return dnac, True
            if visio and normalize_name(visio) == normalize_name(flat):
                if dnac and normalize_name(dnac) == normalize_name(visio) and dnac != visio:
                    return dnac, True
                return "", False

    # Bare APx already on one line, and the characters already match: do not
    # rewrite the name. IP/port lines under it are not a name change.
    if (
        dnac
        and visio
        and normalize_name(dnac) == normalize_name(visio)
        and display_name(dnac) == display_name(visio)
        and not _ap_hostname_has_description(visio)
    ):
        src = ap_text if (ap_text and _has_ap_token(ap_text)) else visio
        if src and not combined_label_has_bare_ap_line_break(src) and not is_ap_layout_hinge_only(
            src
        ):
            return "", False

    # Missing path/APx hinge (e.g. flat SSP/…/AP12-…) while name matches catalog
    # → rewrite so format_ap_name_like_old inserts the standard break.
    hinge_probe = ap_text if (ap_text and _has_ap_token(ap_text)) else visio
    if hinge_probe and ap_label_missing_path_ap_hinge(hinge_probe):
        flat_probe = display_name(
            collapse_ap_layout_hinges(normalize_visio_label_text(hinge_probe))
        )
        flat_probe = re.sub(r"[\r\n]+", "", flat_probe or "")
        if dnac and flat_probe and normalize_name(dnac) == normalize_name(flat_probe):
            return dnac, True
        if dnac and visio and normalize_name(dnac) == normalize_name(visio):
            return dnac, True
        if visio and _hinge_ap_hostname(re.sub(r"[\r\n]+", "", visio)):
            return visio, True

    # Separator-only (_ vs /): catalog wins even with no other cosmetic quirks.
    if dnac and visio and normalize_name(dnac) == normalize_name(visio) and dnac != visio:
        return dnac, True

    quirks = visio_text_has_cosmetic_quirks(ap_text) or visio_text_has_cosmetic_quirks(
        visio
    )
    cleaned_visio, vis_changed = (
        cosmetic_clean_ap_hostname(visio) if visio else ("", False)
    )
    if not quirks and not vis_changed:
        if ap_text and _has_ap_token(ap_text):
            probe = visio
            if not probe:
                for ln in re.split(r"[\r\n\u2028\u2029]+", ap_text):
                    if _has_ap_token(ln) and not _is_switch_line(ln):
                        probe = display_name(
                            collapse_ap_layout_hinges(normalize_visio_label_text(ln))
                        )
                        break
            cleaned_visio, vis_changed = (
                cosmetic_clean_ap_hostname(probe) if probe else ("", False)
            )
            quirks = vis_changed
        if not quirks and not vis_changed:
            return "", False

    if dnac and visio and normalize_name(dnac) == normalize_name(visio):
        if quirks or vis_changed or dnac != visio:
            return dnac, True
        return "", False

    if cleaned_visio and (vis_changed or quirks):
        target = cleaned_visio
        if quirks and visio and normalize_name(visio) == normalize_name(cleaned_visio):
            target = cleaned_visio or visio
        return target, True

    return "", False


def _is_switch_line(line: str) -> bool:
    """True for a switch hostname line (never treat as an AP name span)."""
    s = (line or "").strip()
    if not s:
        return False
    if _SWITCH_HOSTNAME_LINE_RE.search(s) and not _AP_HOST_TOKEN_RE.search(s):
        return True
    if re.search(r"(?i)(?:ST\d+|SWS\d*)-(?:C\d{4}|S\d{4})", s):
        return True
    # Huawei-style: ST1-S5755-H48UM-1
    if re.search(r"(?i)(?:ST\d+|SWS\d*)-S\d{4}", s) and not _AP_HOST_TOKEN_RE.search(s):
        return True
    return False


def _ap_token_matches(text: str) -> list[re.Match]:
    """APn matches. AP-<digits> counts only when this text has no APn.

    A label that already contains AP11 (or any AP plus digits) keeps today's
    matches. AP-11 is recognized only as a fallback, so existing names do not
    gain a second token.
    """
    norm = normalize_visio_label_text(text or "")
    standard = list(_AP_HOST_TOKEN_RE.finditer(norm))
    if standard:
        return standard
    return list(_AP_HYPHEN_NUMBER_RE.finditer(norm))


def _raw_ap_token_match(text: str) -> re.Match | None:
    """First AP token in *text* itself, so the span indexes that string.

    Standard APn wins. AP-<digits> is used only when APn is absent.
    """
    found = _AP_HOST_TOKEN_RE.search(text or "")
    if found:
        return found
    return _AP_HYPHEN_NUMBER_RE.search(text or "")


def _has_ap_token(text: str) -> bool:
    return bool(_ap_token_matches(text))


def _is_pure_extra_line(line: str) -> bool:
    """True when a line is only IP / MAC / interface-port (not mixed with an AP name)."""
    s = (line or "").strip()
    if not s:
        return False
    if _NON_AP_PORT_LINE_RE.match(s):
        return True
    if _IP_ADDR_RE.fullmatch(s) or _MAC_ADDR_RE.fullmatch(s):
        return True
    # Strip known non-AP tokens; if nothing remains, the line was pure extras
    rest = _IP_ADDR_RE.sub(" ", s)
    rest = _MAC_ADDR_RE.sub(" ", rest)
    rest = _IFACE_TOKEN_RE.sub(" ", rest)
    generic = _port_token_pattern("")
    if generic:
        rest = generic.sub(" ", rest)
    rest = re.sub(r"[\s,;()\[\]|-]+", "", rest)
    if not rest:
        return True
    # Short port-ish line without an APxx- hostname token
    if len(s) <= 48 and generic and generic.search(s) and not re.search(r"(?i)AP\d{1,3}-", s):
        # Avoid treating AP hostnames that merely contain digits as ports
        if not re.search(r"[A-Za-z]{2,}[/_-]", s):
            return True
    return False


def replace_one_ipv4(text: str, old_ip: str, new_ip: str) -> str | None:
    """Replace ``old_ip`` only when it occurs once. Otherwise leave the text alone.

    Also accepts a glued Visio typo such as ``10.247.3617.`` when that whole
    token is the only address-like text on the shape.

    Lone-IP boxes often store digits in one FormatTxt run and a trailing
    newline in another. ``get_pure_text`` joins them as ``IP\\n``. Returning
    ``new_ip\\n`` would write the break into the main run and leave the old
    trailing run → ``IP\\n\\n`` and a visual shift. For IP-only shapes, return
    the bare address with no newline.
    """
    if not old_ip or not new_ip or old_ip == new_ip:
        return None
    live = text or ""
    # IP-only shape (optional whitespace/newlines only): bare address.
    if re.sub(r"\s+", "", live) == re.sub(r"\s+", "", old_ip):
        return new_ip
    pattern = re.compile(r"(?<!\d)" + re.escape(old_ip) + r"(?!\d)")
    hits = list(pattern.finditer(live))
    if len(hits) == 1:
        hit = hits[0]
        replaced = live[: hit.start()] + new_ip + live[hit.end() :]
        # After replace, if nothing but the new IP remains, still strip
        # whitespace/newlines so a lone-IP box does not bake in ``\\n``.
        if re.sub(r"\s+", "", replaced) == re.sub(r"\s+", "", new_ip):
            return new_ip
        return replaced
    return None


def extract_must_keep_tokens(text: str) -> list[str]:
    """IP / MAC / interface tokens that must survive an AP-name rewrite."""
    s = text or ""
    out: list[str] = []
    seen: set[str] = set()
    for rx in (_IP_ADDR_RE, _MAC_ADDR_RE, _IFACE_TOKEN_RE):
        for m in rx.finditer(s):
            tok = m.group(0).strip()
            key = tok.upper().replace(" ", "")
            if not tok or key in seen:
                continue
            seen.add(key)
            out.append(tok)
    return out


def missing_must_keep_tokens(before: str, after: str) -> list[str]:
    """Return must-keep tokens from before that are absent in after."""
    missing: list[str] = []
    after_u = (after or "").upper().replace(" ", "")
    for tok in extract_must_keep_tokens(before):
        key = tok.upper().replace(" ", "")
        if key not in after_u:
            missing.append(tok)
    return missing


def classify_ap_ip_hard_layout(text: str) -> str | None:
    """Classify hard layout of APx vs IP in stored Visio text (not soft wrap).

    Returns:
      - ``same_line_ip`` — APx and IP on the same logical line (space between)
      - ``next_line_ip`` — hard newline between APx region and IP
      - ``None`` — no APx+IP pair to classify
    """
    t = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not t.strip():
        return None
    ap_m = _AP_HOST_TOKEN_RE.search(t)
    ip_m = _IP_ADDR_RE.search(t)
    if not ap_m or not ip_m or ip_m.start() <= ap_m.start():
        return None
    between = t[ap_m.end() : ip_m.start()]
    if "\n" in between:
        return "next_line_ip"
    return "same_line_ip"


def annotate_page_layout_outliers(
    rows: list[dict],
    *,
    text_key: str = "ap_text",
    file_key: str = "visio_source_file",
    page_key: str = "visio_page",
    page_index_key: str = "page_index",
    min_peers: int = 2,
) -> list[dict]:
    """Flag rows whose APx+IP hard layout differs from the majority on that page.

    Sets on each flagged row:
      format_followup = True
      format_followup_tag = VISIO_FORMAT_FOLLOWUP
      format_layout = same_line_ip|next_line_ip
      format_page_norm = majority class on that page
      format_followup_reason = short human text
    Clears those fields when not an outlier.
    """
    groups: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for row in rows or []:
        text = row.get(text_key) or row.get("text") or ""
        # After apply: prefer actual/new label when present
        if not (text or "").strip():
            changes = row.get("visio_changes") or []
            if isinstance(changes, list):
                for ch in changes:
                    if isinstance(ch, dict) and (ch.get("actual_after") or ch.get("new")):
                        text = ch.get("actual_after") or ch.get("new") or ""
                        break
        layout = classify_ap_ip_hard_layout(str(text))
        row["_layout_probe_text"] = text
        row["_layout_class"] = layout
        if not layout:
            row["format_followup"] = False
            row["format_followup_tag"] = ""
            row["format_layout"] = ""
            row["format_page_norm"] = ""
            row["format_followup_reason"] = ""
            continue
        src = str(row.get(file_key) or row.get("source_file") or "").replace("\\", "/").lower()
        page = str(row.get(page_key) or row.get("page") or "").strip()
        if not page:
            page = str(row.get(page_index_key) or "").strip()
        groups[(src, page)].append(row)

    for _key, peers in groups.items():
        classes = [r.get("_layout_class") for r in peers if r.get("_layout_class")]
        if len(classes) < min_peers:
            for r in peers:
                r["format_followup"] = False
                r["format_followup_tag"] = ""
                r["format_layout"] = r.get("_layout_class") or ""
                r["format_page_norm"] = ""
                r["format_followup_reason"] = ""
            continue
        counts = Counter(classes)
        # Majority; ties → no flag (ambiguous page norm)
        top = counts.most_common(2)
        if len(top) >= 2 and top[0][1] == top[1][1]:
            for r in peers:
                r["format_followup"] = False
                r["format_followup_tag"] = ""
                r["format_layout"] = r.get("_layout_class") or ""
                r["format_page_norm"] = ""
                r["format_followup_reason"] = (
                    "Page has mixed APx+IP layouts (no majority) — review visually"
                )
            continue
        norm, _n = top[0]
        for r in peers:
            cls = r.get("_layout_class") or ""
            r["format_layout"] = cls
            r["format_page_norm"] = norm
            if cls and cls != norm:
                r["format_followup"] = True
                r["format_followup_tag"] = "VISIO_FORMAT_FOLLOWUP"
                r["format_followup_reason"] = (
                    f"Hard layout {cls} differs from page norm {norm} "
                    "(e.g. forced newline before IP). Data may be correct — "
                    "Visio editor should align formatting with peers on this page."
                )
            else:
                r["format_followup"] = False
                r["format_followup_tag"] = ""
                r["format_followup_reason"] = ""

    for row in rows or []:
        row.pop("_layout_probe_text", None)
        row.pop("_layout_class", None)
    return rows


def peel_embedded_extras(text: str) -> tuple[str, str]:
    """Peel IP/port extras still stuck inside an AP span (same line or trailing lines)."""
    raw = text or ""
    if not raw.strip():
        return "", ""
    text_lf = raw.replace("\r\n", "\n").replace("\r", "\n")
    lines = text_lf.split("\n")
    ap_lines: list[str] = []
    extra_lines: list[str] = []

    for ln in lines:
        if _is_pure_extra_line(ln) or (_is_switch_line(ln) and not _has_ap_token(ln)):
            extra_lines.append(ln)
            continue
        # Mixed line: hostname + IP/port
        m = _EMBEDDED_EXTRA_TAIL_RE.match(ln.strip("\n")) or _SAME_LINE_EXTRA_RE.match(
            ln.strip("\n")
        )
        if m and _has_ap_token(m.group("ap")) and (m.group("extra") or "").strip():
            ap_lines.append(m.group("ap").rstrip())
            extra_lines.append(m.group("extra").lstrip(" \t"))
            continue
        # Fallback: find first IP/iface after an APx token on the same line
        if _has_ap_token(ln) and (
            _IP_ADDR_RE.search(ln) or _IFACE_TOKEN_RE.search(ln)
        ):
            ip_m = _IP_ADDR_RE.search(ln)
            if_m = _IFACE_TOKEN_RE.search(ln)
            cut = None
            for m2 in (ip_m, if_m):
                if m2 is None:
                    continue
                # Only peel when the token is after the APx hostname region
                ap_m = _raw_ap_token_match(ln)
                if ap_m and m2.start() > ap_m.start():
                    cut = m2.start() if cut is None else min(cut, m2.start())
            if cut is not None and cut > 0:
                left = ln[:cut].rstrip(" \t,;|/")
                right = ln[cut:].lstrip(" \t,;|/")
                if left and right and _has_ap_token(left):
                    ap_lines.append(left)
                    extra_lines.append(right)
                    continue
        ap_lines.append(ln)

    ap = "\n".join(ap_lines).strip("\n")
    extra = "\n".join(extra_lines).strip("\n")
    # If peel removed everything useful, fall back
    if not (ap or "").strip() and (text_lf or "").strip():
        return text_lf, ""
    return ap, extra


def _merge_extra_blocks(*blocks: str) -> str:
    parts: list[str] = []
    seen: set[str] = set()
    for block in blocks:
        for ln in (block or "").replace("\r\n", "\n").replace("\r", "\n").split("\n"):
            s = ln.strip()
            if not s:
                continue
            key = s.upper()
            if key in seen:
                continue
            seen.add(key)
            parts.append(ln if ln.strip() == s else ln)
    return "\n".join(parts)


def _unique_ap_ids(text: str) -> list[str]:
    """Distinct APx tokens in document order (e.g. AP10, AP11)."""
    found: list[str] = []
    seen: set[str] = set()
    for m in _ap_token_matches(text or ""):
        key = m.group(0).upper()
        if key in seen:
            continue
        seen.add(key)
        found.append(key)
    return found


def _is_path_prefix_line(line: str) -> bool:
    """True for a path-only line above a hinged APx line (not switch/IP/port)."""
    s = (line or "").strip()
    if not s:
        return False
    if _is_switch_line(line) or _is_pure_extra_line(line):
        return False
    if _has_ap_token(line) or _IP_ADDR_RE.search(line):
        return False
    return bool(re.search(r"[/_]", s))


def _hostname_core_in_line(line: str) -> tuple[str, int] | None:
    """Return (hostname_core, end_index) for an AP line; end excludes same-line IP/port."""
    if line is None:
        return None
    if not (line or "").strip():
        return None
    if _is_switch_line(line) or _is_pure_extra_line(line):
        return None
    if not _has_ap_token(line):
        return None

    m = _EMBEDDED_EXTRA_TAIL_RE.match(line) or _SAME_LINE_EXTRA_RE.match(line)
    if m and (m.group("extra") or "").strip():
        ap = m.group("ap")
        core = ap.rstrip(" \t")
        return core, len(core)

    ip_m = _IP_ADDR_RE.search(line)
    ap_m = _raw_ap_token_match(line)
    if_m = _IFACE_TOKEN_RE.search(line)
    cut = None
    for m2 in (ip_m, if_m):
        if m2 is None:
            continue
        if ap_m and m2.start() > ap_m.start():
            cut = m2.start() if cut is None else min(cut, m2.start())
    if cut is not None and cut > 0:
        core = line[:cut].rstrip(" \t,;|/")
        if core and _has_ap_token(core):
            return core, len(core)

    core = line.rstrip(" \t")
    return core, len(core)


def _is_ap_name_continuation_line(line: str) -> bool:
    """Desc-only line that continues a wrapped AP hostname (not switch/IP/port/path)."""
    s = (line or "").strip()
    if not s:
        return False
    if _has_ap_token(s) or _is_switch_line(s) or _is_pure_extra_line(s):
        return False
    if extract_must_keep_tokens(s):
        return False
    if _is_path_prefix_line(s):
        return False
    return bool(re.match(r"^[A-Za-z0-9][A-Za-z0-9 _./&()'’\-]*$", s))


def _ap_hostname_line_incomplete(line: str) -> bool:
    """True when an AP line ends with -/_ so the description continues below."""
    if not (line or "").strip() or not _has_ap_token(line):
        return False
    core_info = _hostname_core_in_line(line)
    if not core_info:
        return False
    return bool(re.search(r"[-_]$", core_info[0].rstrip()))


def _flat_hostname_key(text: str) -> str:
    """Method III: compare hostnames ignoring layout newlines/spaces."""
    t = normalize_visio_label_text(text or "")
    t = collapse_ap_layout_hinges(t)
    return re.sub(r"[\s\r\n]+", "", t).upper()


def _continuation_belongs_to_ap_hostname(host_flat: str, cont_line: str) -> bool:
    """True when a desc-only line is a wrap piece or orphan suffix of the hostname."""
    cont = re.sub(r"[\s\r\n]+", "", (cont_line or "").strip())
    host = re.sub(r"[\s\r\n]+", "", host_flat or "")
    if not cont or not host:
        return False
    hu, cu = host.upper(), cont.upper()
    # Incomplete ``AP12-`` + ``Male-toilet``, or leftover ``Male-toilet`` under full name
    if hu.endswith("-") or hu.endswith("_"):
        return True
    return hu.endswith(cu)


def _expand_ap_line_index_through_continuations(lines: list[str], ap_i: int) -> int:
    """Widen AP line index through wrap/orphan desc lines (max 2)."""
    if ap_i < 0 or ap_i >= len(lines):
        return ap_i
    end_i = ap_i
    taken = 0
    for j in range(ap_i + 1, len(lines)):
        if not (lines[j] or "").strip():
            break
        if not _is_ap_name_continuation_line(lines[j]):
            break
        host_flat = "".join(lines[ap_i : end_i + 1])
        if not _continuation_belongs_to_ap_hostname(host_flat, lines[j]):
            break
        end_i = j
        taken += 1
        if taken >= 2:
            break
    return end_i


def _expand_ap_span_through_continuations(
    lines: list[str], starts: list[int], ap_i: int, end_char: int
) -> int:
    """Method II: include wrap/orphan desc lines after the APx hostname line."""
    if ap_i < 0 or ap_i >= len(lines):
        return end_char
    end_i = _expand_ap_line_index_through_continuations(lines, ap_i)
    if end_i <= ap_i:
        return end_char
    return starts[end_i] + len(lines[end_i])


def _ap_hostname_span_for_line(
    lines: list[str], starts: list[int], ap_i: int
) -> tuple[int, int] | None:
    """Char span for path (optional) + AP line + wrapped desc continuation lines."""
    if ap_i < 0 or ap_i >= len(lines):
        return None
    core_info = _hostname_core_in_line(lines[ap_i])
    if not core_info:
        return None
    host = core_info[0]
    host_at = lines[ap_i].find(host)
    if host_at < 0:
        return None
    if ap_i > 0 and _is_path_prefix_line(lines[ap_i - 1]):
        start = starts[ap_i - 1]
    else:
        start = starts[ap_i] + host_at
    end = starts[ap_i] + host_at + len(host)
    end = _expand_ap_span_through_continuations(lines, starts, ap_i, end)
    return start, end


def _locate_ap_hostname_char_span(
    text_lf: str, old_ap: str = ""
) -> tuple[int, int] | None:
    """Locate [start, end) of the AP hostname span inside LF-normalized text.

    Preserves everything outside this span (switch/port/IP/order/spacing).
    Wrapped names (``AP12-`` + ``Male-toilet``) are one span (methods II+III).
    Returns None when the box has multiple distinct APx tokens (unsafe).
    """
    text_lf = text_lf or ""
    if not text_lf.strip():
        return None
    if len(_unique_ap_ids(text_lf)) > 1:
        return None

    lines = text_lf.split("\n")
    # Line start offsets in text_lf
    starts: list[int] = []
    pos = 0
    for i, ln in enumerate(lines):
        starts.append(pos)
        pos += len(ln) + (1 if i < len(lines) - 1 else 0)

    ap_idxs = [
        i
        for i, ln in enumerate(lines)
        if _has_ap_token(ln) and not _is_switch_line(ln)
    ]
    if not ap_idxs:
        return None

    hint = re.sub(r"[\r\n]+", "", normalize_visio_label_text(old_ap or "")).strip()
    if hint:
        # Exact contiguous hint (single-line old name)
        idx = text_lf.find(hint)
        if idx >= 0:
            # Still expand if this landed on an incomplete AP line
            for ap_i in ap_idxs:
                span = _ap_hostname_span_for_line(lines, starts, ap_i)
                if span and span[0] <= idx < span[1]:
                    return span
            return idx, idx + len(hint)

        # Method III: match ignoring newlines/spaces (wrapped Visio vs flat catalog)
        flat_hint = _flat_hostname_key(hint)
        for ap_i in ap_idxs:
            span = _ap_hostname_span_for_line(lines, starts, ap_i)
            if not span:
                continue
            start, end = span
            if _flat_hostname_key(text_lf[start:end]) == flat_hint:
                return start, end
            # Path+AP without yet expanding may also match after expand already applied
            if _flat_hostname_key(lines[ap_i]) == flat_hint:
                return span

        # Broader window: path + AP + up to 2 continuations vs flat hint
        for ap_i in ap_idxs:
            lo = ap_i - 1 if ap_i > 0 and _is_path_prefix_line(lines[ap_i - 1]) else ap_i
            hi = ap_i
            while hi + 1 < len(lines) and _is_ap_name_continuation_line(lines[hi + 1]):
                hi += 1
                if hi - ap_i >= 2:
                    break
            block = "\n".join(lines[lo : hi + 1])
            if _flat_hostname_key(block) == flat_hint:
                return starts[lo], starts[hi] + len(lines[hi])

    # Fallback: first AP line + path above + wrapped desc below
    return _ap_hostname_span_for_line(lines, starts, ap_idxs[0])


def _splice_ap_name_preserving_order(
    old_text: str, old_ap: str, new_ap: str
) -> str | None:
    """Replace only the AP hostname span; keep all other text and order.

    Returns None when the edit is unsafe (multi-AP box, span not found, would
    drop must-keep tokens). Caller should keep the original label in that case.
    """
    old_raw = old_text or ""
    if not old_raw.strip():
        return None
    if not _has_ap_token(old_raw):
        return None
    if len(_unique_ap_ids(old_raw)) > 1:
        return None

    new_flat = normalize_visio_label_text(new_ap or "").replace("\r\n", "\n").replace(
        "\r", "\n"
    ).strip()
    new_flat, _ = peel_embedded_extras(new_flat)
    new_flat = re.sub(r"[\r\n]+", "", new_flat or "").strip() or (
        re.sub(r"[\r\n]+", "", new_ap or "").strip()
    )
    if not new_flat or not _has_ap_token(new_flat):
        return None

    text_lf = old_raw.replace("\r\n", "\n").replace("\r", "\n")

    loc = _locate_ap_hostname_char_span(text_lf, old_ap)
    if loc is None:
        # Retry with empty hint (line-based locate)
        loc = _locate_ap_hostname_char_span(text_lf, "")
    if loc is None:
        return None
    start, end = loc
    if start < 0 or end <= start or end > len(text_lf):
        return None
    span = text_lf[start:end]
    if not _has_ap_token(span):
        return None
    if any(_is_switch_line(ln) for ln in span.split("\n") if ln.strip()):
        return None

    formatted = format_ap_name_like_old(span, new_flat)
    formatted_lf = formatted.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    if not _has_ap_token(formatted_lf):
        return None

    body = text_lf[:start] + formatted_lf + text_lf[end:]
    if missing_must_keep_tokens(old_raw, body):
        return None
    if not _has_ap_token(body):
        return None

    return _apply_trailing_newlines(body, old_raw)


def collapse_bare_ap_hostname_lines(text: str) -> str:
    """Join ``path/`` + bare ``APx`` back onto one line. Leave other lines.

    No-op when the hostname has a description, the name is already one line,
    or the box holds more than one AP.
    """
    raw = text or ""
    if not combined_label_has_bare_ap_line_break(raw):
        return raw
    ap_part, _extras = _split_ap_label_and_extras(raw, "")
    flat = re.sub(
        r"[\r\n]+",
        "",
        collapse_ap_layout_hinges(normalize_visio_label_text(ap_part or "")),
    ).strip()
    if not flat or _ap_hostname_has_description(flat) or not _has_ap_token(flat):
        return raw
    out = _splice_ap_name_preserving_order(raw, flat, flat)
    if not out or missing_must_keep_tokens(raw, out):
        return raw
    if combined_label_has_bare_ap_line_break(out):
        return raw
    return out


def _split_ap_label_and_extras(old_text: str, old_ap: str = "") -> tuple[str, str]:
    """Split a Visio label into (AP-name portion, preserved extras such as IP/port).

    Some drawings put AP name, AP IP, and interface port in one text box. AP edits
    must only touch the name portion so IP/port lines remain.

    Never treat switch/port-only boxes (YTB uplink labels) as an AP span — that
    previously rewrote ST1-… into the new AP name and dropped APx from view.
    """
    old = old_text or ""
    if not old.strip():
        return "", ""

    text_lf = old.replace("\r\n", "\n").replace("\r", "\n")
    lines = text_lf.split("\n")

    # Interface-only label (path + switch + port, no APx): not an AP shape.
    if any(_is_switch_line(ln) for ln in lines) and not _has_ap_token(text_lf):
        return "", ""

    def _finalize(ap: str, extras: str) -> tuple[str, str]:
        ap2, extra2 = peel_embedded_extras(ap)
        merged = _merge_extra_blocks(extras, extra2)
        if not (ap2 or "").strip():
            return ap, extras
        return ap2, merged

    # 1) Line-based: keep leading AP lines; stop at first switch / IP / port line.
    cut = len(lines)
    for i, ln in enumerate(lines):
        if _is_pure_extra_line(ln) or _is_switch_line(ln):
            cut = i
            break
    if 0 < cut < len(lines):
        head = "\n".join(lines[:cut])
        # Leading block without APx is not a safe AP span (path-only above switch).
        if head.strip() and not _has_ap_token(head):
            return "", ""
        return _finalize(head, "\n".join(lines[cut:]))

    # 2) Same-line extras after the AP name (AP + IP/port in one line),
    #    or first line mixed then more lines of extras.
    for end in range(len(lines), 0, -1):
        block = "\n".join(lines[:end])
        m = _EMBEDDED_EXTRA_TAIL_RE.match(block.strip("\n")) or _SAME_LINE_EXTRA_RE.match(
            block.strip("\n")
        )
        if m and m.group("ap").strip() and m.group("extra").strip():
            ap = m.group("ap")
            extra = m.group("extra").lstrip(" \t")
            if end < len(lines):
                extra = extra + "\n" + "\n".join(lines[end:])
            return _finalize(ap, extra)

    # 3) Known old AP name is a proper prefix of the flat label — keep the suffix.
    #    Exception: inventory often stores a chopped hostname ending at APx while
    #    live text continues the same name (…/AP11-Lift_Lobby). That suffix is
    #    still AP description, not IP/port extras — do not split it off.
    ap_flat = re.sub(r"[\r\n]+", "", old_ap or "").strip()
    if ap_flat:
        flat = re.sub(r"[\r\n]+", "", text_lf)
        if flat.upper().startswith(ap_flat.upper()) and len(flat) > len(ap_flat):
            rest = flat[len(ap_flat) :]
            if re.match(r"^[-_][A-Za-z0-9]", rest):
                return _finalize(text_lf, "")
            # Suffix that is clearly IP/port → extras
            if _IP_ADDR_RE.match(rest.lstrip(" \t")) or _IFACE_TOKEN_RE.match(
                rest.lstrip(" \t")
            ):
                return _finalize(ap_flat, rest.lstrip(" \t"))
            joined = ""
            for i, ln in enumerate(lines):
                trial = joined + ln
                if not (
                    ap_flat.upper().startswith(trial.upper())
                    or trial.upper().startswith(ap_flat.upper())
                ):
                    break
                joined = trial
                if joined.upper() == ap_flat.upper():
                    # Chopped inventory hint ``…/AP12-`` must NOT peel the next
                    # wrap/orphan desc line (``Male-toilet``) into extras.
                    end_i = _expand_ap_line_index_through_continuations(lines, i)
                    return _finalize(
                        "\n".join(lines[: end_i + 1]), "\n".join(lines[end_i + 1 :])
                    )
            return _finalize(ap_flat, flat[len(ap_flat) :])

    # 4) Last resort: peel embedded extras from the whole label
    return _finalize(text_lf, "")


def is_ap_name_only_label(text: str) -> bool:
    """True when the shape text is only an AP hostname (no switch/IP/port extras).

    Allows 1–2 line path/APx hinges and wrapped desc lines (e.g. ``AP12-`` then
    ``Male-toilet``). Multi-AP boxes and combined switch+AP labels return False.
    """
    raw = text or ""
    if not raw.strip():
        return False
    if len(_unique_ap_ids(raw)) != 1:
        return False
    if extract_must_keep_tokens(raw):
        return False
    ap_part, extras = _split_ap_label_and_extras(raw, "")
    if (extras or "").strip():
        return False
    if not (ap_part or "").strip() or not _has_ap_token(ap_part):
        return False
    text_lf = normalize_visio_label_text(raw).replace("\r\n", "\n").replace("\r", "\n")
    for ln in text_lf.split("\n"):
        if not ln.strip():
            continue
        if _is_switch_line(ln) or _is_pure_extra_line(ln):
            return False
    return True


def _new_ap_label_text(old_text: str, old_ap: str, new_ap: str) -> str:
    """Build replacement label text: update AP hostname only; keep order of the rest.

    Prefer in-place splice of the hostname span so switch/port/IP lines stay where
    they were (CPA) and same-line vs next-line IP layout stays consistent (OYS).
    Multi-AP annotation boxes are refused (original text kept).

    AP-name-only boxes (no switch/IP/port): replace the whole label with the
    trusted catalog hostname + hinge layout. Avoids orphan desc lines when the
    old name was split (e.g. ``AP12-`` / ``Male-toilet`` → one ``AP12-Male-toilet``).
    """
    new_flat = normalize_visio_label_text(new_ap or "").replace("\r\n", "\n").replace(
        "\r", "\n"
    ).strip()
    # Catalog recommend must be hostname-only (never carry IP into the name).
    new_flat, _req_extra = peel_embedded_extras(new_flat)
    new_flat = re.sub(r"[\r\n]+", "", new_flat or "").strip() or (
        re.sub(r"[\r\n]+", "", new_ap or "").strip()
    )
    if not new_flat:
        return new_flat

    old_raw = old_text or ""
    old = normalize_visio_label_text(old_raw)

    # Hard safety: never invent an AP name into a switch/port box, and never
    # write a label that drops the APx token (YTB 2-line AP names).
    if not _has_ap_token(old):
        return old_raw or old
    if not _has_ap_token(new_flat):
        return old_raw or old
    # Multiple distinct APx in one box → refuse (CSC-style annotations).
    if len(_unique_ap_ids(old_raw or old)) > 1:
        return old_raw or old

    # Name-only text box → full replace with trusted catalog hostname.
    if is_ap_name_only_label(old_raw or old):
        formatted = format_ap_name_like_old(old_raw or old, new_flat)
        if not _has_ap_token(formatted or ""):
            return old_raw or old
        return _apply_trailing_newlines(formatted, old_raw or old)

    spliced = _splice_ap_name_preserving_order(old_raw or old, old_ap, new_flat)
    if spliced is not None:
        if missing_must_keep_tokens(old_raw or old, spliced):
            return old_raw or old
        if not _has_ap_token(spliced):
            return old_raw or old
        return spliced

    # Could not safely locate a single hostname span — keep original (do not
    # reorder via AP+extras rebuild).
    return old_raw or old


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


def load_final_rows(path: Path) -> dict[str, list[dict]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    by_sheet: dict[str, list[dict]] = {}
    for sheet_name in COMPARE_SHEETS:
        if sheet_name not in wb.sheetnames:
            raise SystemExit(f"Missing FINAL sheet: {sheet_name!r}")
        ws = wb[sheet_name]
        rows = ws.iter_rows(values_only=True)
        header = _header_map(next(rows))
        if DNAC_AP not in header:
            raise SystemExit(f"{sheet_name!r}: missing {DNAC_AP!r}")
        items = []
        for excel_row, row in enumerate(rows, start=2):
            dnac = display_name(_cell(row, header.get(DNAC_AP)))
            map_name = display_name(_cell(row, header.get(MAP_AP)))
            solar = display_name(_cell(row, header.get(SOLAR_AP)))
            dnac_sw = display_name(_cell(row, header.get(DNAC_SW)))
            dnac_port = clean(_cell(row, header.get(DNAC_PORT)))
            solar_sw = display_name(_cell(row, header.get(SOLAR_SW)))
            solar_port = clean(_cell(row, header.get(SOLAR_PORT)))
            map_port = clean(_cell(row, header.get(MAP_PORT)))
            if not dnac and not map_name and not solar:
                continue
            items.append(
                {
                    "final_sheet": sheet_name,
                    "final_row": excel_row,
                    "dnac_ap_name": dnac,
                    "dnac_key": normalize_name(dnac) if dnac else "",
                    "map_ap_name": map_name,
                    "solar_ap_name": solar,
                    "dnac_switch": dnac_sw or solar_sw,
                    "dnac_port": dnac_port or solar_port or map_port,
                    "dnac_switch_raw": dnac_sw,
                    "dnac_port_raw": dnac_port,
                    "solar_switch": solar_sw,
                    "solar_port": solar_port,
                    "map_port": map_port,
                }
            )
        by_sheet[sheet_name] = items
    wb.close()
    return by_sheet


# ---------------------------------------------------------------------------
# Pairing / compare
# ---------------------------------------------------------------------------

def _contest_key(dnac: str, visio_name: str, score: float) -> tuple:
    """Rank AP candidates: similarity first, then site / floor / closet-rack.

    Higher tuple wins. Path matches are small bonuses so they tip near-ties
    without overriding a clearly better string match. Approved exception:
    ST1 and SWS are the old/new names of the same site (common.SITE_ALIASES),
    so they count as a valid pair but rank below a same-name candidate.
    """
    from common import _site_key

    d = ap_path_parts(dnac)
    v = ap_path_parts(visio_name)
    d_site, v_site = d["site"], v["site"]
    site_match = 1 if d_site and v_site and d_site == v_site else 0
    if d_site and v_site and d_site != v_site and _site_key(d_site) == _site_key(v_site):
        # ST1 <-> SWS (same site, renamed): valid, but a same-name candidate
        # outranks it.
        site_match = -2
    floor_match = 1 if d["floor"] and v["floor"] and d["floor"] == v["floor"] else 0
    closet_match = (
        1 if d["closet_rack"] and v["closet_rack"] and d["closet_rack"] == v["closet_rack"] else 0
    )
    # Hierarchical bonuses: no site → no floor/closet; no floor → no closet
    if site_match <= 0 and d_site and v_site:
        floor_match = 0
        closet_match = 0
    elif floor_match <= 0 and d["floor"] and v["floor"]:
        closet_match = 0
    return (score, site_match, floor_match, closet_match)


def _assign_ap_pairs(visio_aps: list[dict], final_items: list[dict]) -> dict[int, tuple[dict, float]]:
    candidates: list[tuple[tuple, int, dict, float]] = []
    for item in final_items:
        dnac = item["dnac_ap_name"]
        if not dnac:
            continue
        for ap in visio_aps:
            score = similarity(dnac, ap["visio_ap_name"])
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
    """Best Visio near-miss for an unpaired DNAC name.

    Only considers Visio APs whose ``visio_key`` is not in ``exclude_keys``
    (typically the set already used by successful pairs). Ranking uses the same
    similarity + site/floor/closet contest key as real pairing.
    """
    exclude = exclude_keys or set()
    best = None
    best_rank: tuple | None = None
    best_score = 0.0
    for ap in visio_aps:
        if ap.get("visio_key") in exclude:
            continue
        score = similarity(name, ap["visio_ap_name"])
        if score <= 0:
            continue
        rank = _contest_key(name, ap["visio_ap_name"], score)
        if best_rank is None or rank > best_rank:
            best_rank = rank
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


def compare_all(visio_aps: list[dict], final_by_sheet: dict[str, list[dict]]) -> dict:
    final_items: list[dict] = []
    uid = 0
    for sheet in COMPARE_SHEETS:
        for item in final_by_sheet[sheet]:
            row = dict(item)
            row["_uid"] = uid
            final_items.append(row)
            uid += 1

    assigned = _assign_ap_pairs(visio_aps, final_items)
    used_visio = {ap["visio_key"] for ap, _ in assigned.values()}

    all_results: list[dict] = []
    by_sheet: dict[str, list[dict]] = {name: [] for name in COMPARE_SHEETS}
    unpaired_dnac: list[dict] = []

    for item in final_items:
        dnac = item["dnac_ap_name"]
        paired = item["_uid"] in assigned
        visio = None
        ap_score = 0.0
        if paired:
            visio, ap_score = assigned[item["_uid"]]
        elif dnac:
            # Near-miss only from Visio APs not already claimed by a pair
            visio, ap_score = _best_visio(dnac, visio_aps, exclude_keys=used_visio)

        visio_ap = visio["visio_ap_name"] if visio and paired else ""
        nearest = "" if paired else (visio["visio_ap_name"] if visio else "")
        visio_sw = visio["visio_switch"] if visio and paired else ""
        visio_port = visio["visio_port"] if visio and paired else ""

        dnac_sw = item["dnac_switch"]
        dnac_port = item["dnac_port"]
        sw_score = switch_similarity(visio_sw, dnac_sw) if paired else 0.0
        port_score = port_similarity(visio_port, dnac_port) if paired else 0.0
        sw_status = _switch_status(sw_score, visio_sw, dnac_sw) if paired else (
            "not paired" if dnac else "no DNAC"
        )
        port_status = _port_status(visio_port, dnac_port) if paired else (
            "not paired" if dnac else "no DNAC"
        )

        rec_ap = recommend_visio_ap_name(paired, visio_ap, dnac)
        rec_port = recommend_visio_port(paired, port_status, dnac_port, visio_port)
        match = _overall_match(paired, ap_score, sw_status, port_status, bool(dnac))

        if not dnac:
            reason = "FINAL row has no DNAC AP name"
            action = "Fill DNAC device name before comparing switch/port"
        elif not paired:
            if nearest:
                reason = (
                    f"AP not paired (best unpaired near-miss '{nearest}' "
                    f"{round(ap_score * 100, 2) if ap_score else 0}%; "
                    f"site/floor/closet preferred); need ≥{PAIR_MIN * 100:.0f}%"
                )
            else:
                reason = (
                    f"AP not paired (no unpaired Visio candidate left); "
                    f"need ≥{PAIR_MIN * 100:.0f}%"
                )
            action = "Leave unpaired or fix AP naming on Visio / DNAC"
        elif match == ALL_SAME:
            reason = "AP, switch and port all match after normalising"
            action = "No action"
        else:
            bits = []
            if ap_score < 1.0:
                bits.append(f"AP {round(ap_score * 100, 2)}%")
            if sw_status != "exact":
                bits.append(f"switch={sw_status}")
            if port_status != "exact":
                bits.append(f"port={port_status}")
            reason = "Paired on AP; " + ", ".join(bits) if bits else "Paired on AP with differences"
            action = "Confirm switch/port on Visio drawing vs DNAC/LLDP"
            if sw_status == "Visio missing":
                action = "Visio has no switch for this AP — re-run interface linker or check drawing"
            if port_status == "Visio missing":
                action = "Visio has no port for this AP — listed in Excel only; Visio file not edited"
            if rec_ap or (rec_port and port_status == "differ"):
                action = "Apply allowed recommend_* edits on Visio drawing"

        row = {
            "match": match,
            "final_sheet": item["final_sheet"],
            "final_row": item["final_row"],
            "dnac_ap_name": dnac,
            "visio_ap_name": visio_ap,
            "ap_similarity_pct": round(ap_score * 100, 2) if ap_score else "",
            "nearest_visio_ap_name": nearest,
            "dnac_switch": dnac_sw,
            "visio_switch": visio_sw,
            "switch_status": sw_status,
            "switch_similarity_pct": round(sw_score * 100, 2) if paired and (visio_sw or dnac_sw) else "",
            "dnac_port": dnac_port,
            "visio_port": visio_port,
            "port_status": port_status,
            "port_similarity_pct": round(port_score * 100, 2) if paired and (visio_port or dnac_port) else "",
            "recommend_visio_ap_name": rec_ap,
            "recommend_visio_port": rec_port,
            "map_ap_name": item["map_ap_name"],
            "solar_ap_name": item["solar_ap_name"],
            "reason": reason,
            "recommended_action": action,
            "visio_page": visio.get("page", "") if visio and paired else "",
            "visio_source_file": visio.get("source_file", "") if visio and paired else "",
            "visio_pair_method": visio.get("pair_method", "") if visio and paired else "",
            "ap_shape_id": visio.get("ap_shape_id", "") if visio and paired else "",
            "interface_shape_id": visio.get("interface_shape_id", "") if visio and paired else "",
            "ap_text": visio.get("ap_text", "") if visio and paired else "",
            "interface_text": visio.get("interface_text", "") if visio and paired else "",
            "page_index": visio.get("page_index", "") if visio and paired else "",
            "paired": paired,
        }
        all_results.append(row)
        by_sheet[item["final_sheet"]].append(row)
        if not paired:
            unpaired_dnac.append(row)

    unpaired_visio = [
        ap for ap in sorted(visio_aps, key=lambda r: r["visio_ap_name"].upper())
        if ap["visio_key"] not in used_visio
    ]
    return {
        "all_results": all_results,
        "by_sheet": by_sheet,
        "unpaired_visio": unpaired_visio,
        "unpaired_dnac": unpaired_dnac,
        "used_visio": used_visio,
        "visio_count": len(visio_aps),
        "visio_with_port": sum(1 for ap in visio_aps if ap.get("visio_port")),
        "visio_with_switch": sum(1 for ap in visio_aps if ap.get("visio_switch")),
    }


# ---------------------------------------------------------------------------
# Classify apply / skip
# ---------------------------------------------------------------------------

_PORT_SPEED = (
    r"GigabitEthernet|TenGigabitEthernet|TwoGigabitEthernet|MultiGigabitEthernet|"
    r"TwentyFiveGigE|FortyGigE|HundredGigE|MultiGE|GE|GI|TE|TW|FI|MU"
)
_PORT_RANGE_RE = re.compile(
    rf"(?i)(?<![A-Za-z0-9])({_PORT_SPEED})"
    rf"\s*(\d+(?:/\d+){{1,3}})\s*[-–—]\s*(\d{{1,3}})(?!\d)"
)


def visio_port_range(text: str) -> dict | None:
    """A Visio interface written as one range, such as GE1/0/44 - 46.

    Returns the drawn token and the individual ports it stands for.
    An IP span such as 10.248.21.118 - 121 is not a port range.
    """
    raw = str(text or "")
    if not raw.strip():
        return None
    match = _PORT_RANGE_RE.search(raw)
    if not match:
        return None
    speed, path, end_text = match.group(1), match.group(2), match.group(3)
    parts = path.split("/")
    try:
        start = int(parts[-1])
        end = int(end_text)
    except ValueError:
        return None
    if end <= start or (end - start) > 47:
        return None
    prefix = "/".join(parts[:-1])

    def _one(number: int) -> str:
        tail = f"{prefix}/{number}" if prefix else str(number)
        return f"{speed}{tail}"

    return {
        "shown": match.group(0).strip(),
        "ports": [_one(number) for number in range(start, end + 1)],
        "start": start,
        "end": end,
    }


def ap_names_in_label(text: str) -> list[str]:
    """Hostnames in one Visio label that contain /APn."""
    found: list[str] = []
    for token in re.split(r"[\s>;,]+", str(text or "")):
        token = token.strip()
        if not token or "/" not in token:
            continue
        if re.search(r"(?i)(?:^|/)AP\d{1,3}(?:$|[-_])", token) and token not in found:
            found.append(token)
    return found


def _ap_similarity_is_100(row: dict) -> bool:
    pct = row.get("ap_similarity_pct")
    if pct == "" or pct is None:
        return False
    try:
        return float(pct) >= 100.0
    except (TypeError, ValueError):
        return False


def _norm_port_token(port: str) -> str:
    """Normalize port text for swap detection (MU1/0/2 ≡ MultiGE1/0/2)."""
    suggested = to_visio_port_style(port) or clean(port)
    return re.sub(r"\s+", "", suggested).casefold()


def mutual_port_swap_row_ids(rows: list[dict]) -> set[int]:
    """Rows whose Visio↔catalog ports look like a crossed swap on the same page.

    Universal (no AP names): if A.visio≈B.dnac and B.visio≈A.dnac and ports
    differ, both links are ambiguous — do not auto-edit either port.
    """
    indexed: list[tuple[int, str, str, str, str]] = []
    for i, row in enumerate(rows or []):
        if not row.get("paired"):
            continue
        vp = _norm_port_token(str(row.get("visio_port") or ""))
        dp = _norm_port_token(str(row.get("dnac_port") or ""))
        if not vp or not dp or vp == dp:
            continue
        page = clean(str(row.get("visio_page") or row.get("page") or ""))
        src = clean(
            str(row.get("visio_source_file") or row.get("source_file") or "")
        )
        indexed.append((i, vp, dp, page, src))
    swapped: set[int] = set()
    for a in range(len(indexed)):
        i, vp_a, dp_a, page_a, src_a = indexed[a]
        for b in range(a + 1, len(indexed)):
            j, vp_b, dp_b, page_b, src_b = indexed[b]
            if page_a != page_b or src_a != src_b:
                continue
            if vp_a == dp_b and vp_b == dp_a and vp_a != vp_b:
                swapped.add(i)
                swapped.add(j)
    return swapped


def classify_action_rows(all_results: list[dict]) -> dict[str, list[dict]]:
    """Split rows into good / apply_candidates / skipped_by_rules.

    General rules (not match-label / sheet special-cases):

    Good — nothing to write in Visio:
      paired + AP similarity 100% + port exact (switch ignored).
      A label that writes the interface as a range (GE1/0/44 - 46) is not Good.

    Modify Visio when paired and at least one *safe* edit exists:
      AP name  — DNAC AP differs from Visio (recommend_ap present) + ap_shape_id.
                 Allowed even when Visio port is missing.
      Port     — Visio interface is present (not missing), DNAC port is valid
                 (not blank / not GigabitEthernet0), ports differ, UPDATE recommend
                 exists, and interface_shape_id is known.
                 Never invent/add a port shape when Visio has none.
                 A port range is not rewritten. A person splits it into one
                 port per AP. When that same label lists several AP names,
                 the name is not rewritten either.
      Port differ → write DNAC/LLDP port first (Code-4Nov behaviour).
      Weak geometry or mutual swap still writes, but tags
      ``link_review_tag`` = review_weak_link / review_port_swap for the report.

    Match labels (AP very likely / AP matched / …) are informational only; edit
    decisions use the data fields above so new FINAL sheets keep working.
    """
    good: list[dict] = []
    apply: list[dict] = []
    skipped: list[dict] = []
    swap_ids = mutual_port_swap_row_ids(all_results)

    for row_i, row in enumerate(all_results):
        rec_ap = row.get("recommend_visio_ap_name") or ""
        rec_port = row.get("recommend_visio_port") or ""
        paired = bool(row.get("paired"))
        port_status = row.get("port_status") or ""
        dnac_port = row.get("dnac_port") or ""

        if not paired:
            skipped.append({**row, "skip_reason": "DNAC AP and Visio AP not paired"})
            continue

        if clean(row.get("source_conflict") or ""):
            # DNAC/LLDP/NCE are up but disagree on the physical uplink — no
            # auto edit of any kind (name/port/IP). The original Visio info
            # stays until a person confirms which source is right on-site.
            skipped.append(
                {
                    **row,
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "will_edit_ip": False,
                    "link_review_tag": "",
                    "skip_reason": (
                        "sources disagree on uplink ("
                        + clean(row.get("source_conflict"))
                        + ") — Visio left untouched; needs a person on-site"
                    ),
                }
            )
            continue

        if clean(row.get("mac_conflict") or ""):
            # The wire MAC matches no controller MAC — the device on this port
            # is not the AP DNAC/NCE recorded (replacement or rogue). No auto
            # edit of any kind until a person confirms which AP this is.
            skipped.append(
                {
                    **row,
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "will_edit_ip": False,
                    "link_review_tag": "",
                    "skip_reason": (
                        clean(row.get("mac_conflict"))
                        + " — Visio left untouched; check on-site which AP this is"
                    ),
                }
            )
            continue

        label = "\n".join(
            str(row.get(key) or "")
            for key in ("ap_text", "interface_text", "text")
        )
        port_range = visio_port_range(label)
        shared_range = bool(port_range) and len(ap_names_in_label(label)) >= 2
        visio_ip = clean(row.get("visio_ip") or "")
        ip_read = clean(row.get("visio_ip_read") or "")
        trusted_ip = clean(row.get("trusted_ip") or "")
        # Paired name↔IP (exact) → may rewrite to trusted when they differ.
        # Unpaired (none/ambiguous) → do not invent or rewrite IP.
        ip_auto_ok = False
        if visio_ip_auto_ok_flag is not None and row.get("visio_ip_auto_ok") not in (
            None,
            "",
        ):
            ip_auto_ok = visio_ip_auto_ok_flag(row.get("visio_ip_auto_ok"))
        elif grade_visio_ip_for_edit is not None:
            _grade, ip_auto_ok = grade_visio_ip_for_edit(
                pair_method=clean(
                    row.get("visio_pair_method") or row.get("pair_method") or ""
                ),
                visio_ip=visio_ip,
                visio_ip_read=ip_read,
                trusted_ip=trusted_ip,
                visio_ip_from=clean(row.get("visio_ip_from") or ""),
            )
            row["visio_ip_grade"] = row.get("visio_ip_grade") or _grade
            row["visio_ip_auto_ok"] = "yes" if ip_auto_ok else "no"
        else:
            # Fallback: same as paired exact.
            ip_auto_ok = ip_read == "exact" and bool(visio_ip)
        # Exact Visio↔catalog port + unique trusted IP is enough evidence to
        # rewrite a stale/swapped Visio IP (e.g. Multi1 still shows Multi2's
        # old address), even when geometry was weak/split. Port equality to
        # DNAC corroborates ownership for IP only — never invent an IP, and
        # never unlock port writes on weak links (handled below).
        # ``10.247.3617.`` is the catalog address with a missing dot. The
        # replacement is known, so step 04 writes it on the normal path.
        glued_label = False
        if canonical_visio_ip is not None and normalize_ip is not None:
            drawn_ip = clean(row.get("visio_ip") or "")
            catalog_ip = normalize_ip(trusted_ip)
            repaired = canonical_visio_ip(drawn_ip) if drawn_ip else ""
            if (
                drawn_ip
                and catalog_ip
                and normalize_ip(drawn_ip) != catalog_ip
                and repaired == catalog_ip
                and not shared_range
            ):
                glued_label = True
                ip_auto_ok = True
                row["visio_ip_auto_ok"] = "yes"
                row["visio_ip_auto_ok_reason"] = (
                    "Visio IP label is missing a dot; replace with the catalog address"
                )
        if (
            not ip_auto_ok
            and port_status == "exact"
            and is_valid_dnac_port(dnac_port)
            and ip_read == "exact"
            and visio_ip
            and trusted_ip
            and visio_ip != trusted_ip
            and not shared_range
        ):
            ip_auto_ok = True
            row["visio_ip_auto_ok"] = "yes"
            row["visio_ip_auto_ok_reason"] = (
                "port exact + trusted IP differs "
                "(allow IP write despite weak/split geometry)"
            )
        # Replace one address only. A missing IP is not invented, and a
        # label with several APs or several leftover addresses is not edited.
        can_ip = (
            (ip_read == "exact" or glued_label)
            and bool(visio_ip)
            and bool(trusted_ip)
            and visio_ip != trusted_ip
            and not shared_range
            and ip_auto_ok
        )

        # Already aligned — no Visio write needed (switch noise ignored).
        # Exception: normalize-equal but raw separators differ (_ vs /) still
        # carries recommend_visio_ap_name → fall through to apply.
        # A port range is not "exact" even when the parsed first number matches.
        # Weak Visio links (nearest / order) must not close as Good — the port
        # may look exact only because geometry invented ownership.
        pair_method = clean(
            row.get("visio_pair_method") or row.get("pair_method") or ""
        )
        port_link_tier = clean(
            row.get("port_linkage_tier") or row.get("visio_port_linkage_tier") or ""
        )
        pair_confidence = clean(row.get("pair_confidence") or row.get("visio_pair_confidence") or "")
        detect_only = bool(
            visio_pair_detect_only(pair_method, port_link_tier, pair_confidence)
            if visio_pair_detect_only
            else False
        )
        port_link_ok = True
        if visio_link_auto_edit_ok is not None and pair_method:
            port_link_ok = bool(
                visio_link_auto_edit_ok(pair_method, port_link_tier, pair_confidence)
            )
        if detect_only:
            port_link_ok = False
        # Same interface, but the drawn token has a space or a repeated slash.
        # ``MU 1//0/6`` is rewritten to the catalog form ``MU1/0/6``.
        typo_port = ""
        if port_drawing_typo_target is not None and not port_range:
            typo_port = port_drawing_typo_target(
                clean(row.get("visio_port") or ""),
                clean(dnac_port),
            )
        if typo_port:
            row["recommend_visio_port"] = f"{REC_PORT_UPDATE_PREFIX}{typo_port}"
            rec_port = row["recommend_visio_port"]
        if (
            not port_range
            and not can_ip
            and not detect_only
            and not typo_port
            and _ap_similarity_is_100(row)
            and port_status == "exact"
            and not extract_recommended_ap(rec_ap)
            and port_link_ok
        ):
            good.append(
                {
                    **row,
                    "skip_reason": "",
                    "classify_note": "AP 100% + port exact (switch ignored for Good bucket)",
                }
            )
            continue

        # Port write when Visio already has an interface and DNAC gave a real port.
        # Modify-first (Code-4Nov): weak geometry still writes port, then tag for review.
        weak_link_staged = bool(
            pair_method and not port_link_ok and not detect_only
        )
        can_port = bool(typo_port) or (
            port_status == "differ"
            and is_valid_dnac_port(dnac_port)
            and bool(rec_port.startswith(REC_PORT_UPDATE_PREFIX))
            and not detect_only
            and (port_link_ok or weak_link_staged)
        )
        link_review_tag = ""
        if detect_only:
            link_review_tag = "review_loose_link"
        elif weak_link_staged:
            link_review_tag = "review_weak_link"
        can_ap = bool(extract_recommended_ap(rec_ap))
        # IP and port already match, and the name matches through the AP number.
        # The trailing description is a normal Visio name edit.
        stem_name = False
        if name_matches_through_ap_index is not None and canonical_visio_ip is not None and normalize_ip is not None:
            drawn_key = canonical_visio_ip(clean(row.get("visio_ip") or ""))
            catalog_key = normalize_ip(trusted_ip)
            stem_name = bool(
                port_status == "exact"
                and drawn_key
                and catalog_key
                and drawn_key == catalog_key
                and name_matches_through_ap_index(
                    clean(row.get("visio_ap_name") or ""),
                    clean(row.get("dnac_ap_name") or ""),
                )
            )
        if detect_only and not stem_name:
            can_ap = False
        if weak_link_staged and not stem_name:
            can_ap = False
        if row_i in swap_ids:
            link_review_tag = "review_port_swap"
            row["port_swap_ambiguous"] = "yes"

        skip_bits: list[str] = []
        if detect_only and not typo_port:
            skip_bits.append(
                "Detect-only Visio port (loose_harvest / readiness_3of4) — "
                "port/name not auto-written; confirm on drawing"
            )
        elif detect_only and typo_port:
            skip_bits.append(
                "Detect-only link — port text still rewritten because it is "
                "the same interface with a space or an extra slash"
            )
        if port_status == "Visio missing":
            skip_bits.append("Visio port missing — port not written (AP name may still update)")
        elif rec_port.startswith(REC_PORT_ADD_PREFIX):
            skip_bits.append("Visio port missing — Excel Add-port recommend kept; file not edited for port")
        if port_status in {"DNAC missing", "both missing"} or (
            port_status == "differ" and not is_valid_dnac_port(dnac_port)
        ):
            skip_bits.append("DNAC port blank/invalid (e.g. GigabitEthernet0) — port not written")
            can_port = False
        if link_review_tag == "review_weak_link":
            if can_port:
                skip_bits.append(
                    f"Visio port link weak ({pair_method}) — port auto-written; confirm on drawing"
                )
            else:
                skip_bits.append(
                    f"Visio port link weak ({pair_method}) — port not auto-written (accuracy gate)"
                )
        if link_review_tag == "review_port_swap":
            skip_bits.append(
                "Visio/catalog ports look swapped with another AP on the same page "
                "— port still written; tag for review"
            )
        if can_port and not row.get("interface_shape_id"):
            skip_bits.append("No interface_shape_id for port edit")
            can_port = False
        if can_ap and not row.get("ap_shape_id"):
            skip_bits.append("No ap_shape_id for AP name edit")
            can_ap = False
        if (
            trusted_ip
            and visio_ip != trusted_ip
            and not shared_range
            and not ip_auto_ok
            and (visio_ip or ip_read in {"none", "ambiguous", ""})
        ):
            skip_bits.append(
                "Visio AP name was not paired to one AP IP — IP not written"
            )
        if can_ip and not (
            row.get("visio_ip_shape_id") or row.get("ap_shape_id")
        ):
            skip_bits.append("No Visio shape id for AP IP edit")
            can_ip = False
        if not row.get("visio_source_file"):
            skip_bits.append("No Visio source_file")
            can_ap = False
            can_port = False
            can_ip = False
        if port_range:
            shown = port_range.get("shown") or "a port range"
            can_port = False
            if shared_range:
                can_ap = False
            skip_bits.append(
                f"Visio port {shown} is one range, not one port per AP — left for a person"
            )
        if not can_ap and not can_port and not can_ip and not rec_ap and not rec_port:
            skip_bits.append("No recommend_visio_ap_name / recommend_visio_port text")

        if can_ap or can_port or can_ip:
            apply.append(
                {
                    **row,
                    "will_edit_ap": can_ap,
                    "will_edit_port": can_port,
                    "will_edit_ip": can_ip,
                    "link_review_tag": link_review_tag if (can_port or weak_link_staged) else "",
                    "skip_reason": "; ".join(skip_bits),
                }
            )
        else:
            skipped.append(
                {
                    **row,
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "will_edit_ip": False,
                    "link_review_tag": link_review_tag,
                    "skip_reason": "; ".join(skip_bits) or "Not allowed to edit Visio",
                }
            )

    return {"good": good, "apply": apply, "skipped": skipped}


# ---------------------------------------------------------------------------
# CDN_TEST mapping / backup / Aspose edits
# ---------------------------------------------------------------------------

def _cdn_roots_from_sources(source_files: list[str]) -> list[Path]:
    """Guess production CDN roots from Links source_file paths."""
    roots: list[Path] = []
    for raw in source_files:
        path = Path(raw)
        parts = list(path.parts)
        for i, part in enumerate(parts):
            if part.upper() == "CDN" and i + 1 < len(parts):
                # .../CDN/CDN/... or .../CDN/site
                root = Path(*parts[: i + 1])
                if parts[i + 1].upper() == "CDN":
                    root = Path(*parts[: i + 2])
                if root not in roots:
                    roots.append(root)
                break
    preferred = [
        ROOT / "drawings",
        ROOT / "work" / "CDN",
        HERE / "CDN" / "CDN",
    ]
    ordered = [p for p in preferred if p.exists()] + [p for p in roots if p.exists() and p not in preferred]
    return ordered


def _cdn_path_rank(path: Path) -> tuple:
    """Prefer live drawings over old/outdated copies when several share a filename."""
    parts = {p.lower() for p in path.parts}
    in_old = bool(parts & {"old", "outdated", "archive", "bak", "backup", "obsolete"})
    return (1 if in_old else 0, len(path.parts), str(path).lower())


def _pick_best_cdn_path(paths: list[Path]) -> Path | None:
    files = [p for p in paths if p.is_file()]
    if not files:
        return None
    return sorted(files, key=_cdn_path_rank)[0]


def resolve_under_cdn(source_file: str, cdn_root: Path, prod_roots: list[Path]) -> Path:
    """Map a Links source_file path onto cdn_root (CDN_TEST), preserving relative path."""
    src = Path(source_file)
    # 1) Exact relative mapping from a known prod root
    for root in prod_roots:
        try:
            rel = src.relative_to(root)
            candidate = cdn_root / rel
            if candidate.is_file():
                return candidate
        except ValueError:
            continue
    # 2) Filename search under cdn_root (handles ST1\ST1 - LAN.vsdx vs flat ST1 - LAN.vsdx,
    #    and multiple hits like …\old\… by preferring the live copy)
    if cdn_root.exists() and src.name:
        picked = _pick_best_cdn_path(list(cdn_root.rglob(src.name)))
        if picked is not None:
            return picked
    # 3) Relative path guess (may not exist yet — seed can copy into it)
    for root in prod_roots:
        try:
            return cdn_root / src.relative_to(root)
        except ValueError:
            continue
    return cdn_root / src.name


def _locate_source_file(raw: str, prod_roots: list[Path]) -> Path | None:
    src = Path(raw or "")
    if src.is_file():
        return src
    name = src.name
    if not name:
        return None
    hits: list[Path] = []
    for root in prod_roots:
        if root.exists():
            hits.extend(root.rglob(name))
    return _pick_best_cdn_path(hits)


def seed_cdn_test(apply_rows: list[dict], cdn_test: Path, prod_roots: list[Path]) -> list[str]:
    """Resolve edit targets under cdn_test. Prefer existing files; copy from prod if missing."""
    notes: list[str] = []
    cdn_test.mkdir(parents=True, exist_ok=True)
    copied = 0
    reused = 0
    for row in apply_rows:
        raw = row.get("visio_source_file") or ""
        dst = resolve_under_cdn(raw, cdn_test, prod_roots)
        if not dst.is_file() and cdn_test.exists() and Path(raw).name:
            picked = _pick_best_cdn_path(list(cdn_test.rglob(Path(raw).name)))
            if picked is not None:
                dst = picked
        if dst.is_file():
            row["cdn_test_file"] = str(dst)
            reused += 1
            continue
        src = _locate_source_file(raw, prod_roots)
        if src is None:
            notes.append(f"MISSING source: {raw}")
            continue
        for root in prod_roots:
            try:
                dst = cdn_test / src.relative_to(root)
                break
            except ValueError:
                continue
        else:
            dst = resolve_under_cdn(str(src), cdn_test, prod_roots)
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        copied += 1
        notes.append(f"Copied {src} -> {dst}")
        row["cdn_test_file"] = str(dst)
    notes.append(
        f"CDN folder {cdn_test}: reused existing={reused}, copied missing={copied}"
    )
    return notes


def _apply_aspose_license(license_path: Path | None) -> None:
    from aspose.diagram import License

    path = license_path
    if path is None:
        env = os.environ.get("ASPOSE_DIAGRAM_LICENSE", "").strip()
        path = Path(env) if env else None
    if path is None and DEFAULT_LICENSE.is_file():
        path = DEFAULT_LICENSE
    if path is None or not path.is_file():
        raise SystemExit(
            "Aspose license required to edit .vsdx.\n"
            f"Place license at {DEFAULT_LICENSE} or pass --license / set ASPOSE_DIAGRAM_LICENSE."
        )
    lic = License()
    lic.set_license(str(path))
    print(f"Aspose license applied: {path}")


def _shape_id(shape) -> int | None:
    try:
        return int(shape.id)
    except Exception:
        try:
            return int(getattr(shape, "ID", None))
        except Exception:
            return None


def _iter_shapes(root):
    """Yield shape and all nested shapes (groups)."""
    stack = [root]
    while stack:
        shape = stack.pop()
        yield shape
        try:
            children = list(shape.shapes)
        except Exception:
            children = []
        stack.extend(children)


def _find_shape(page, shape_id: int):
    target = int(shape_id)
    for shape in page.shapes:
        for node in _iter_shapes(shape):
            if _shape_id(node) == target:
                return node
    return None


def _pure_text(shape) -> str:
    try:
        text = shape.get_pure_text() or ""
    except Exception:
        try:
            text = shape.get_display_text() or ""
        except Exception:
            text = ""
    return str(text).replace("\x00", "")


def _norm_cmp(text: str) -> str:
    """Normalize for compare: uppercase, unify newlines/spaces, keep / and -."""
    t = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    t = t.upper()
    t = re.sub(r"[ \t]+", "", t)
    return t


def _labels_same_for_write(a: str, b: str) -> bool:
    """True when two labels are the same Visio text (CRLF vs LF only).

    Used to skip Aspose rewrites that would not change the drawing.
    """
    def _n(s: str) -> str:
        return (s or "").replace("\r\n", "\n").replace("\r", "\n")

    return _n(a) == _n(b)


def _text_has(haystack: str, needle: str) -> bool:
    if not needle:
        return False
    return _norm_cmp(needle) in _norm_cmp(haystack)


_PORT_TYPE_RE = (
    r"(?:MultiGE|TwoGigabitEthernet|FiveGigabitEthernet|TenGigabitEthernet|"
    r"GigabitEthernet|TwentyFiveGigE|TwentyFiveGigabitEthernet|"
    r"TW|TWE|TE|FI|MU|GE|Gi|GI|Te|Fi|FA|XGE)"
)


def _port_numbers_flexible(numbers: str) -> str:
    """Turn '2/0/48' into a regex that allows spaces around / or - (Visio: TE2/0/ 48)."""
    parts = [p for p in re.split(r"[/\-]+", (numbers or "").strip()) if p]
    if not parts:
        return r"\d+(?:\s*[/\-]+\s*\d+){1,3}"
    return r"\s*[/\-]+\s*".join(re.escape(p) for p in parts)


def _port_token_pattern(port: str) -> re.Pattern | None:
    """Match a full port token, including Visio spaces like TE2/0/ 48 or GE2/0/36/ 36 junk."""
    kind, numbers = parse_port(port)
    aliases = {
        "GE": r"(?:GigabitEthernet|GE|Gi|GI)",
        "TE": r"(?:TenGigabitEthernet|TE|Ten|TEN)",
        "TW": r"(?:TwoGigabitEthernet|TW|TWOGE)",
        "FI": r"(?:FiveGigabitEthernet|FiveGigE|FiveGE|FI|Fi)",
        "MU": r"(?:MultiGE|MU)",
        "TWE": r"(?:TwentyFiveGigE|TwentyFiveGigabitEthernet|TWE|Twe)",
        "FA": r"(?:FastEthernet|FA|Fa)",
        "XGE": r"(?:XGigabitEthernet|XGE)",
    }
    if not kind or not numbers:
        # Full token + optional corrupted trailing "/ 36" tail from older buggy edits
        return re.compile(
            rf"(?i)\b{_PORT_TYPE_RE}\s*{_port_numbers_flexible('')}"
            rf"(?:\s*/\s*\d+)?"
        )
    type_re = aliases.get(kind, re.escape(kind))
    num = _port_numbers_flexible(numbers)
    # Allow a single corrupted duplicate tail: GE2/0/36/ 36
    return re.compile(rf"(?i)\b{type_re}\s*{num}(?:\s*/\s*{re.escape(numbers.split('/')[-1])})?")


def _new_interface_text(old_text: str, old_port: str, new_port: str) -> str:
    """Build new interface label text, preserving switch/bracket layout when possible."""
    text = (old_text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not text:
        return new_port
    new_port = to_visio_port_style(new_port) or new_port
    # Exact / spaced old port literals
    variants = []
    if old_port:
        variants.append(old_port)
        variants.append(old_port.replace(" ", ""))
        variants.append(re.sub(r"\s*/\s*", "/", old_port))
        variants.append(re.sub(r"(?i)([A-Za-z]+)\s+(\d)", r"\1\2", old_port))
    # Re-run: drawing already has the new port and the old token is gone.
    # Do not append a second copy of the port.
    if new_port and _text_has(text, new_port):
        old_present = any(variant and variant in text for variant in variants)
        if not old_present and old_port:
            pat = _port_token_pattern(old_port)
            old_present = bool(pat and pat.search(text))
        if not old_present:
            return text
    for variant in variants:
        if variant and variant in text:
            return text.replace(variant, new_port, 1)
    # Space-tolerant full-token replace (fixes TE2/0/ 48 → partial TE2/0 chop)
    for candidate in (old_port, new_port, ""):
        pat = _port_token_pattern(candidate)
        if pat and pat.search(text):
            return pat.sub(new_port, text, count=1)
    return text.rstrip() + "\n" + new_port


def _get_txt_node_text(node) -> str:
    for attr in ("value", "text"):
        if hasattr(node, attr):
            try:
                val = getattr(node, attr)
                if isinstance(val, str):
                    return val
            except Exception:
                pass
    return ""


def _is_format_marker(val: str) -> bool:
    v = (val or "").lstrip().lower()
    return (
        v.startswith("<cp ")
        or v.startswith("<pp ")
        or v.startswith("<tp ")
        or v.startswith("<np")
        or v.startswith("<fld ")
    )


def _parse_marker_ix(val: str) -> int:
    m = re.search(r"IX\s*=\s*['\"]?(\d+)", val or "", flags=re.I)
    return int(m.group(1)) if m else 0


def _is_break_only(val: str) -> bool:
    """A run that is only a line break or spaces does not carry the label's size."""
    return not re.sub(r"[\s\u00a0\u2028\u2029]+", "", val or "")


def _markers_before_text(node_values: list[str]) -> list[tuple[str, int]]:
    """Cp/Pp/Tp indexes that style the first words in a Visio text box.

    A run that is only a line break is skipped, so a 12 pt break does not
    become the size of the rewritten label. Later runs keep their own indexes.
    """
    markers: list[tuple[str, int]] = []
    for val in node_values:
        low = (val or "").lstrip().lower()
        if low.startswith("<cp"):
            markers.append(("cp", _parse_marker_ix(val)))
            continue
        if low.startswith("<pp"):
            markers.append(("pp", _parse_marker_ix(val)))
            continue
        if low.startswith("<tp"):
            markers.append(("tp", _parse_marker_ix(val)))
            continue
        if _is_format_marker(val):
            continue
        if _is_break_only(val):
            continue
        break
    return markers


def _word_cp_index(markers: list[tuple[str, int]]) -> int:
    """Character row that styles the words. A later break row is not used."""
    ix = 0
    for kind, number in markers or []:
        if kind == "cp":
            ix = int(number)
    return ix


def _snap_get(snap, name: str):
    if isinstance(snap, dict):
        return snap.get(name)
    if not hasattr(snap, name):
        return None
    try:
        raw = getattr(snap, name)
        return getattr(raw, "value", raw)
    except Exception:
        return None


def _snap_set(snap, name: str, value) -> None:
    if isinstance(snap, dict):
        snap[name] = value
        return
    _copy_char_prop(snap, name, value)


def _font_named(value) -> bool:
    if value is None:
        return False
    text = str(value).strip()
    return bool(text) and text.casefold() not in {"themed", "none"}


def _inherit_word_font(snaps: list, word_ix: int) -> None:
    """Give the word row a font name from the same shape when that row has none.

    Size and style stay on the word row. A 12 pt line-break row can supply
    Arial without supplying its size.
    """
    if not snaps or word_ix < 0 or word_ix >= len(snaps):
        return
    word = snaps[word_ix]
    if _font_named(_snap_get(word, "font_name")):
        return
    donor = next(
        (
            snap
            for i, snap in enumerate(snaps)
            if i != word_ix and _font_named(_snap_get(snap, "font_name"))
        ),
        None,
    )
    if donor is None:
        return
    for name in (
        "font",
        "font_name",
        "asian_font",
        "asian_font_name",
        "complex_script_font",
        "complex_script_font_name",
    ):
        value = _snap_get(donor, name)
        if value is None or value == "":
            continue
        _snap_set(word, name, value)


def _size_number(value) -> float | None:
    if value is None or value == "":
        return None
    try:
        return round(float(value), 8)
    except (TypeError, ValueError):
        return None


def _word_cp_from_nodes(node_values: list[str]) -> int:
    """Character row that holds the first real words, not a break-only run."""
    current_cp = 0
    word_cp = 0
    for val in node_values:
        low = (val or "").lstrip().lower()
        if low.startswith("<cp"):
            current_cp = _parse_marker_ix(val)
            continue
        if _is_format_marker(val):
            continue
        if _is_break_only(val):
            continue
        return current_cp
    return word_cp


def _word_cp_for_shape(shape) -> int:
    try:
        nodes = [_get_txt_node_text(node) for node in list(shape.text.value)]
    except Exception:
        return 0
    return _word_cp_from_nodes(nodes)


def _unify_name_only_to_word_size(snaps: list, word_ix: int) -> None:
    """AP-name-only box: when sizes differ, use the old word-row size for every row.

    A trailing 12 pt line-break row must not paint the rewritten hostname.
    Combined switch/IP boxes must not call this.
    """
    if not snaps or word_ix < 0 or word_ix >= len(snaps):
        return
    raw_size = _snap_get(snaps[word_ix], "size")
    word_size = _size_number(raw_size)
    if word_size is None:
        return
    sizes = {
        size
        for snap in snaps
        if (size := _size_number(_snap_get(snap, "size"))) is not None
    }
    if len(sizes) < 2:
        return
    for snap in snaps:
        _snap_set(snap, "size", raw_size)


def _leading_text_markers(shape) -> list[tuple[str, int]]:
    try:
        nodes = list(shape.text.value)
    except Exception:
        return []
    return _markers_before_text([_get_txt_node_text(node) for node in nodes])


def _char_count(shape) -> int:
    try:
        return len(list(shape.chars))
    except Exception:
        try:
            return int(shape.chars.count)
        except Exception:
            return 0


def _snapshot_char_formats(shape) -> list:
    """Clone Char formatting so font size/style can be restored after rewrite."""
    snaps: list = []
    try:
        for ch in list(shape.chars):
            try:
                snaps.append(ch.clone())
                continue
            except Exception:
                pass
            props = {}
            for name in (
                "size", "font", "font_name", "color", "style", "font_scale",
                "lang_id", "locale", "case", "pos", "strikethru", "dbl_underline",
                "asian_font", "asian_font_name", "complex_script_font",
                "complex_script_font_name", "complex_script_size",
                "letterspace", "highlight", "color_trans",
            ):
                if not hasattr(ch, name):
                    continue
                try:
                    raw = getattr(ch, name)
                    props[name] = getattr(raw, "value", raw)
                except Exception:
                    pass
            if props:
                snaps.append(props)
    except Exception:
        pass
    return snaps


def _copy_char_prop(dst, name: str, value) -> None:
    if value is None or not hasattr(dst, name):
        return
    try:
        cell = getattr(dst, name)
        if hasattr(cell, "value"):
            cell.value = value
        else:
            setattr(dst, name, value)
    except Exception:
        try:
            setattr(dst, name, value)
        except Exception:
            pass


def _reapply_char_snaps(shape, snaps: list) -> None:
    """Copy snapped size/style/font/colour onto the live Char collection (in place)."""
    if not snaps:
        return
    try:
        chars = list(shape.chars)
    except Exception:
        return
    for i, ch in enumerate(chars):
        if i >= len(snaps):
            break
        src = snaps[i]
        if isinstance(src, dict):
            for name, value in src.items():
                _copy_char_prop(ch, name, value)
            continue
        for name in (
            "size", "font", "font_name", "color", "style", "font_scale",
            "lang_id", "locale", "case", "pos", "strikethru", "dbl_underline",
            "asian_font", "asian_font_name", "complex_script_font",
            "complex_script_font_name", "complex_script_size",
            "letterspace", "highlight", "color_trans",
        ):
            if not hasattr(src, name):
                continue
            try:
                raw = getattr(src, name)
                _copy_char_prop(ch, name, getattr(raw, "value", raw))
            except Exception:
                pass


def _restore_char_formats(shape, snaps: list) -> None:
    """Re-apply snapped Char formatting after a text rewrite."""
    if not snaps:
        return
    if _char_count(shape) > 0:
        _reapply_char_snaps(shape, snaps)
        return
    from aspose.diagram import Char

    try:
        shape.chars.clear()
    except Exception:
        pass
    for snap in snaps:
        try:
            if not isinstance(snap, dict):
                shape.chars.add(snap)
                continue
        except Exception:
            pass
        try:
            ch = Char()
            if isinstance(snap, dict):
                for name, value in snap.items():
                    _copy_char_prop(ch, name, value)
            shape.chars.add(ch)
        except Exception:
            continue


def _write_text_with_original_style(
    shape,
    text: str,
    markers: list[tuple[str, int]] | None = None,
    snaps: list | None = None,
    *,
    name_only: bool = False,
) -> None:
    """Replace the words and keep the character row that drew those words.

    The whole new label, including a new line break, stays in that one run.
    When the word row has no font name, the font is taken from another row
    on the same shape. Size and style stay on the word row.

    For an AP-name-only box that has two point sizes, every character row is
    set to the size of the old words. Combined switch/IP boxes leave sizes
    alone.
    """
    from aspose.diagram import Cp, Pp, Tp, Txt

    if markers is None:
        markers = _leading_text_markers(shape)
    if snaps is None:
        snaps = _snapshot_char_formats(shape)
    if not markers and snaps:
        markers = [("cp", 0)]
    word_ix = _word_cp_for_shape(shape)
    if word_ix < 0 or word_ix >= len(snaps or []):
        word_ix = _word_cp_index(markers)
    _inherit_word_font(snaps, word_ix)
    if name_only:
        _unify_name_only_to_word_size(snaps, word_ix)
        markers = [("cp", word_ix)] + [
            (kind, ix) for kind, ix in markers if kind in {"pp", "tp"}
        ]
        if not any(kind == "cp" for kind, _ix in markers):
            markers = [("cp", word_ix)]
    try:
        shape.text.value.clear()
    except Exception:
        pass
    for kind, ix in markers:
        try:
            if kind == "cp":
                shape.text.value.add(Cp(int(ix)))
            elif kind == "pp":
                shape.text.value.add(Pp(int(ix)))
            else:
                shape.text.value.add(Tp(int(ix)))
        except Exception:
            pass
    shape.text.value.add(Txt(text))
    if _char_count(shape) == 0:
        _restore_char_formats(shape, snaps)
    else:
        _reapply_char_snaps(shape, snaps)
    try:
        shape.refresh_data()
    except Exception:
        pass


def _decode_formattxt_run(val: str) -> str:
    """FormatTxt.value is often XML-escaped (&amp;); Txt() will escape again on write."""
    if not val or _is_format_marker(val):
        return val
    if "&" not in val:
        return val
    import html

    return html.unescape(val)


def _rebuild_format_txt_keep_chars(shape, transform_text) -> bool:
    """Rebuild FormatTxtCollection with Cp/Pp/Txt, leaving Char size/style intact.

    FormatTxt.value is read-only in Aspose Python, so in-place string edits fail.
    Clearing the text collection and re-adding Cp/Pp/Txt keeps the Char section
    (font size / bold / colour) when we do not call chars.clear().
    """
    from aspose.diagram import Txt, Cp, Pp, Tp

    try:
        old_nodes = list(shape.text.value)
    except Exception:
        return False
    if not old_nodes:
        return False

    plan: list[tuple[str, object]] = []
    changed = False
    for node in old_nodes:
        val = _get_txt_node_text(node)
        low = val.lstrip().lower()
        if low.startswith("<cp"):
            plan.append(("cp", _parse_marker_ix(val)))
            continue
        if low.startswith("<pp"):
            plan.append(("pp", _parse_marker_ix(val)))
            continue
        if low.startswith("<tp"):
            plan.append(("tp", _parse_marker_ix(val)))
            continue
        if _is_format_marker(val):
            # Keep unknown markers as literal text via Txt so structure is not lost badly
            plan.append(("txt", val))
            continue
        decoded = _decode_formattxt_run(val)
        new_val = transform_text(decoded)
        if new_val is None:
            new_val = decoded
        if new_val != decoded:
            changed = True
        plan.append(("txt", new_val))

    if not changed:
        return False

    snaps = _snapshot_char_formats(shape)
    try:
        shape.text.value.clear()
    except Exception:
        return False

    for kind, payload in plan:
        try:
            if kind == "cp":
                shape.text.value.add(Cp(int(payload)))
            elif kind == "pp":
                try:
                    shape.text.value.add(Pp(int(payload)))
                except Exception:
                    pass
            elif kind == "tp":
                try:
                    shape.text.value.add(Tp(int(payload)))
                except Exception:
                    pass
            else:
                shape.text.value.add(Txt(str(payload)))
        except Exception:
            continue

    if _char_count(shape) == 0:
        _restore_char_formats(shape, snaps)
    else:
        _reapply_char_snaps(shape, snaps)
    try:
        shape.refresh_data()
    except Exception:
        pass
    return True


def _mutate_port_in_txt_runs(shape, old_port: str, new_port: str) -> bool:
    """Replace port token inside text runs; rebuild FormatTxt; keep Char styles/size."""
    if not old_port or not new_port:
        return False
    pat = _port_token_pattern(old_port)
    replaced = {"n": 0}

    def transform(val: str):
        if not val or _is_format_marker(val):
            return val
        updated = val
        if old_port in updated:
            updated = updated.replace(old_port, new_port, 1)
        elif pat and pat.search(updated):
            updated = pat.sub(new_port, updated, count=1)
        else:
            return val
        if updated != val:
            replaced["n"] += 1
        return updated

    if not _rebuild_format_txt_keep_chars(shape, transform):
        return False
    return replaced["n"] > 0 and _text_has(_pure_text(shape), new_port)


def _mutate_full_text_in_txt_runs(shape, old_text: str, new_text: str) -> bool:
    """Replace label text while preserving Char formatting / run structure when possible."""
    if not old_text or not new_text:
        return False
    old_collapsed = re.sub(r"[\r\n]+", "", old_text)
    old_variants = [
        old_text,
        old_text.replace("\r\n", "\n"),
        old_text.replace("\n", "\r\n"),
        old_text.strip(),
        old_text.replace("\r\n", "\n").strip(),
        old_collapsed,
        old_collapsed.strip(),
    ]
    # Prefer Visio-style CRLF if the shape already uses it
    prefer_crlf = "\r\n" in (old_text or "")
    new_crlf = new_text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    new_lf = new_text.replace("\r\n", "\n").replace("\r", "\n")
    new_targets = [new_crlf if prefer_crlf else new_lf, new_lf, new_crlf]

    # 1) Per-run substring replace via rebuild
    for old in old_variants:
        if not old:
            continue
        for new in new_targets:
            hit = {"n": 0}

            def transform(val, _old=old, _new=new):
                if not val or _is_format_marker(val):
                    return val
                if _old in val:
                    hit["n"] += 1
                    return val.replace(_old, _new, 1)
                return val

            if _rebuild_format_txt_keep_chars(shape, transform) and hit["n"]:
                if _norm_cmp(_pure_text(shape)).strip() == _norm_cmp(new).strip() or _text_has(
                    _pure_text(shape), new
                ):
                    return True

    # 2) Whole-text write still under the original cp/pp/tp (size and style).
    try:
        target = new_crlf if prefer_crlf else new_lf
        name_only = is_ap_name_only_label(old_text)
        _write_text_with_original_style(shape, target, name_only=name_only)
        if _norm_cmp(_pure_text(shape)).strip() == _norm_cmp(target).strip():
            return True
    except Exception:
        pass
    return False


def _force_set_whole_text(shape, new_text: str) -> None:
    """Rewrite text under the original cp/pp/tp so size and style stay."""
    # Never blank a shape — empty writes are how AP names disappeared on YTB.
    if not (new_text or "").strip():
        raise RuntimeError("refusing to set empty shape text")

    prefer_crlf = True
    name_only = False
    try:
        existing = _pure_text(shape)
        prefer_crlf = "\r\n" in existing
        name_only = is_ap_name_only_label(existing)
    except Exception:
        pass
    text_lf = (new_text or "").replace("\r\n", "\n").replace("\r", "\n")
    text = text_lf.replace("\n", "\r\n") if prefer_crlf else text_lf
    markers = _leading_text_markers(shape)
    snaps = _snapshot_char_formats(shape)

    try:
        _write_text_with_original_style(
            shape, text, markers=markers, snaps=snaps, name_only=name_only
        )
        if _norm_cmp(_pure_text(shape)).strip() == _norm_cmp(text).strip():
            return
    except Exception:
        pass

    # Same markers again if the first write did not stick. Do not switch the
    # next line onto Cp(1)/Cp(2): those rows are often a different style.
    _write_text_with_original_style(
        shape, text, markers=markers, snaps=snaps, name_only=name_only
    )


def _replace_text_variants(shape, old_text: str, new_text: str) -> bool:
    """Try replace_text with several newline/spacing variants (keeps Char styles)."""
    if not old_text:
        return False
    saved = _leading_text_markers(shape)
    snaps = _snapshot_char_formats(shape) if saved else None
    name_only = is_ap_name_only_label(old_text)
    variants = {
        old_text,
        old_text.replace("\r\n", "\n"),
        old_text.replace("\n", "\r\n"),
        old_text.replace("\r\n", "\n").replace("\r", "\n"),
        old_text.strip(),
        old_text.replace("\r\n", "\n").strip(),
    }
    targets = {
        new_text,
        new_text.replace("\n", "\r\n"),
        new_text.replace("\r\n", "\n"),
    }
    for old in variants:
        if not old:
            continue
        for new in targets:
            try:
                shape.replace_text(old, new)
                if saved and not _leading_text_markers(shape):
                    _write_text_with_original_style(
                        shape,
                        _pure_text(shape),
                        markers=saved,
                        snaps=snaps,
                        name_only=name_only,
                    )
                if _text_has(_pure_text(shape), new) or _norm_cmp(_pure_text(shape)) == _norm_cmp(new):
                    return True
            except Exception:
                continue
    return False


def _lone_ipv4_text(text: str) -> str:
    """The text when it is one address and nothing else."""
    found = []
    for match in re.finditer(r"(?<!\d)(?:\d{1,3}\.){3}\d{1,3}(?!\d)", text or ""):
        parts = match.group(0).split(".")
        if all(part.isdigit() and 0 <= int(part) <= 255 for part in parts):
            if match.group(0) not in found:
                found.append(match.group(0))
    if len(found) != 1:
        return ""
    rest = re.sub(r"(?<!\d)(?:\d{1,3}\.){3}\d{1,3}(?!\d)", " ", text or "")
    if re.sub(r"[\s,;.:]+", "", rest):
        return ""
    return found[0]


def _text_matches_expected(actual: str, expected: str, mode: str, old_port: str = "", new_port: str = "") -> bool:
    """Verify shape text after edit."""
    if mode == "ip":
        # A dotted box often keeps the address on its own shape, with no AP name.
        expected_ip = _lone_ipv4_text(expected or "")
        actual_ip = _lone_ipv4_text(actual or "")
        if expected_ip and actual_ip:
            return expected_ip == actual_ip
        if not _has_ap_token(actual or ""):
            return False
        return bool(expected) and _norm_cmp(actual).strip() == _norm_cmp(expected).strip()
    if mode == "ap":
        actual_n = normalize_visio_label_text(actual or "")
        expected_n = normalize_visio_label_text(expected or "")
        # Must still contain an APx token — catches silent wipes of the hostname line.
        if not _has_ap_token(actual_n or actual or ""):
            return False
        # Must-keep tokens (IP/MAC/iface) present in expected must remain in actual.
        if missing_must_keep_tokens(expected or expected_n, actual or actual_n):
            return False
        if normalize_name(actual_n) == normalize_name(expected_n):
            return True
        if _norm_cmp(actual_n).strip() == _norm_cmp(expected_n).strip():
            return True
        # Combined AP+IP/port box: require new AP present and preserved extras still there
        exp_ap, exp_extras = _split_ap_label_and_extras(expected_n, "")
        act_ap, _act_extras = _split_ap_label_and_extras(actual_n, "")
        ap_ok = bool(exp_ap) and (
            normalize_name(act_ap) == normalize_name(exp_ap)
            or normalize_name(actual_n) == normalize_name(exp_ap)
            or _text_has(actual_n, re.sub(r"[\r\n]+", "", exp_ap))
        )
        if not ap_ok and expected_n:
            # expected may still be bare AP name while actual kept extras
            ap_ok = normalize_name(act_ap) == normalize_name(expected_n) or _text_has(
                actual_n, re.sub(r"[\r\n]+", "", expected_n)
            )
        if not ap_ok:
            return False
        if (exp_extras or "").strip():
            # Every non-empty extra line from expected should remain in actual
            for ln in _ap_content_lines(exp_extras):
                if not _text_has(actual_n, ln.strip()):
                    return False
        return True
    # port / full interface text
    if new_port and not _text_has(actual, new_port):
        return False
    if old_port and new_port and _norm_cmp(old_port) != _norm_cmp(new_port):
        # old port must not remain (unless identical)
        if _text_has(actual, old_port) and not _text_has(actual, new_port):
            return False
        # If both somehow present, still require new port present (already checked)
    if expected and _norm_cmp(actual).strip() == _norm_cmp(expected).strip():
        return True
    return bool(new_port and _text_has(actual, new_port))


def _find_editable_text_shape(page, shape_id: int, must_contain: str = ""):
    """Find shape by id; if group/empty, pick descendant that holds the text."""
    root = _find_shape(page, shape_id)
    if root is None:
        return None
    candidates = list(_iter_shapes(root))
    if must_contain:
        for shape in candidates:
            if _text_has(_pure_text(shape), must_contain):
                return shape
    # Prefer a shape that already has text
    for shape in candidates:
        if _pure_text(shape).strip():
            return shape
    return root


def _nearby_icon_for_zorder(page, label_shape, max_dist: float = 1.35):
    """Small near-empty shape next to a label — usually the AP icon."""
    if label_shape is None or page is None:
        return None
    try:
        tx = float(label_shape.x_form.pin_x.value)
        ty = float(label_shape.x_form.pin_y.value)
    except Exception:
        return None
    best = None
    best_d = max_dist
    label_id = None
    try:
        label_id = int(label_shape.id)
    except Exception:
        pass
    for shape in getattr(page, "shapes", []) or []:
        if shape is label_shape:
            continue
        try:
            if label_id is not None and int(shape.id) == label_id:
                continue
        except Exception:
            pass
        text = (_pure_text(shape) or "").strip()
        # Skip other text labels (AP names, ports, IPs)
        if text and len(text) > 8:
            continue
        if text and _has_ap_token(text):
            continue
        try:
            w = float(shape.x_form.width.value)
            h = float(shape.x_form.height.value)
            sx = float(shape.x_form.pin_x.value)
            sy = float(shape.x_form.pin_y.value)
        except Exception:
            continue
        if w > 2.5 or h > 2.5:
            continue
        dist = ((sx - tx) ** 2 + (sy - ty) ** 2) ** 0.5
        if dist < best_d:
            best_d = dist
            best = shape
    return best


def _bring_label_shapes_to_front(page, shape_ids) -> list[int]:
    """Keep AP name / port / IP text above AP icons after an edit.

    Pushes a nearby icon (if found) to the back, then brings each edited
    text shape to the front. Returns shape ids that were raised.
    """
    if page is None:
        return []
    raised: list[int] = []
    seen: set[int] = set()
    shapes = []
    for raw in shape_ids or []:
        try:
            sid = int(raw)
        except (TypeError, ValueError):
            continue
        if not sid or sid in seen:
            continue
        seen.add(sid)
        shape = _find_editable_text_shape(page, sid, must_contain="")
        if shape is None:
            shape = _find_shape(page, sid)
        if shape is not None:
            shapes.append((sid, shape))

    for _sid, shape in shapes:
        icon = _nearby_icon_for_zorder(page, shape)
        if icon is None:
            continue
        try:
            icon.send_to_back()
        except Exception:
            try:
                page.send_to_back(icon)
            except Exception:
                pass

    for sid, shape in shapes:
        ok = False
        try:
            shape.bring_to_front()
            ok = True
        except Exception:
            try:
                page.bring_to_front(shape)
                ok = True
            except Exception:
                ok = False
        if ok:
            raised.append(sid)
    return raised


def _apply_text_change(
    page,
    shape_id: int,
    *,
    mode: str,
    new_text: str,
    old_text: str = "",
    old_port: str = "",
    new_port: str = "",
) -> tuple[str, str, int]:
    """Apply text change while preserving font size/style when possible."""
    # For AP lookup prefer a single-line needle (excel names); live text may be 2-line.
    if old_port:
        needle = old_port
    elif old_text:
        needle = re.sub(r"[\r\n]+", "", old_text).strip()
    else:
        needle = ""
    shape = _find_editable_text_shape(page, int(shape_id), must_contain=needle)
    if shape is None:
        # Retry without needle (shape id only)
        shape = _find_editable_text_shape(page, int(shape_id), must_contain="")
    if shape is None:
        raise RuntimeError(f"Shape id {shape_id} not found")
    used_id = _shape_id(shape) if _shape_id(shape) is not None else int(shape_id)
    before_raw = _pure_text(shape)
    before = before_raw
    if mode == "port" and _labels_same_for_write(before_raw, new_text):
        return before_raw, before_raw, used_id

    # AP names: update only the AP-name portion; keep IP / port / other lines in the
    # same text box. Also preserve hard 2-line AP hostname layout.
    requested_ap = new_text
    if mode == "ap":
        before = normalize_visio_label_text(before_raw)
        # YTB / CDN drawings: AP hostname and switch/port are often separate shapes.
        # Never rewrite a switch/port box that has no APx token (that wiped AP names).
        if not _has_ap_token(before or before_raw or ""):
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: live text has no APx token "
                f"(likely switch/port label, text={before_raw!r})"
            )
        # If caller passed a full combined label, keep only its AP-name portion
        req_ap_only, req_extras = _split_ap_label_and_extras(requested_ap or "", "")
        if (req_extras or "").strip() and (req_ap_only or "").strip():
            requested_ap = req_ap_only.strip()
        requested_ap = normalize_visio_label_text(requested_ap or "").strip() or (
            requested_ap or ""
        ).strip()
        if not _has_ap_token(requested_ap or ""):
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: new AP text has no APx token "
                f"(new={requested_ap!r})"
            )
        old_ap_hint = re.sub(
            r"[\r\n]+", "", normalize_visio_label_text(old_text or "")
        ).strip()
        live_src = before or normalize_visio_label_text(old_text or "") or before_raw
        new_text = _new_ap_label_text(live_src, old_ap_hint, requested_ap)
        if not _has_ap_token(new_text or ""):
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: rebuild dropped APx "
                f"(before={before_raw!r} rebuilt={new_text!r})"
            )
        lost = missing_must_keep_tokens(before_raw or before, new_text or "")
        if lost:
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: rebuild would drop "
                f"protected token(s) {lost!r} (before={before_raw!r} rebuilt={new_text!r})"
            )
        # Already the intended label (CRLF vs LF ignored). Do not rewrite.
        # Unicode dashes still differ here, so those shapes are still rewritten.
        if _labels_same_for_write(before_raw, new_text):
            return before_raw, before_raw, used_id
        # Prefer normalized live text as logical source; keep raw for replace
        # variants that still match the unicode form inside the shape.
        old_text = before or before_raw

    # Strategy A: rebuild FormatTxt runs with port/AP token swap (best style keep).
    # A port-only swap must not be accepted while a bare APx is still on its own
    # line and the intended label has joined path+APx.
    if mode == "port" and old_port and new_port:
        if _mutate_port_in_txt_runs(shape, old_port, new_port):
            after = _pure_text(shape)
            bare_left = combined_label_has_bare_ap_line_break(
                after
            ) and not combined_label_has_bare_ap_line_break(new_text or "")
            if not bare_left and _text_matches_expected(
                after, new_text, mode, old_port, new_port
            ):
                return before, after, used_id
    quirky_ap = mode == "ap" and bool(
        re.search(r"[\u2028\u2029\u2010-\u2015\u2212]", before_raw or "")
    )
    name_only_ap = mode == "ap" and is_ap_name_only_label(before_raw or before)
    # AP surgical: replace only the old AP-name span inside runs when extras exist
    # (skip when Visio unicode quirks — partial run edits leave orphan tails)
    # Name-only boxes: skip surgical path; whole-text write below (no orphan desc).
    if mode == "ap" and requested_ap and not quirky_ap and not name_only_ap:
        ap_part, extras = _split_ap_label_and_extras(old_text or before, re.sub(r"[\r\n]+", "", old_text or "").strip())
        if (extras or "").strip() and (ap_part or "").strip():
            formatted_ap = format_ap_name_like_old(ap_part, requested_ap)
            if _mutate_full_text_in_txt_runs(shape, ap_part, formatted_ap):
                after = _pure_text(shape)
                if _text_matches_expected(after, new_text, mode, old_port, new_port):
                    return before_raw, after, used_id
            if _replace_text_variants(shape, ap_part, formatted_ap):
                after = _pure_text(shape)
                if _text_matches_expected(after, new_text, mode, old_port, new_port):
                    return before_raw, after, used_id
    if not quirky_ap and not name_only_ap:
        for src in (old_text, before, before_raw):
            if not (src or "").strip():
                continue
            if _mutate_full_text_in_txt_runs(shape, src, new_text):
                after = _pure_text(shape)
                if _text_matches_expected(after, new_text, mode, old_port, new_port):
                    return before_raw, after, used_id

        # Strategy B: replace_text variants (normalized + raw unicode forms)
        for src in (old_text, before, before_raw):
            if not (src or "").strip():
                continue
            _replace_text_variants(shape, src, new_text)
            after = _pure_text(shape)
            if _text_matches_expected(after, new_text, mode, old_port, new_port):
                return before_raw, after, used_id

    # Strategy C: set_whole_text / structured rewrite + Char restore
    # (also preferred for Visio unicode line-sep / en-dash AP labels)
    _force_set_whole_text(shape, new_text)
    after = _pure_text(shape)
    if _text_matches_expected(after, new_text, mode, old_port, new_port):
        return before_raw, after, used_id

    # Strategy D: same on descendants (groups)
    root = _find_shape(page, int(shape_id))
    if root is not None:
        for node in _iter_shapes(root):
            node_before = _pure_text(node)
            if needle and not _text_has(node_before, needle) and node_before.strip():
                continue
            node_new = new_text
            node_old = node_before or old_text or before
            if mode == "ap":
                node_old_ap = re.sub(r"[\r\n]+", "", old_text or node_before or "").strip()
                node_new = _new_ap_label_text(node_before or old_text, node_old_ap, requested_ap)
            if mode == "port" and old_port and new_port:
                if _mutate_port_in_txt_runs(node, old_port, new_port):
                    after = _pure_text(node)
                    bare_left = combined_label_has_bare_ap_line_break(
                        after
                    ) and not combined_label_has_bare_ap_line_break(node_new or "")
                    if not bare_left and _text_matches_expected(
                        after, node_new, mode, old_port, new_port
                    ):
                        return before, after, _shape_id(node) or used_id
            if mode == "ap" and requested_ap:
                ap_part, extras = _split_ap_label_and_extras(node_old, re.sub(r"[\r\n]+", "", node_old or "").strip())
                if (extras or "").strip() and (ap_part or "").strip():
                    formatted_ap = format_ap_name_like_old(ap_part, requested_ap)
                    if _mutate_full_text_in_txt_runs(node, ap_part, formatted_ap):
                        after = _pure_text(node)
                        if _text_matches_expected(after, node_new, mode, old_port, new_port):
                            return before, after, _shape_id(node) or used_id
                    if _replace_text_variants(node, ap_part, formatted_ap):
                        after = _pure_text(node)
                        if _text_matches_expected(after, node_new, mode, old_port, new_port):
                            return before, after, _shape_id(node) or used_id
            if _mutate_full_text_in_txt_runs(node, node_old, node_new):
                after = _pure_text(node)
                if _text_matches_expected(after, node_new, mode, old_port, new_port):
                    return before, after, _shape_id(node) or used_id
            _replace_text_variants(node, node_old, node_new)
            after = _pure_text(node)
            if _text_matches_expected(after, node_new, mode, old_port, new_port):
                return before, after, _shape_id(node) or used_id
            _force_set_whole_text(node, node_new)
            after = _pure_text(node)
            if _text_matches_expected(after, node_new, mode, old_port, new_port):
                return before, after, _shape_id(node) or used_id

    after = _pure_text(shape)
    raise RuntimeError(
        f"Text change did not stick on shape {shape_id} "
        f"(before={before!r} after={after!r} expected_port={new_port!r})"
    )


def _resolve_page(diagram, row: dict):
    """Resolve Visio page by name first, then page_index.

    Shape ids are reused across pages — never default blank page_index to 0
    when a page name is available (that caused 04b false verify failures).
    """
    pages = list(diagram.pages)
    target = (
        row.get("visio_page") or row.get("page") or row.get("visio_page_name") or ""
    ).strip().casefold()
    if target:
        for pg in pages:
            if (pg.name or "").strip().casefold() == target:
                return pg
        for pg in pages:
            name = (pg.name or "").strip().casefold()
            if target in name or name in target:
                return pg

    page_index = row.get("page_index")
    raw = str(page_index).strip() if page_index is not None else ""
    if raw:
        try:
            pidx = int(raw) - 1
        except ValueError:
            pidx = -1
        if 0 <= pidx < len(pages):
            return pages[pidx]
    return None


def _verify_change_in_open_diagram(
    diagram,
    page_name: str,
    shape_id: int,
    mode: str,
    expected: str,
    old_port: str,
    new_port: str,
) -> bool:
    """Confirm one shape against an already-open diagram (no extra file load)."""
    target = (page_name or "").strip().casefold()
    ap_m = re.search(r"(?i)AP\d{1,3}-[A-Za-z0-9_&-]+", expected or "")
    short = new_port or (ap_m.group(0) if ap_m else re.sub(r"[\r\n]+", "", expected or "")[:48])

    def _page_candidates():
        pages = list(diagram.pages)
        if target:
            exact = [pg for pg in pages if (pg.name or "").strip().casefold() == target]
            if exact:
                return exact
            soft = [
                pg
                for pg in pages
                if target in (pg.name or "").strip().casefold()
                or (pg.name or "").strip().casefold() in target
            ]
            if soft:
                return soft
        # Shape ids are reused across pages — pick pages where id+text match.
        matched = []
        for pg in pages:
            sh = _find_shape(pg, int(shape_id))
            if sh is None:
                continue
            if short and _text_has(_pure_text(sh), short):
                matched.append(pg)
        if matched:
            return matched
        return [pg for pg in pages if _find_shape(pg, int(shape_id)) is not None]

    for page in _page_candidates():
        shape = _find_editable_text_shape(page, int(shape_id), must_contain=short or "")
        if shape is None:
            shape = _find_editable_text_shape(page, int(shape_id), must_contain="")
        if shape is None:
            continue
        if _text_matches_expected(_pure_text(shape), expected, mode, old_port, new_port):
            return True
    return False


def _verify_change_on_disk(path: Path, page_name: str, shape_id: int, mode: str, expected: str, old_port: str, new_port: str) -> bool:
    """Re-open vsdx and confirm the shape text persisted."""
    from aspose.diagram import Diagram

    diagram = Diagram(str(path))
    return _verify_change_in_open_diagram(
        diagram, page_name, shape_id, mode, expected, old_port, new_port
    )


def _stamp_disk_verification(path: Path, rows: list[dict]) -> None:
    """Set verified_on_disk on every change in rows with one diagram open."""
    pending = [
        (row, change)
        for row in rows
        for change in (row.get("visio_changes") or [])
    ]
    if not pending:
        return
    from aspose.diagram import Diagram

    diagram = Diagram(str(path))
    for row, change in pending:
        mode = "ap" if change.get("field") == "ap_name" else (
            "ip" if change.get("field") == "ip" else "port"
        )
        if mode == "ap":
            expected = change.get("new")
        else:
            expected = change.get("new_text") or change.get("new")
        sid = int(change.get("shape_id") or change.get("requested_shape_id"))
        change["verified_on_disk"] = _verify_change_in_open_diagram(
            diagram,
            row.get("visio_page") or "",
            sid,
            mode,
            expected or "",
            change.get("old_port") or "",
            change.get("new_port") or "",
        )


def detach_hardlinked_drawing(path: Path) -> None:
    """Replace a snapshot hard link with a private copy before any drawing write."""
    try:
        linked = path.stat().st_nlink > 1
    except OSError:
        return
    if not linked:
        return
    private = path.with_name(path.name + ".private")
    shutil.copy2(path, private)
    path.unlink()
    private.replace(path)


def apply_visio_edits(
    apply_rows: list[dict],
    cdn_test: Path,
    prod_roots: list[Path],
    license_path: Path | None,
    stamp: str,
    *,
    inline_backup: bool = False,
) -> tuple[list[dict], list[dict], list[str], list[dict]]:
    """Edit vsdx files with verified text writes. Returns (modified, failed, notes, events).

    inline_backup: when True, write Name__OLD_<stamp>.vsdx beside each edit (large).
    Default False — Try already snapshots drawings into work/CDN/Vn.
    """
    from aspose.diagram import Diagram, SaveFileFormat

    try:
        from progress import emit as _progress_emit
    except Exception:  # loaded standalone without lib on sys.path
        def _progress_emit(step, message, **kwargs):
            return None

    _apply_aspose_license(license_path)
    notes = seed_cdn_test(apply_rows, cdn_test, prod_roots)
    if not inline_backup:
        notes.append(
            "Inline __OLD_*.vsdx backups skipped "
            "(version folder is the snapshot; keeps size closer to original)."
        )

    by_file: dict[str, list[dict]] = {}
    for row in apply_rows:
        path = row.get("cdn_test_file") or str(
            resolve_under_cdn(row.get("visio_source_file") or "", cdn_test, prod_roots)
        )
        row["cdn_test_file"] = path
        by_file.setdefault(path, []).append(row)

    modified_rows: list[dict] = []
    failed_rows: list[dict] = []
    events: list[dict] = []
    backed_up: set[str] = set()

    file_total = len(by_file)
    print(f"04 editing {file_total} drawing file(s)", flush=True)
    for file_index, (file_path, rows) in enumerate(sorted(by_file.items()), 1):
        path = Path(file_path)
        print(
            f"Modifying {file_index}/{file_total}: {path.parent.name} / {path.name} "
            f"({len(rows)} AP row(s))",
            flush=True,
        )
        _progress_emit(
            "04",
            f"modifying {path.parent.name} / {path.name}",
            done=file_index,
            total=file_total,
        )
        if not path.is_file():
            for row in rows:
                failed_rows.append({**row, "skip_reason": f"CDN file missing: {path}"})
                events.append({"action": "skip", "reason": "file missing", "file": str(path)})
            continue

        # A snapshot hard link still points at the source drawing. Replace it
        # with a private copy before any backup or save, so the source file
        # is not edited.
        detach_hardlinked_drawing(path)

        # Pristine pre-edit copy. If every change in this file fails the
        # post-save disk verification, the file is restored from this copy so
        # the shipped Vn folder never keeps a half-written drawing.
        # When the __OLD_ backup is written, that backup is the same pristine
        # bytes, so the extra .pre04 copy is skipped.
        pre04 = None
        pre04_is_temp = False
        if inline_backup and str(path) not in backed_up:
            backup = path.with_name(f"{path.stem}__OLD_{stamp}{path.suffix}")
            if not backup.exists():
                shutil.copy2(path, backup)
            backed_up.add(str(path))
            notes.append(f"Backup: {backup}")
            events.append({"action": "backup", "file": str(path), "backup": str(backup)})
            pre04 = backup
        else:
            pre04 = path.with_name(path.name + ".pre04")
            pre04_is_temp = True
            try:
                shutil.copy2(path, pre04)
            except OSError:
                pre04 = None
                pre04_is_temp = False

        events_before_file = len(events)
        try:
            diagram = Diagram(str(path))
        except Exception as exc:
            for row in rows:
                failed_rows.append({**row, "skip_reason": f"Open failed: {exc}"})
            events.append({"action": "error", "file": str(path), "error": str(exc)})
            if pre04 is not None and pre04_is_temp:
                pre04.unlink(missing_ok=True)
            continue

        pending_verify: list[dict] = []
        file_changed = False

        for row in rows:
            ap_label = (
                row.get("visio_ap_name")
                or row.get("dnac_ap_name")
                or "(unnamed AP)"
            )
            fields = [
                name
                for name, flag in (
                    ("name", row.get("will_edit_ap")),
                    ("port", row.get("will_edit_port")),
                    ("ip", row.get("will_edit_ip")),
                )
                if flag
            ]
            print(
                f"04 editing {path.parent.name} / {path.name}: {ap_label}"
                + (f" ({', '.join(fields)})" if fields else ""),
                flush=True,
            )
            page = _resolve_page(diagram, row)
            if page is None:
                failed_rows.append({**row, "skip_reason": f"Page not found index={row.get('page_index')}"})
                events.append({"action": "skip", "reason": "page not found", "file": str(path), "ap": row.get("visio_ap_name")})
                continue

            row_changes = []
            try:
                if row.get("will_edit_ap"):
                    new_ap = extract_recommended_ap(row.get("recommend_visio_ap_name") or "")
                    if not new_ap:
                        # Fallback: bare catalog/suggested name (04b / custom callers)
                        new_ap = display_name(row.get("dnac_ap_name") or "")
                    if not new_ap or not _has_ap_token(new_ap):
                        raise RuntimeError(
                            f"AP edit refused: empty/invalid recommended name "
                            f"(recommend={row.get('recommend_visio_ap_name')!r} "
                            f"dnac_ap_name={row.get('dnac_ap_name')!r})"
                        )
                    old_text, actual, used_id = _apply_text_change(
                        page,
                        int(row["ap_shape_id"]),
                        mode="ap",
                        new_text=new_ap,
                        old_text=row.get("ap_text") or row.get("visio_ap_name") or "",
                    )
                    if _labels_same_for_write(old_text, actual):
                        events.append(
                            {
                                "action": "skip",
                                "reason": "already_current",
                                "file": str(path),
                                "ap": row.get("visio_ap_name"),
                                "field": "ap_name",
                            }
                        )
                    else:
                        row_changes.append(
                            {
                                "field": "ap_name",
                                "shape_id": str(used_id),
                                "requested_shape_id": row.get("ap_shape_id"),
                                "old": old_text or row.get("ap_text") or row.get("visio_ap_name"),
                                # Bare DNAC AP name used for the edit (retry must use this, not full box)
                                "requested_ap": new_ap,
                                # Persist the layout that was written (may include IP/port extras + hard breaks)
                                "new": actual or new_ap,
                                "actual_after": actual,
                                "verified_in_memory": True,
                            }
                        )
                        file_changed = True

                if row.get("will_edit_port"):
                    new_port = extract_recommended_port(row.get("recommend_visio_port") or "")
                    shape = _find_editable_text_shape(
                        page,
                        int(row["interface_shape_id"]),
                        must_contain=row.get("visio_port") or "",
                    )
                    if shape is None:
                        raise RuntimeError(f"Interface shape id {row['interface_shape_id']} not found")
                    old_iface = _pure_text(shape) or (row.get("interface_text") or "")
                    new_iface = _new_interface_text(old_iface, row.get("visio_port") or "", new_port)
                    # Port token lives on its own line. If a previous run split
                    # bare APx onto the next line, join path+APx and keep the rest.
                    new_iface = collapse_bare_ap_hostname_lines(new_iface)
                    old_text, actual, used_id = _apply_text_change(
                        page,
                        int(row["interface_shape_id"]),
                        mode="port",
                        new_text=new_iface,
                        old_text=old_iface,
                        old_port=row.get("visio_port") or "",
                        new_port=new_port,
                    )
                    if _labels_same_for_write(old_text, actual):
                        events.append(
                            {
                                "action": "skip",
                                "reason": "already_current",
                                "file": str(path),
                                "ap": row.get("visio_ap_name"),
                                "field": "port",
                            }
                        )
                    else:
                        row_changes.append(
                            {
                                "field": "port",
                                "shape_id": str(used_id),
                                "requested_shape_id": row.get("interface_shape_id"),
                                "old_port": row.get("visio_port"),
                                "new_port": new_port,
                                "old_text": old_text,
                                "new_text": new_iface,
                                "actual_after": actual,
                                "verified_in_memory": True,
                            }
                        )
                        file_changed = True

                if row.get("will_edit_ip"):
                    old_ip = clean(row.get("visio_ip") or "")
                    new_ip = clean(row.get("trusted_ip") or "")
                    ip_shape = clean(row.get("visio_ip_shape_id") or "") or clean(
                        row.get("ap_shape_id") or ""
                    )
                    shape = _find_editable_text_shape(
                        page,
                        int(ip_shape),
                        must_contain=old_ip,
                    )
                    if shape is None:
                        raise RuntimeError(
                            f"AP IP edit refused: shape {ip_shape} "
                            f"does not contain {old_ip}"
                        )
                    old_live = _pure_text(shape) or (row.get("ap_text") or "")
                    new_live = replace_one_ipv4(old_live, old_ip, new_ip)
                    if new_live is None:
                        raise RuntimeError(
                            f"AP IP edit refused: {old_ip} is not a single address "
                            f"on shape {ip_shape}"
                        )
                    old_text, actual, used_id = _apply_text_change(
                        page,
                        int(ip_shape),
                        mode="ip",
                        new_text=new_live,
                        old_text=old_live,
                    )
                    if _labels_same_for_write(old_text, actual):
                        events.append(
                            {
                                "action": "skip",
                                "reason": "already_current",
                                "file": str(path),
                                "ap": row.get("visio_ap_name"),
                                "field": "ip",
                            }
                        )
                    else:
                        row_changes.append(
                            {
                                "field": "ip",
                                "shape_id": str(used_id),
                                "requested_shape_id": ip_shape,
                                "old_ip": old_ip,
                                "new_ip": new_ip,
                                "old_text": old_text,
                                "new_text": new_live,
                                "actual_after": actual,
                                "verified_in_memory": True,
                            }
                        )
                        file_changed = True

                # Same shape for AP + port: AP "new" was captured before the port
                # rewrite and would fail disk verify against the final GE/… text.
                # Refresh AP expected to the live combined label after both edits.
                if row_changes and row.get("will_edit_ap") and (
                    row.get("will_edit_port") or row.get("will_edit_ip")
                ):
                    try:
                        ap_sid = int(row.get("ap_shape_id") or 0)
                        port_sid = int(row.get("interface_shape_id") or 0)
                        ip_sid = int(row.get("visio_ip_shape_id") or 0)
                    except (TypeError, ValueError):
                        ap_sid = port_sid = ip_sid = 0
                    # An IP written on the AP shape is rewritten after the name
                    # edit, so the name check must expect that later text.
                    # An address on its own shape does not change the AP label.
                    ip_on_ap = bool(row.get("will_edit_ip")) and (
                        not ip_sid or ip_sid == ap_sid
                    )
                    same_shape = bool(ap_sid) and (ip_on_ap or ap_sid == port_sid)
                    if same_shape:
                        live_shape = _find_editable_text_shape(
                            page, ap_sid, must_contain=""
                        )
                        live = _pure_text(live_shape) if live_shape is not None else ""
                        if live.strip():
                            for ch in row_changes:
                                if ch.get("field") == "ap_name":
                                    ch["new"] = live
                                    ch["actual_after"] = live

                if row_changes:
                    # AP name / port / IP text above the AP image (and under arrows less often).
                    z_ids: list = []
                    for ch in row_changes:
                        z_ids.append(ch.get("shape_id"))
                        z_ids.append(ch.get("requested_shape_id"))
                    if row.get("will_edit_ap"):
                        z_ids.append(row.get("ap_shape_id"))
                    if row.get("will_edit_port"):
                        z_ids.append(row.get("interface_shape_id"))
                    if row.get("will_edit_ip"):
                        z_ids.append(row.get("visio_ip_shape_id") or row.get("ap_shape_id"))
                    raised = _bring_label_shapes_to_front(page, z_ids)
                    if raised:
                        events.append(
                            {
                                "action": "z_order",
                                "file": str(path),
                                "ap": row.get("visio_ap_name"),
                                "shape_ids": raised,
                            }
                        )
                    pending_verify.append({**row, "visio_changes": row_changes, "cdn_test_file": str(path)})
            except Exception as exc:
                failed_rows.append({**row, "skip_reason": f"Edit failed: {exc}"})
                events.append(
                    {
                        "action": "error",
                        "file": str(path),
                        "ap": row.get("visio_ap_name"),
                        "error": str(exc),
                    }
                )

        if file_changed:
            diagram.save(str(path), SaveFileFormat.VSDX)
            events.append({"action": "save", "file": str(path)})
            notes.append(f"Saved {path}")

            # Post-save verification (catches silent replace_text no-ops like CLKTWR).
            # One diagram open for every change on this file.
            _stamp_disk_verification(path, pending_verify)
            still_bad: list[dict] = []
            for row in pending_verify:
                ok_changes = []
                bad_changes = []
                for change in row.get("visio_changes") or []:
                    if change.get("verified_on_disk"):
                        ok_changes.append(change)
                    else:
                        bad_changes.append(change)

                if ok_changes and not bad_changes:
                    modified_rows.append({**row, "visio_changes": ok_changes})
                    events.append(
                        {
                            "action": "modify",
                            "file": str(path),
                            "page": row.get("visio_page"),
                            "dnac_ap_name": row.get("dnac_ap_name"),
                            "visio_ap_name": row.get("visio_ap_name"),
                            "changes": ok_changes,
                        }
                    )
                elif ok_changes and bad_changes:
                    # partial success — keep good parts, retry bad once
                    still_bad.append({**row, "visio_changes": bad_changes, "_ok_changes": ok_changes})
                else:
                    still_bad.append(row)

            if still_bad:
                diagram = Diagram(str(path))
                retry_changed = False
                for row in still_bad:
                    page = _resolve_page(diagram, row)
                    if page is None:
                        failed_rows.append({**row, "skip_reason": "Page not found on verify retry"})
                        continue
                    recovered = list(row.get("_ok_changes") or [])
                    retry_fail = []
                    for change in row.get("visio_changes") or []:
                        try:
                            if change.get("field") == "ap_name":
                                _apply_text_change(
                                    page,
                                    int(change.get("requested_shape_id") or change.get("shape_id")),
                                    mode="ap",
                                    new_text=change.get("requested_ap")
                                    or extract_recommended_ap(row.get("recommend_visio_ap_name") or "")
                                    or change.get("new")
                                    or "",
                                    old_text=change.get("old") or "",
                                )
                                change["verified_in_memory"] = True
                                recovered.append(change)
                                retry_changed = True
                            else:
                                _apply_text_change(
                                    page,
                                    int(change.get("requested_shape_id") or change.get("shape_id")),
                                    mode="port",
                                    new_text=change.get("new_text") or "",
                                    old_text=change.get("old_text") or "",
                                    old_port=change.get("old_port") or "",
                                    new_port=change.get("new_port") or "",
                                )
                                change["verified_in_memory"] = True
                                recovered.append(change)
                                retry_changed = True
                        except Exception as exc:
                            retry_fail.append((change, str(exc)))
                    row["_recovered"] = recovered
                    row["_retry_fail"] = retry_fail
                if retry_changed:
                    diagram.save(str(path), SaveFileFormat.VSDX)
                recovered_rows = [
                    {**r, "visio_changes": list(r.get("_recovered") or [])}
                    for r in still_bad
                    if r.get("_recovered")
                ]
                _stamp_disk_verification(path, recovered_rows)
                for row in still_bad:
                    recovered = list(row.get("_recovered") or [])
                    retry_fail = list(row.get("_retry_fail") or [])
                    final_ok = [c for c in recovered if c.get("verified_on_disk")]
                    final_bad = [c for c in recovered if not c.get("verified_on_disk")]
                    for change, err in retry_fail:
                        final_bad.append({**change, "error": err, "verified_on_disk": False})

                    if final_ok:
                        modified_rows.append({**row, "visio_changes": final_ok})
                        events.append(
                            {
                                "action": "modify",
                                "file": str(path),
                                "page": row.get("visio_page"),
                                "dnac_ap_name": row.get("dnac_ap_name"),
                                "visio_ap_name": row.get("visio_ap_name"),
                                "changes": final_ok,
                                "retried": True,
                            }
                        )
                    if final_bad:
                        failed_rows.append(
                            {
                                **row,
                                "skip_reason": "Visio text did not persist after save/verify",
                                "visio_changes": final_bad,
                            }
                        )
                        events.append(
                            {
                                "action": "error",
                                "file": str(path),
                                "ap": row.get("visio_ap_name"),
                                "error": "verify_failed_after_save",
                                "changes": final_bad,
                            }
                        )
            # pending_verify emptied into modified/failed above when file_changed
        else:
            # no in-memory changes
            pass

        # Whole-file verify outcome: the file was saved but not a single change
        # passed the post-save disk check — put the pristine copy back so the
        # shipped Vn folder never keeps a half-written drawing. When at least
        # one change verified, the file keeps only verified content already.
        if pre04 is not None:
            file_events = events[events_before_file:]
            saved = any(e.get("action") == "save" for e in file_events)
            any_verified = any(e.get("action") == "modify" for e in file_events)
            verify_failed = any(
                e.get("action") == "error" and e.get("error") == "verify_failed_after_save"
                for e in file_events
            )
            if saved and verify_failed and not any_verified:
                shutil.copy2(pre04, path)
                events.append(
                    {
                        "action": "restore",
                        "file": str(path),
                        "reason": "no change passed post-save disk verification",
                    }
                )
                notes.append(f"Restored pristine copy (verify failed): {path}")
            if pre04_is_temp:
                pre04.unlink(missing_ok=True)

    return modified_rows, failed_rows, notes, events


# ---------------------------------------------------------------------------
# Excel writers
# ---------------------------------------------------------------------------

def sheet_summary(rows: list[dict]) -> dict:
    with_dnac = [r for r in rows if r["dnac_ap_name"]]
    paired = [r for r in with_dnac if r["paired"]]
    all_same = sum(1 for r in paired if r["match"] == ALL_SAME)
    partial = sum(1 for r in paired if r["match"] == AP_OK_PARTIAL)
    likely = sum(1 for r in paired if r["match"] == AP_LIKELY)
    sw_exact = sum(1 for r in paired if r["switch_status"] == "exact")
    port_exact = sum(1 for r in paired if r["port_status"] == "exact")
    return {
        "final_rows": len(rows),
        "dnac_names": len(with_dnac),
        "no_dnac_name": sum(1 for r in rows if not r["dnac_ap_name"]),
        "paired": len(paired),
        "unpaired": len(with_dnac) - len(paired) + sum(1 for r in rows if not r["dnac_ap_name"]),
        "all_same": all_same,
        "partial": partial,
        "likely": likely,
        "diff": sum(1 for r in with_dnac if r["match"] == DIFF),
        "switch_exact": sw_exact,
        "port_exact": port_exact,
        "paired_pct": round(100.0 * len(paired) / len(with_dnac), 2) if with_dnac else 0.0,
        "all_same_pct": round(100.0 * all_same / len(with_dnac), 2) if with_dnac else 0.0,
    }


def _fill_for(match: str) -> PatternFill | None:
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


DETAIL_COLS = [
    "action_bucket",
    "match",
    "final_sheet",
    "final_row",
    "dnac_ap_name",
    "visio_ap_name",
    "ap_similarity_pct",
    "dnac_switch",
    "visio_switch",
    "switch_status",
    "switch_similarity_pct",
    "dnac_port",
    "visio_port",
    "port_status",
    "port_similarity_pct",
    "port_cosmetic_tag",
    "port_cosmetic_suggested",
    "port_cosmetic_reason",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "nearest_visio_ap_name",
    "reason",
    "recommended_action",
    "format_followup_tag",
    "format_layout",
    "format_page_norm",
    "format_followup_reason",
    "visio_page",
    "visio_pair_method",
    "visio_source_file",
    "ap_shape_id",
    "interface_shape_id",
    "ap_text",
    "interface_text",
]

FORMAT_FOLLOWUP_ACTION_COLS = [
    "format_followup_tag",
    "format_layout",
    "format_page_norm",
    "format_followup_reason",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_page",
    "visio_source_file",
    "ap_shape_id",
    "action_bucket",
    "will_edit_ap",
    "will_edit_port",
    "link_review_tag",
    "port_swap_ambiguous",
    "cdn_test_file",
]

PORT_COSMETIC_COLS = [
    "port_cosmetic_tag",
    "visio_port",
    "port_cosmetic_suggested",
    "port_cosmetic_reason",
    "dnac_port",
    "port_status",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_page",
    "visio_source_file",
    "interface_shape_id",
    "action_bucket",
    "will_edit_port",
    "link_review_tag",
    "port_swap_ambiguous",
]


def write_summary(ws, result: dict, stats: dict[str, dict]) -> None:
    ws["A1"] = "Summary — Visio AP + switch + port vs FINAL DNAC"
    ws["A1"].font = BOLD
    ws["A2"] = f"Visio: {result.get('visio_file', '')}"
    ws["A3"] = f"FINAL: {result.get('final_file', '')}"
    ws["A4"] = (
        f"AP pair ≥ {PAIR_MIN * 100:.0f}%. Ports exact type+numbers only "
        "(TW=TwoGigabitEthernet, Fi=FiveGigabitEthernet; wrong numbers=differ). "
        "See Actions workbook for Visio edit results."
    )
    ws["A4"].fill = FILL_NOTE
    ws.merge_cells("A4:L4")

    ws["A6"] = "FINAL sheet coverage"
    ws["A6"].font = BOLD
    header = [
        "final_sheet", "dnac_names", "paired_AP", "unpaired", "100%_AP+SW+port",
        "AP_ok_SW/port_differ", "AP_very_likely", "not_the_same",
        "switch_exact", "port_exact", "no_dnac_name",
    ]
    _write_header(ws, 7, header)
    for offset, sheet in enumerate(COMPARE_SHEETS):
        item = stats[sheet]
        values = [
            sheet, item["dnac_names"], item["paired"], item["unpaired"], item["all_same"],
            item["partial"], item["likely"], item["diff"], item["switch_exact"],
            item["port_exact"], item["no_dnac_name"],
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
    ws.cell(row + 2, 1, "visio_with_switch")
    ws.cell(row + 2, 2, result["visio_with_switch"])
    ws.cell(row + 3, 1, "visio_with_port")
    ws.cell(row + 3, 2, result["visio_with_port"])
    ws.cell(row + 4, 1, "paired_to_FINAL")
    ws.cell(row + 4, 2, len(result["used_visio"]))
    ws.cell(row + 4, 1).fill = FILL_EXACT
    ws.cell(row + 5, 1, "visio_unpaired")
    ws.cell(row + 5, 2, len(result["unpaired_visio"]))
    ws.cell(row + 5, 1).fill = FILL_DIFF
    ws.cell(row + 6, 1, "dnac_unpaired_rows")
    ws.cell(row + 6, 2, len(result["unpaired_dnac"]))
    ws.cell(row + 6, 1).fill = FILL_DIFF
    _autosize(ws, 11, {1: 36, 2: 14})


def write_detail_sheet(ws, title: str, rows: list[dict], header_row: int = 3, cols: list[str] | None = None) -> None:
    cols = cols or DETAIL_COLS
    ws.cell(1, 1, title).font = BOLD
    _write_header(ws, header_row, cols)
    order = {ALL_SAME: 0, AP_LIKELY: 1, AP_OK_PARTIAL: 2, NO_DNAC: 3, DIFF: 4}
    ordered = sorted(
        rows,
        key=lambda r: (order.get(r.get("match"), 9), r.get("final_sheet", ""), (r.get("dnac_ap_name") or "").upper()),
    )
    for offset, row in enumerate(ordered):
        fill = _fill_for(row.get("match", ""))
        for col, name in enumerate(cols, 1):
            value = row.get(name, "")
            if name == "visio_changes" and isinstance(value, list):
                value = json.dumps(value, ensure_ascii=False)
            cell = ws.cell(header_row + 1 + offset, col, value)
            if fill:
                cell.fill = fill
    _autosize(ws, len(cols), {1: 28, 4: 36, 5: 36, 15: 48, 16: 28, 17: 40})


def write_unpaired_visio(ws, unpaired: list[dict]) -> None:
    ws["A1"] = "Visio APs not paired to any FINAL DNAC AP (≥90% exclusive)"
    ws["A1"].font = BOLD
    ws["A2"] = f"Count: {len(unpaired)}"
    ws["A2"].fill = FILL_DIFF
    titles = ["visio_ap_name", "visio_switch", "visio_port", "page", "source_file", "pair_method", "reason"]
    _write_header(ws, 4, titles)
    for offset, ap in enumerate(unpaired):
        values = [
            ap["visio_ap_name"], ap.get("visio_switch", ""), ap.get("visio_port", ""),
            ap.get("page", ""), ap.get("source_file", ""), ap.get("pair_method", ""),
            "No FINAL DNAC AP paired to this Visio name",
        ]
        for col, value in enumerate(values, 1):
            ws.cell(5 + offset, col, value).fill = FILL_DIFF
    _autosize(ws, 7, {1: 40, 2: 36, 5: 55, 7: 40})


def write_unpaired_dnac(ws, unpaired: list[dict]) -> None:
    ws["A1"] = "DNAC / FINAL rows not paired to a Visio AP (allowed)"
    ws["A1"].font = BOLD
    ws["A2"] = f"Count: {len(unpaired)}"
    ws["A2"].fill = FILL_DIFF
    write_detail_sheet(ws, ws["A1"].value, unpaired, header_row=4)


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
    stats = {sheet: sheet_summary(result["by_sheet"][sheet]) for sheet in COMPARE_SHEETS}
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary count"
    write_summary(ws, result, stats)
    write_detail_sheet(wb.create_sheet("All results"), "All FINAL rows — AP + switch + port vs Visio", result["all_results"])
    for sheet in COMPARE_SHEETS:
        write_detail_sheet(
            wb.create_sheet(_short_sheet_title(sheet)),
            f"{sheet} — AP + switch + port vs Visio",
            result["by_sheet"][sheet],
        )
    write_unpaired_visio(wb.create_sheet("Visio unpaired"), result["unpaired_visio"])
    write_unpaired_dnac(wb.create_sheet("DNAC unpaired"), result["unpaired_dnac"])
    return stats, _save_wb(wb, path)


ACTION_COLS = DETAIL_COLS + [
    "skip_reason",
    "will_edit_ap",
    "will_edit_port",
    "link_review_tag",
    "port_swap_ambiguous",
    "cdn_test_file",
    "visio_changes",
]


def write_actions_workbook(
    path: Path,
    good: list[dict],
    modified: list[dict],
    skipped: list[dict],
    meta: dict,
) -> Path:
    # Tag buckets then annotate layout + port cosmetic flags across all rows
    for r in good:
        r["action_bucket"] = "good_no_change"
    for r in modified:
        r["action_bucket"] = "modified_in_visio"
    for r in skipped:
        r["action_bucket"] = "not_modified"

    pool = list(good) + list(modified) + list(skipped)
    annotate_page_layout_outliers(pool)
    annotate_port_cosmetic_flags(pool)
    format_followups = [r for r in pool if r.get("format_followup")]
    port_cosmetics = [r for r in pool if r.get("port_cosmetic_followup")]
    meta = dict(meta or {})
    meta["format_followup_count"] = len(format_followups)
    meta["port_cosmetic_count"] = len(port_cosmetics)
    meta["format_followups"] = [
        {
            "format_followup_tag": r.get("format_followup_tag"),
            "format_layout": r.get("format_layout"),
            "format_page_norm": r.get("format_page_norm"),
            "format_followup_reason": r.get("format_followup_reason"),
            "visio_ap_name": r.get("visio_ap_name"),
            "dnac_ap_name": r.get("dnac_ap_name"),
            "visio_page": r.get("visio_page"),
            "visio_source_file": r.get("visio_source_file"),
            "ap_shape_id": r.get("ap_shape_id"),
            "action_bucket": r.get("action_bucket"),
        }
        for r in format_followups
    ]
    meta["port_cosmetic_followups"] = [
        {
            "port_cosmetic_tag": r.get("port_cosmetic_tag"),
            "visio_port": r.get("visio_port"),
            "port_cosmetic_suggested": r.get("port_cosmetic_suggested"),
            "port_cosmetic_reason": r.get("port_cosmetic_reason"),
            "dnac_port": r.get("dnac_port"),
            "visio_ap_name": r.get("visio_ap_name"),
            "dnac_ap_name": r.get("dnac_ap_name"),
            "visio_page": r.get("visio_page"),
            "visio_source_file": r.get("visio_source_file"),
            "action_bucket": r.get("action_bucket"),
        }
        for r in port_cosmetics
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Visio update actions (04 / 04_1) — what was applied vs skipped"
    ws["A1"].font = BOLD
    ws["A2"] = (
        "What this file is: companion log for Visio text edits. "
        "Alignment planning stays in 03_Alignment_Worklist.xlsx. "
        "Sheet 'All APs' lists every paired/action row (good + modified + not modified)."
    )
    ws["A2"].fill = FILL_NOTE
    ws.merge_cells("A2:F2")
    ws["A3"] = f"CDN test folder: {meta.get('cdn_test', '')}"
    ws["A4"] = f"Compare workbook: {meta.get('compare_xlsx', '')}"
    ws["A5"] = f"Action log: {meta.get('log_json', '')}"

    ws["A7"] = "Pipeline status"
    ws["A7"].font = BOLD
    ws["A8"] = "good_no_change (name+port already OK)"
    ws["B8"] = len(good)
    ws["B8"].fill = FILL_EXACT
    ws["A9"] = "modified_in_visio (auto text write succeeded)"
    ws["B9"] = len(modified)
    ws["B9"].fill = FILL_PARTIAL
    ws["A10"] = "problem_not_modified (blocked / unpaired / missing ids)"
    ws["B10"] = len(skipped)
    ws["B10"].fill = FILL_DIFF
    ws["A11"] = "All APs (good + modified + not modified)"
    ws["B11"] = len(pool)
    ws["A12"] = "Visio format follow-up (page APx+IP layout outliers — editor)"
    ws["B12"] = len(format_followups)
    if format_followups:
        ws["B12"].fill = FILL_PARTIAL
    ws["A13"] = "Port cosmetic follow-up (e.g. TE2/0/ 48 spacing — flag only)"
    ws["B13"] = len(port_cosmetics)
    if port_cosmetics:
        ws["B13"].fill = FILL_PARTIAL

    ws["A15"] = "What to do next"
    ws["A15"].font = BOLD
    ws["A16"] = "1. Use All APs to browse every row; filter action_bucket / port_cosmetic_tag."
    ws["A17"] = "2. Spot-check Modified in Visio (especially sites you care about)."
    ws["A18"] = "3. Open Not modified for rows that still need human decisions."
    ws["A19"] = (
        "4. Visio format follow-up — align hard APx+IP layout with peers on the page."
    )
    ws["A20"] = (
        "5. Port cosmetic follow-up — Visio editors remove extra spaces "
        "(e.g. TE2/0/ 48 → TE2/0/48); not auto-edited."
    )
    ws["A21"] = "6. Re-run step 03 after large Visio edits to refresh the alignment worklist."

    ws["A23"] = "Notes"
    ws["A23"].font = BOLD
    for i, note in enumerate(meta.get("notes") or [], start=24):
        ws.cell(i, 1, note)
    _autosize(ws, 2, {1: 90, 2: 16})

    write_detail_sheet(
        wb.create_sheet("All APs"),
        "Every action row: good_no_change + modified_in_visio + not_modified "
        "(filter action_bucket / port_cosmetic_tag / format_followup_tag)",
        pool,
        cols=ACTION_COLS,
    )
    write_detail_sheet(
        wb.create_sheet("Good no change"),
        "AP 100% + port exact — nothing to modify (switch ignored; colours kept)",
        good,
        cols=DETAIL_COLS,
    )
    write_detail_sheet(
        wb.create_sheet("Modified in Visio"),
        "Rows successfully edited in work/CDN/Vn .vsdx "
        "(inline __OLD_ backups off by default to keep size near original)",
        modified,
        cols=ACTION_COLS,
    )
    write_detail_sheet(
        wb.create_sheet("Not modified"),
        "Problems left for manual follow-up (rules blocked Visio edit)",
        skipped,
        cols=ACTION_COLS,
    )
    write_detail_sheet(
        wb.create_sheet("Visio format follow-up"),
        "Page-local hard layout outliers (APx+IP). Sort/filter for Visio editors.",
        format_followups,
        cols=FORMAT_FOLLOWUP_ACTION_COLS,
    )
    write_detail_sheet(
        wb.create_sheet("Port cosmetic follow-up"),
        "Visio port spacing quirks (info may already match catalog). Flag only — not auto-edited.",
        port_cosmetics,
        cols=PORT_COSMETIC_COLS,
    )
    return _save_wb(wb, path)


def write_action_logs(stem: Path, events: list[dict], meta: dict) -> tuple[Path, Path]:
    format_followups = list(meta.get("format_followups") or [])
    port_cosmetics = list(meta.get("port_cosmetic_followups") or [])
    payload = {
        "generated_at": meta.get("stamp"),
        "cdn_test": meta.get("cdn_test"),
        "compare_xlsx": meta.get("compare_xlsx"),
        "actions_xlsx": meta.get("actions_xlsx"),
        "counts": meta.get("counts"),
        "format_followup_count": meta.get("format_followup_count", len(format_followups)),
        "port_cosmetic_count": meta.get("port_cosmetic_count", len(port_cosmetics)),
        "format_followups": format_followups,
        "port_cosmetic_followups": port_cosmetics,
        "notes": meta.get("notes"),
        "events": events,
    }
    json_path = stem.with_suffix(".json")
    txt_path = stem.with_suffix(".txt")
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    lines = [
        f"Visio DNAC fix log — {meta.get('stamp')}",
        f"CDN_TEST: {meta.get('cdn_test')}",
        f"Compare: {meta.get('compare_xlsx')}",
        f"Actions Excel: {meta.get('actions_xlsx')}",
        f"Counts: {meta.get('counts')}",
        f"VISIO_FORMAT_FOLLOWUP: {meta.get('format_followup_count', len(format_followups))}",
        f"PORT_COSMETIC_SPACING: {meta.get('port_cosmetic_count', len(port_cosmetics))}",
        "",
        "Notes:",
    ]
    for note in meta.get("notes") or []:
        lines.append(f"  - {note}")
    if format_followups:
        lines.append("")
        lines.append("Format follow-ups:")
        for r in format_followups[:500]:
            lines.append(
                f"- {r.get('visio_ap_name') or r.get('dnac_ap_name')} | "
                f"{r.get('visio_page')} | {r.get('format_layout')} vs "
                f"{r.get('format_page_norm')}: {r.get('format_followup_reason')}"
            )
    if port_cosmetics:
        lines.append("")
        lines.append("Port cosmetic follow-ups:")
        for r in port_cosmetics[:500]:
            lines.append(
                f"- {r.get('visio_ap_name') or r.get('dnac_ap_name')} | "
                f"{r.get('visio_page')} | {r.get('visio_port')!r} → "
                f"{r.get('port_cosmetic_suggested')!r} [{r.get('action_bucket')}]"
            )
    lines.append("")
    lines.append("Events:")
    for event in events:
        lines.append(json.dumps(event, ensure_ascii=False))
    txt_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return json_path, txt_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--visio", default="", help="Visio Excel (FINAL_Visio_AP_Interface_Link.xlsx)")
    parser.add_argument("--final", default="", help="FINAL AP LIST Excel")
    parser.add_argument("--out", default="", help="Compare output Excel")
    parser.add_argument("--actions-out", default="", help="Actions Excel (4 sheets)")
    parser.add_argument(
        "--cdn",
        default=str(DEFAULT_CDN_TEST),
        help=r'CDN folder to modify (default: CDN\CDN_TEST)',
    )
    parser.add_argument("--license", default="", help="Aspose.Diagram license path")
    parser.add_argument("--no-apply", action="store_true", help="Compare only; do not edit Visio")
    parser.add_argument("--self-check", action="store_true")
    args = parser.parse_args(argv)

    if args.self_check:
        cases = [
            ("TwoGigabitEthernet1/0/5", "TW1/0/5", True),
            ("FiveGigabitEthernet2/0/33", "Fi2/0/33", True),
            ("MultiGE1/0/1", "MU1/0/11", False),
        ]
        for left, right, expect in cases:
            print(left, right, port_exact_match(left, right), "expect", expect)
        return 0

    visio_path = Path(args.visio) if args.visio else default_visio_xlsx()
    final_path = Path(args.final) if args.final else default_final_xlsx()
    out_path = Path(args.out) if args.out else default_out_xlsx()
    actions_path = Path(args.actions_out) if args.actions_out else default_actions_xlsx()
    cdn_test = Path(args.cdn)
    license_path = Path(args.license) if args.license else None

    for path in (visio_path, final_path, out_path, actions_path):
        if not path.is_absolute():
            # only resolve relative workbook paths against HERE
            pass
    if not visio_path.is_absolute():
        visio_path = HERE / visio_path
    if not final_path.is_absolute():
        final_path = HERE / final_path
    if not out_path.is_absolute():
        out_path = HERE / out_path
    if not actions_path.is_absolute():
        actions_path = HERE / actions_path
    if not cdn_test.is_absolute():
        cdn_test = HERE / cdn_test

    if not visio_path.exists():
        raise SystemExit(f"Visio workbook not found: {visio_path}")
    if not final_path.exists():
        raise SystemExit(f"FINAL workbook not found: {final_path}")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    print(f"Folder: {HERE}")
    print(f"Visio Excel: {visio_path.name}")
    print(f"FINAL Excel: {final_path.name}")
    print(f"CDN test:    {cdn_test}")

    visio_aps = load_visio_rows(visio_path)
    final_by_sheet = load_final_rows(final_path)
    result = compare_all(visio_aps, final_by_sheet)
    result["visio_file"] = str(visio_path)
    result["final_file"] = str(final_path)
    stats, compare_written = write_workbook(out_path, result)
    print(f"Wrote compare workbook: {compare_written}")

    buckets = classify_action_rows(result["all_results"])
    good = buckets["good"]
    apply_rows = buckets["apply"]
    skipped = buckets["skipped"]

    # Also put unpaired Visio names into skipped summary? User asked DNAC-side sheets mainly.
    for ap in result["unpaired_visio"]:
        skipped.append(
            {
                "match": DIFF,
                "final_sheet": "",
                "final_row": "",
                "dnac_ap_name": "",
                "visio_ap_name": ap.get("visio_ap_name", ""),
                "dnac_port": "",
                "visio_port": ap.get("visio_port", ""),
                "port_status": "",
                "recommend_visio_ap_name": "",
                "recommend_visio_port": "",
                "visio_source_file": ap.get("source_file", ""),
                "paired": False,
                "skip_reason": "Visio AP not paired to any FINAL DNAC AP",
            }
        )

    notes: list[str] = []
    events: list[dict] = []
    modified: list[dict] = []
    failed: list[dict] = []

    if args.no_apply:
        notes.append("Visio apply skipped (--no-apply).")
        skipped.extend({**r, "skip_reason": (r.get("skip_reason") or "") + "; --no-apply"} for r in apply_rows)
        apply_rows = []
    elif not apply_rows:
        notes.append("No Visio rows eligible for automatic edit.")
    else:
        prod_roots = _cdn_roots_from_sources([r.get("visio_source_file") or "" for r in apply_rows])
        if not prod_roots:
            prod_roots = [
                p
                for p in (ROOT / "drawings", ROOT / "work" / "CDN", HERE / "CDN" / "CDN")
                if p.exists()
            ]
        print(f"Eligible Visio edits: {len(apply_rows)} row(s)")
        print(f"Production CDN roots: {', '.join(str(p) for p in prod_roots) or '(none)'}")
        modified, failed, seed_notes, events = apply_visio_edits(
            apply_rows,
            cdn_test=cdn_test,
            prod_roots=prod_roots,
            license_path=license_path,
            stamp=stamp,
        )
        notes.extend(seed_notes)
        skipped.extend(failed)

    meta = {
        "stamp": stamp,
        "cdn_test": str(cdn_test),
        "compare_xlsx": str(compare_written),
        "notes": notes,
        "counts": {
            "good": len(good),
            "modified": len(modified),
            "not_modified": len(skipped),
            "eligible": len(apply_rows),
        },
    }
    actions_written = write_actions_workbook(actions_path, good, modified, skipped, meta)
    meta["actions_xlsx"] = str(actions_written)
    json_path, txt_path = write_action_logs(default_log_stem(), events, meta)
    meta["log_json"] = str(json_path)

    print(f"Wrote actions workbook: {actions_written}")
    print(f"Wrote log: {json_path}")
    print(f"Wrote log: {txt_path}")
    print(f"Good (no change): {len(good)}")
    print(f"Modified in Visio: {len(modified)}")
    print(f"Not modified (rules/problems): {len(skipped)}")
    for sheet in COMPARE_SHEETS:
        item = stats[sheet]
        print(
            f"  {sheet}: paired={item['paired']}/{item['dnac_names']} "
            f"all_same={item['all_same']} partial={item['partial']} "
            f"port_exact={item['port_exact']}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
