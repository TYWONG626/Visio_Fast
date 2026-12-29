# -*- coding: utf-8 -*-
"""05 — catalog compared with Visio after step 04.

Step 03 compares the catalog with the Visio text from step 02.
Step 05 compares that same catalog with the Visio text after step 04
and reports the same kind of finding. Each AP is on one sheet.

  Already matched
      03 bucket Aligned with Visio. Name, port, and IP already agree.
      A note marks DNAC, NCE, and LLDP export days that differ.
  Visio updated
      03 bucket Pending to modify, or a soft name/port pair, and step 04
      kept the write. The Visio before and after text differ. Soft name is
      updated only when that option was on and the write stayed.
  Needs a person
      Enable LLDP, and every other 03 bucket. A failed or skipped write
      stays here. Person action is the short job. Why states the reason.

Output
------
  Results/05_Visio_Followup_Report.xlsx
  Results/05_Visio_Followup_Problems.json

Usage
-----
  python 05_visio_followup_report.py --skip-extract

  Set ACCURACY_STRICT=1 to reopen a narrow set of Finished rows that still
  look uncertain (weak Visio link, soft pairing, delete flags, shared IP).
"""

from __future__ import annotations

import json
import os
import re
import sys
import threading
import time
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl import Workbook, load_workbook

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
_LIB = ROOT / "lib"
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))
import accuracy_layer  # noqa: E402
import focus_action  # noqa: E402
import neighbor_context  # noqa: E402
import source_manifest  # noqa: E402
import reader_clarity  # noqa: E402
import status_timeline  # noqa: E402
from progress import emit as _progress_emit, heartbeat  # noqa: E402

import importlib.util

_spec = importlib.util.spec_from_file_location(
    "s05", HERE / "05_detect_spacing_problem.py"
)
s05 = importlib.util.module_from_spec(_spec)
sys.modules["s05"] = s05
_spec.loader.exec_module(s05)

if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))
from common import (  # noqa: E402
    ap_similarity,
    assign_visio_ap_ips,
    classify_reach_state,
    format_sourced_identity,
    grade_visio_ip_for_edit,
    is_lifecycle_tainted,
    normalize_ip,
    sources_present_slug,
    normalize_mac,
    status_split_sides,
    trusted_ap_ip_live,
    visio_ip_auto_ok_flag,
    visio_link_auto_edit_ok,
    visio_pair_detect_only,
)

HF_ALWAYS = set(s05.HF_BUCKETS)
OK_ALIGN = {"ALIGNED", "SWITCH_DIFF_REVIEW", "AUTO_EDIT_READY"}

# Excel default column width scale for this workbook (~75% of prior defaults).
_COL_WIDTH_SCALE = 0.75


def _scale_col_width(width: float) -> int:
    return max(8, round(float(width) * _COL_WIDTH_SCALE))

WRAP = Alignment(wrap_text=True, vertical="top")
WRAP_MID = Alignment(wrap_text=True, vertical="center")

# Same fill means the same set of APs, or a piece of that set.
FILL_BLUE = PatternFill("solid", fgColor="9DC3E6")
FILL_GOLD = PatternFill("solid", fgColor="FFE699")
FILL_PURPLE = PatternFill("solid", fgColor="E2C2E8")
FILL_ORANGE = PatternFill("solid", fgColor="F8CBAD")
FILL_GREEN = PatternFill("solid", fgColor="C6EFCE")
FILL_RED = PatternFill("solid", fgColor="FFC7CE")
FILL_FLAG = PatternFill("solid", fgColor="F8D7C4")
FILL_KEY = {
    "blue": FILL_BLUE,
    "gold": FILL_GOLD,
    "purple": FILL_PURPLE,
    "orange": FILL_ORANGE,
    "green": FILL_GREEN,
    "red": FILL_RED,
    "flag": FILL_FLAG,
}

CODE_FINISHED_MATCH = "Finished — Visio already matched"
CODE_FINISHED_UPDATED = "Finished — Visio text updated"
CODE_NO_NEIGHBOR = "Needs a person — name was updated, no DNAC/LLDP neighbor"
CODE_FAIL_NAME = "Needs a person — name edit did not stay on the file"
CODE_FAIL_PORT = "Needs a person — port edit did not stay on the file"
CODE_FAIL = "Needs a person — Visio edit was refused"
CODE_NOT_APPLIED = "Needs a person — planned rename was not written"
CODE_ADD = "Needs a person — add this AP to Visio"
CODE_UNREACHABLE = "Needs a person — AP is unreachable"
CODE_LLDP = "Needs a person — no DNAC/LLDP neighbor"
CODE_VISIO_ONLY = "Needs a person — on Visio only"
CODE_REVIEW = "Needs a person — already on Visio, AP is unreachable"
CODE_MANUAL_PORT = "Needs a person — type the interface port"
CODE_PORT_DIFF = "Needs a person — Visio port still differs from DNAC"
CODE_FAIL_IP = "IP — update did not stay on Visio"
CODE_IP_DIFF = "IP — Visio differs from trusted; not updated"
CODE_IP_ALIGNED = "IP — aligned with trusted source"
CODE_IP_UPDATED = "IP — updated on Visio"
CODE_IP_NO_TRUSTED = "IP — no trusted address (check DNAC/NCE/LLDP)"
CODE_IP_SOURCES_DIFFER = "Needs a person — DNAC/NCE/LLDP IP differ"
CODE_IP_VISIO_ONLY = "IP — on Visio only (not in DNAC/NCE/LLDP)"
CODE_IP_MISSING_ON_SHAPE = "IP — Visio AP has no address"
CODE_IP_NO_AP_IN_VISIO = "IP — AP not drawn on Visio"
CODE_MISS_CATALOG = "Needs a person — catalog AP was missing from the match list"
CODE_AP_DOWN = "Needs a person — AP not up in any controller"
CODE_SOURCE_CONFLICT = "Needs a person — DNAC/LLDP/NCE disagree on uplink"
CODE_REACH_SPLIT = "Needs a person — one source up, one source down"
CODE_MAC_CONFLICT = "Needs a person — wire MAC differs from controller"
CODE_MAC_VERIFIED = "Confirmed by MAC — wire MAC matches controller"
CODE_IDENTITY_SPLIT = "Needs a person — same name, different IP/MAC"
CODE_SOURCE_IDENTITY = "Needs a person — DNAC/NCE/LLDP MAC, IP, or name differ"
CODE_SAME_IP_VISIO_NAME = "Needs a person — same IP, Visio name differs"
CODE_SAME_SOURCE_DUP = "Needs a person — same name repeated in one source"

# Excel "IP vs trusted source" values (readable for any reader)
IP_ALIGNED = "Aligned with trusted source"
IP_UPDATED = "Updated to trusted source"
IP_NO_IP_ON_SHAPE = "Visio AP has no IP"
IP_NO_AP_IN_VISIO = "No such AP (and IP) in Visio"
IP_VISIO_ONLY = "Visio only — not in DNAC/NCE/LLDP"
IP_NO_TRUSTED = "No trusted IP — check DNAC/NCE/LLDP"
IP_NOT_UPDATED = "Not updated — needs a person"
IP_DID_NOT_STAY = "Update did not stay on Visio"
CODE_MISS_VISIO = "Needs a person — Visio AP was missing from the match list"
CODE_PORT_RANGE = "Needs a person — Visio port is a range for several APs"
CODE_STATUS_SPLIT = "Needs a person — DNAC and NCE status differ"
CODE_SAME_PLACE = "Needs a person — same place, AP number changed"
CODE_DELETE_OLD_DNAC = "Needs a person — delete the old Cisco AP in DNAC"
CODE_SAME_IP_REPLACE = "Needs a person — possible replacement, same IP"
NS_SHARED_IP_LIVE = "Same IP, different AP — likely live / keep"
NS_SHARED_IP_OBSOLETE = "Same IP, different AP — likely obsolete / retire"
NS_SHARED_IP_CONFIRM = (
    "Same IP, different AP — confirm which name is live on-site"
)
NS_SAME_HOSTNAME_KEEP = "Same hostname, different IP — keep Visio on this row"
CODE_NO_AP_IN_NAME = "Needs a person — Visio AP name has no AP number"
CODE_WEAK_LINK = "Needs a person — verify Visio name↔port link"
CODE_PRIOR_CONTRADICTION = (
    "Needs a person — contradicts prior 05 snapshot"
)
CODE_PRIOR_SUBSTANTIVE = (
    "Needs a person — substantive change vs prior 05 snapshot"
)
CODE_MIXED_EXPORT_VERIFY = (
    "Needs a person — mixed export ages; confirm LLDP and neighbors"
)
NS_MIXED_EXPORT = "Confirm neighbors — DNAC/NCE and LLDP from different days"
NS_PRIOR_CONTRADICTION = "Review prior 05 run — contradicts last snapshot"
NS_PRIOR_SUBSTANTIVE = "Review prior 05 run — substantive change"
CODE_REVIEW_AUTO_PORT = (
    "Needs a person — review auto port edit (uncertain Visio link)"
)
CODE_REVIEW_AUTO_SOFT = (
    "Needs a person — review auto soft-pair edit"
)
CODE_STATUS_CHANGED = status_timeline.CODE_STATUS_CHANGED
NS_STATUS_CHANGED = status_timeline.NS_STATUS_CHANGED

# Twin / replacement inventory — a Finished row must not keep these alone.
_TWIN_DELETE_CODES = frozenset(
    {
        CODE_IDENTITY_SPLIT,
        CODE_SAME_SOURCE_DUP,
        CODE_SAME_IP_REPLACE,
        CODE_DELETE_OLD_DNAC,
    }
)

# Outcome tags that describe Visio/IP success. They must not alone force
# "Needs a person" (that bug put almost every aligned AP on Human follow-up).
_STATUS_OK_CODES = frozenset(
    {
        CODE_FINISHED_MATCH,
        CODE_FINISHED_UPDATED,
        CODE_IP_ALIGNED,
        CODE_IP_UPDATED,
        CODE_MAC_VERIFIED,
    }
)

# Strip these prefixes when showing Detail reasons (Status already says Finished/Needs).
_DETAIL_PREFIXES = (
    "Finished — ",
    "Needs a person — ",
    "IP — ",
)


def _detail_reason_phrase(code: str) -> str:
    """Short reason text without Finished/Needs/IP prefixes."""
    text = _s(code)
    for prefix in _DETAIL_PREFIXES:
        if text.startswith(prefix):
            rest = text[len(prefix) :].strip()
            if not rest:
                return ""
            return rest[0].upper() + rest[1:]
    return text


def _format_detail_reasons(issues: list[str]) -> str:
    parts = [_detail_reason_phrase(c) for c in issues if _s(c)]
    return "; ".join(p for p in parts if p)


def _row_issue_codes(row: dict) -> list[str]:
    codes = row.get("_issue_codes")
    if isinstance(codes, (list, tuple)):
        return [c for c in codes if _s(c)]
    blob = _s(row.get("Detail reasons") or row.get("Follow-up code"))
    if not blob:
        return []
    return [p.strip() for p in blob.split(";") if p.strip()]


def _row_has_code(row: dict, code: str) -> bool:
    codes = row.get("_issue_codes")
    if isinstance(codes, (list, tuple)):
        return code in codes
    blob = _s(row.get("Detail reasons") or row.get("Follow-up code"))
    if code in blob:
        return True
    phrase = _detail_reason_phrase(code)
    return bool(phrase) and phrase in blob


def _text_looks_unreachable(text: str) -> bool:
    t = _s(text).casefold()
    if not t:
        return False
    if "unreachable" in t or "offline" in t:
        return True
    # Status word "down" — avoid matching "download".
    return bool(re.search(r"(?i)(?:^|[^a-z])down(?:[^a-z]|$)", t))


def _row_is_unreachable(row: dict) -> bool:
    """True when this AP should not appear on Good / Modified (controller down)."""
    if _row_has_code(row, CODE_UNREACHABLE) or _row_has_code(row, CODE_REVIEW):
        return True
    if _text_looks_unreachable(row.get("Controller status") or ""):
        return True
    if _text_looks_unreachable(row.get("Next step") or ""):
        return True
    reasons = _s(row.get("Detail reasons") or row.get("Follow-up code")).casefold()
    if "unreachable" in reasons:
        return True
    return False


ALL_COLS = [
    "Work verdict",
    "Follow-up code",
    "Status",
    "Next step",
    "Focus action",
    "Automation outcome",
    "Why automation stopped",
    "What to do",
    "Why",
    "Catalog AP name",
    "AP vendor",
    "Switch vendor",
    "IP",
    "Shared IP with",
    "Same name elsewhere",
    "MAC",
    "Visio name before",
    "Visio name after",
    "Name change",
    "Interface port before",
    "Interface port after",
    "Port change",
    "DNAC IP",
    "NCE IP",
    "LLDP IP",
    "Trusted IP",
    "Trusted IP from",
    "How Visio found the IP",
    "May auto-update IP?",
    "Visio IP before",
    "Visio IP after",
    "IP vs trusted source",
    "DNAC/LLDP neighbor from:",
    "Neighbor port",
    "Controller status",
    "Controller status conflict",
    "Status from",
    "Controller export day",
    "DNAC export day",
    "NCE export day",
    "LLDP export day",
    "Mixed export sources",
    "Controller snapshot date",
    "05 run day",
    "Visio drawing date",
    "Neighbor discovery scope",
    "Status vs previous",
    "Status change detail",
    "Report run at",
    "Compared to snapshot",
    "Diff vs previous",
    "Diff vs previous detail",
    "Prior 05 run",
    "Change vs prior 05",
    "Change vs prior 05 detail",
    "Catalog vs prior 05",
    "Catalog vs prior 05 detail",
    "Stale source warning",
    "Where this AP is",
    "Potential delete in",
    "Controller tags",
    "Twin hint",
    "Twin action",
    "Twin conflict",
    "Paired record — All APs row",
    "Visio page",
    "Visio file",
    "Detail reasons",
    "Problems detected",
    "Confidence",
    "Source snapshot",
]

MOD_COLS = [
    "Work verdict",
    "Follow-up code",
    "Read this first",
    "Next step",
    "Focus action",
    "Automation outcome",
    "Why automation stopped",
    "Catalog AP name",
    "AP vendor",
    "Switch vendor",
    "IP",
    "Shared IP with",
    "Same name elsewhere",
    "MAC",
    "Visio name before",
    "Visio name after",
    "Name change",
    "Interface port before",
    "Interface port after",
    "Port change",
    "DNAC IP",
    "NCE IP",
    "LLDP IP",
    "Trusted IP",
    "Trusted IP from",
    "How Visio found the IP",
    "May auto-update IP?",
    "Visio IP before",
    "Visio IP after",
    "IP vs trusted source",
    "What changed",
    "What was not changed",
    "Switch text",
    "Still needs a person",
    "Why it is not finished",
    "What the person should do",
    "DNAC/LLDP neighbor from:",
    "Neighbor port",
    "Controller status",
    "Controller status conflict",
    "Status from",
    "Controller export day",
    "DNAC export day",
    "NCE export day",
    "LLDP export day",
    "Mixed export sources",
    "Controller snapshot date",
    "05 run day",
    "Visio drawing date",
    "Neighbor discovery scope",
    "Status vs previous",
    "Status change detail",
    "Report run at",
    "Compared to snapshot",
    "Diff vs previous",
    "Diff vs previous detail",
    "Prior 05 run",
    "Change vs prior 05",
    "Change vs prior 05 detail",
    "Catalog vs prior 05",
    "Catalog vs prior 05 detail",
    "Stale source warning",
    "Where this AP is",
    "Potential delete in",
    "Controller tags",
    "Twin hint",
    "Twin conflict",
    "Paired record — All APs row",
    "Visio page",
    "Visio file",
    "Detail reasons",
    "Problems detected",
    "Confidence",
    "Source snapshot",
]

FIXUP_AUDIT_COLS = [
    "outcome",
    "dnac_ap_name",
    "visio_ap_name",
    "bucket",
    "visio_problem_types",
    "types_resolved",
    "types_still_open",
    "visio_fix_ap_name",
    "visio_fix_ip",
    "visio_fix_port",
    "04_attempted",
    "04_name_persisted",
    "04_ip_persisted",
    "04_port_persisted",
    "post_visio_name",
    "post_visio_ip",
    "post_visio_port",
    "post_vs_03_targets",
    "field_status",
]

HF_COLS = [
    "Work verdict",
    "Follow-up code",
    "Status",
    "Read this first",
    "Next step",
    "Focus action",
    "Automation outcome",
    "Why automation stopped",
    "What to do",
    "Catalog AP name",
    "Visio name before",
    "Visio name after",
    "Name change",
    "Interface port before",
    "Interface port after",
    "Port change",
    "Neighbor port",
    "Controller snapshot date",
    "Mixed export sources",
    "Trusted IP",
    "Shared IP with",
    "Same name elsewhere",
    "Controller status",
    "Controller status conflict",
    "Potential delete in",
    "Controller tags",
    "Twin hint",
    "Twin action",
    "Paired record — All APs row",
    "Visio page",
    "Visio file",
    "Detail reasons",
    "Status vs previous",
    "Status change detail",
    "Compared to snapshot",
    "Diff vs previous",
    "Diff vs previous detail",
    "Catalog vs prior 05",
    "Catalog vs prior 05 detail",
    "Problems detected",
    "Confidence",
]


def _s(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _flag(value) -> bool:
    return _s(value).casefold() in {"yes", "y", "true", "1"}


def _is_potential_high(row: dict | None) -> bool:
    if not row:
        return False
    if _flag(row.get("potential_high")):
        return True
    tier = _s(row.get("potential_tier")).casefold()
    if tier == "high":
        return True
    kind = _s(row.get("visio_kind") or row.get("kind")).casefold()
    return kind == "potential-ap" and tier in {"", "high"}


def _hostname_has_ap_number(name: str) -> bool:
    """True when the hostname contains an APn token (AP1, AP13, …)."""
    return bool(_place_parts(name)[2])


def _path_hostname_missing_ap_number(*names: str) -> bool:
    """True when a site/floor/closet-style hostname has no APn token."""
    for name in names:
        text = _s(name)
        if not text or "/" not in text:
            continue
        if not _hostname_has_ap_number(text):
            return True
    return False


def _apply_no_ap_name_rule(issues: list[str], story: dict) -> list[str]:
    """Missing APn always needs a person — catalog equality does not finish the row."""
    if not _path_hostname_missing_ap_number(
        story.get("before_name"),
        story.get("name_after"),
        story.get("catalog"),
    ):
        return issues
    drop = {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}
    out = [code for code in issues if code not in drop]
    if CODE_NO_AP_IN_NAME not in out:
        out.insert(0, CODE_NO_AP_IN_NAME)
    return out or [CODE_NO_AP_IN_NAME]


def _status_label_for_report(raw: str) -> str:
    text = _s(raw)
    if not text or text.casefold() in {
        "no such information",
        "n/a",
        "na",
        "none",
        "--",
    }:
        return "(blank)"
    return text


def _status_from_sources(names: list[str]) -> str:
    if not names:
        return ""
    if len(names) == 1:
        return names[0]
    if len(names) == 2:
        return f"{names[0]} and {names[1]}"
    return ", ".join(names[:-1]) + f", and {names[-1]}"


def _sources_present_list(
    catalog: dict | None, align: dict | None = None
) -> list[str]:
    """Inventory sources that belong to this catalog row (catalog wins over align bleed)."""
    cat = catalog or {}
    al = align or {}
    parts: list[str] = []
    sp = _s(cat.get("sources_present") or cat.get("ap_sources"))
    if sp:
        for token in re.split(r"[^A-Za-z]+", sp.upper()):
            if token in {"DNAC", "NCE", "LLDP"} and token not in parts:
                parts.append(token)
        if parts:
            return parts
    if cat.get("ap_name") or any(_s(cat.get(flag)) for flag in ("in_DNAC", "in_NCE", "in_LLDP")):
        for flag, label in (("in_DNAC", "DNAC"), ("in_NCE", "NCE"), ("in_LLDP", "LLDP")):
            if _flag(cat.get(flag)) and label not in parts:
                parts.append(label)
        if parts:
            return parts
        if _s(cat.get("sources_present") or cat.get("ap_sources")):
            return []
    sp = _s(al.get("ap_sources"))
    if sp:
        for token in re.split(r"[^A-Za-z]+", sp.upper()):
            if token in {"DNAC", "NCE", "LLDP"} and token not in parts:
                parts.append(token)
        if parts:
            return parts
    for flag, label in (("in_DNAC", "DNAC"), ("in_NCE", "NCE"), ("in_LLDP", "LLDP")):
        if _flag(al.get(flag)) and label not in parts:
            parts.append(label)
    return parts


def _delete_source_label(catalog: dict | None, align: dict | None = None) -> str:
    """DNAC or NCE when this row is a single-source delete candidate (not LLDP)."""
    for src in _sources_present_list(catalog, align):
        if src in {"DNAC", "NCE"}:
            return src
    return ""


def _controller_status_is_up(text: str) -> bool:
    """True when every listed status word is up (no Unreachable/Offline side)."""
    raw = _s(text)
    if not raw:
        return False
    states: list[str] = []
    for part in raw.split(","):
        word = re.sub(r"\s*\([^)]*\)\s*", "", part).strip()
        if not word:
            continue
        states.append(classify_reach_state(word))
    if not states:
        return False
    if any(state == "down" for state in states):
        return False
    return any(state == "up" for state in states)


def _controller_status_has_up_down_split(text: str) -> bool:
    """True when multi-source Controller status lists at least one up and one down."""
    raw = _s(text)
    if not raw or "," not in raw:
        return False
    states: list[str] = []
    for part in raw.split(","):
        word = re.sub(r"\s*\([^)]*\)\s*", "", part).strip()
        if not word:
            continue
        states.append(classify_reach_state(word))
    if len(states) < 2:
        return False
    return any(s == "up" for s in states) and any(s == "down" for s in states)


def _potential_delete_mark(
    story: dict | None,
    catalog: dict | None,
    align: dict | None,
    issues: list[str],
    bucket: str = "",
) -> str:
    """Blank, Yes (DNAC|NCE), or Review (source) for stale / duplicate twins.

    Down/unreachable rows get Yes. Still-Up duplicates with twin delete codes get
    Review — the row stays open until a person retires the extra record.
    """
    ctrl_status, _ctrl_src = _controller_status_fields(align, catalog)
    ctrl_up = _controller_status_is_up(ctrl_status)
    delete_codes = _TWIN_DELETE_CODES
    if not any(_s(c) in delete_codes for c in issues):
        return ""
    id_class = _s(
        (catalog or {}).get("identity_class")
        or (align or {}).get("identity_class")
        or (story or {}).get("identity_class")
    )
    if ctrl_up:
        src = _delete_source_label(catalog, align) or "DNAC"
        if CODE_SAME_SOURCE_DUP in issues or CODE_IDENTITY_SPLIT in issues:
            if CODE_IDENTITY_SPLIT in issues and id_class in {
                "split_out_name_ip_mac_conflict",
                "same_source_name_conflict",
            }:
                return f"Review ({src})"
            if CODE_SAME_SOURCE_DUP in issues:
                return f"Review ({src})"
        return ""
    if CODE_DELETE_OLD_DNAC in issues:
        return "Yes (DNAC)"
    if CODE_SAME_SOURCE_DUP in issues:
        src = _delete_source_label(catalog, align) or "DNAC"
        return f"Yes ({src})"
    if CODE_IDENTITY_SPLIT in issues:
        src = _delete_source_label(catalog, align) or "DNAC"
        if bucket == "IDENTITY_SPLIT_REVIEW" or id_class in {
            "split_out_name_ip_mac_conflict",
            "same_source_name_conflict",
        }:
            return f"Yes ({src})"
        return ""
    if CODE_SAME_IP_REPLACE in issues:
        info = (story or {}).get("same_ip_replace") or {}
        catalog_name = _s((story or {}).get("catalog")).casefold()
        down_name = _s(info.get("down_name")).casefold()
        if catalog_name and catalog_name == down_name:
            src = _delete_source_label(catalog, align) or "DNAC"
            return f"Yes ({src})"
    return ""


def _per_source_controller_statuses(
    align: dict | None, catalog: dict | None
) -> tuple[list[str], list[str]]:
    """Each catalog source that has this AP → (display parts, source names)."""
    cat = catalog or {}
    al = align or {}
    parts: list[str] = []
    names: list[str] = []
    for src in _sources_present_list(cat, al):
        if src == "DNAC":
            dnac_st = _s(
                cat.get("DNAC_status")
                or al.get("DNAC_status")
                or al.get("DNAC_reachability")
            )
            parts.append(f"{_status_label_for_report(dnac_st)} (DNAC)")
            names.append("DNAC")
        elif src == "NCE":
            nce_st = _s(
                cat.get("NCE_status")
                or al.get("NCE_status")
                or al.get("NCE_reachability")
            )
            parts.append(f"{_status_label_for_report(nce_st)} (NCE)")
            names.append("NCE")
        elif src == "LLDP":
            lldp_st = _s(
                cat.get("LLDP_status")
                or al.get("LLDP_status")
                or al.get("LLDP_reachability")
            )
            parts.append(f"{_status_label_for_report(lldp_st)} (LLDP)")
            names.append("LLDP")
    return parts, names


def _source_reach_raw(
    align: dict | None, catalog: dict | None, src: str
) -> str:
    cat = catalog or {}
    al = align or {}
    if src == "DNAC":
        return _s(
            cat.get("DNAC_status")
            or al.get("DNAC_status")
            or al.get("DNAC_reachability")
        )
    if src == "NCE":
        return _s(
            cat.get("NCE_status")
            or al.get("NCE_status")
            or al.get("NCE_reachability")
        )
    return _s(
        cat.get("LLDP_status")
        or al.get("LLDP_status")
        or al.get("LLDP_reachability")
    )


def _controller_status_contradiction_view(
    align: dict | None, catalog: dict | None
) -> dict | None:
    """When two or more catalog sources on this row disagree up vs down."""
    cat = catalog or {}
    al = align or {}
    parts, names = _per_source_controller_statuses(al, cat)
    if len(names) < 2:
        return None
    states = {
        src: classify_reach_state(_source_reach_raw(al, cat, src)) for src in names
    }
    ups = [src for src in names if states.get(src) == "up"]
    downs = [src for src in names if states.get(src) == "down"]
    if not ups or not downs:
        return None
    split = _status_split_view(align, catalog)
    up_side = (split or {}).get("up_side") or (ups[0] if len(ups) == 1 else ", ".join(ups))
    down_side = (split or {}).get("down_side") or (
        downs[0] if len(downs) == 1 else ", ".join(downs)
    )
    return {
        "summary": ", ".join(parts),
        "up_sources": ups,
        "down_sources": downs,
        "up_side": up_side,
        "down_side": down_side,
        "status_split": split,
    }


def _controller_status_conflict_label(view: dict | None) -> str:
    return _s((view or {}).get("summary"))


def _apply_controller_status_contradiction_issues(
    story: dict, issues: list[str]
) -> None:
    if not story.get("controller_status_conflict"):
        return
    if CODE_REACH_SPLIT not in issues:
        issues.insert(0, CODE_REACH_SPLIT)
    issues[:] = [c for c in issues if c != CODE_STATUS_SPLIT]


def _all_catalog_sources_down(align: dict | None, catalog: dict | None) -> bool:
    """True when no catalog source carrying this AP reports it up, and at
    least one source explicitly reports it down.

    Uses the same per-source fields as the Controller status column. A source
    whose status is blank/unknown does not count as up, but on its own is not
    enough — something must actually say Unreachable / Offline /
    Non-registered. Any source reporting up → False.
    """
    cat = catalog or {}
    al = align or {}
    any_present = False
    any_down = False
    source_fields = {
        "DNAC": ("DNAC_status", "DNAC_reachability"),
        "NCE": ("NCE_status", "NCE_reachability"),
        "LLDP": ("LLDP_status", "LLDP_reachability"),
    }
    for src in _sources_present_list(cat, al):
        fields = source_fields[src]
        any_present = True
        raw = ""
        for field in fields:
            raw = _s(cat.get(field) or al.get(field))
            if raw:
                break
        state = classify_reach_state(raw)
        if state == "up":
            return False
        if state == "down":
            any_down = True
    return any_present and any_down


def _controller_status_fields(
    align: dict | None, catalog: dict | None
) -> tuple[str, str]:
    """Return (controller status text, status source) for the report.

    When the AP is in two or more of DNAC / NCE / LLDP, list every source's
    raw status (aligned or not). Visio is never a status source.

    When only one catalog source is present, keep the single chosen reachability
    word. When status is blank/unknown but the AP is known and there is no
    trusted uplink port, show "CDP/LLDP neighbor missing".
    """
    cat = catalog or {}
    al = align or {}
    multi_parts, multi_names = _per_source_controller_statuses(al, cat)
    if len(multi_names) >= 2:
        return ", ".join(multi_parts), _status_from_sources(multi_names)

    sources = _sources_present_list(cat, al)
    if len(sources) == 1:
        src = sources[0]
        if src == "DNAC":
            status = _s(
                cat.get("DNAC_status")
                or al.get("DNAC_status")
                or al.get("DNAC_reachability")
            )
        elif src == "NCE":
            status = _s(
                cat.get("NCE_status")
                or al.get("NCE_status")
                or al.get("NCE_reachability")
            )
        else:
            status = _s(
                cat.get("LLDP_status")
                or al.get("LLDP_status")
                or al.get("LLDP_reachability")
            )
        status = _status_label_for_report(status) if status else status
        source = src
    else:
        status = _s(
            al.get("controller_status")
            or al.get("reachability")
            or cat.get("reachability")
            or cat.get("controller_status")
        )
        source = _s(
            al.get("controller_status_source")
            or al.get("status_source")
            or cat.get("status_source")
            or cat.get("status_from")
        )
    blank = (not status) or status.casefold() in {
        "no such information",
        "n/a",
        "na",
        "none",
        "--",
    }
    in_any = bool(sources)
    has_uplink = _real_port(
        _s(al.get("dnac_port") or cat.get("trusted_port") or cat.get("dnac_port"))
    )
    if blank and in_any and not has_uplink:
        status = "CDP/LLDP neighbor missing"
        if not source and sources:
            source = sources[0]
        elif not source:
            if "LLDP" in sources:
                source = "LLDP"
            elif "NCE" in sources:
                source = "NCE"
            elif "DNAC" in sources:
                source = "DNAC"
    return status, source


def _on(value) -> bool:
    text = _s(value).casefold()
    if text in {"", "no", "n", "false", "0", "none"}:
        return False
    return True


def _flat(text: str) -> str:
    return " ".join(str(text or "").replace("\r", "\n").split())


def _hostname_from_label(text: str) -> str:
    raw = str(text or "")
    parts = re.split(r"[\r\n]+", raw)
    for part in parts:
        if re.search(r"(?i)AP\d", part or ""):
            return _flat(part)
    if parts and _s(parts[0]):
        return _flat(parts[0])
    return _flat(raw)


def _real_port(text: str) -> bool:
    raw = _s(text)
    if not raw:
        return False
    compact = re.sub(r"\s+", "", raw).casefold()
    if compact in {
        "gigabitethernet0",
        "gigabitethernet0/0",
        "n/a",
        "na",
        "none",
        "-",
        "null",
    }:
        return False
    return bool(re.search(r"\d", compact))


def _norm(ml, name: str) -> str:
    text = _s(name)
    if not text:
        return ""
    try:
        return _s(ml.normalize_name(text)).casefold()
    except Exception:
        return text.casefold()


def _port_key(ml, port: str) -> str:
    if not _real_port(port):
        return ""
    try:
        short, nums = ml.parse_port(port)
        if nums:
            return f"{_s(short).casefold()}:{nums}"
    except Exception:
        pass
    return re.sub(r"\s+", "", _s(port)).casefold()


def _file_name(value: str) -> str:
    text = _s(value)
    if not text:
        return ""
    return Path(text).name


def _visio_name(row: dict | None) -> str:
    if not row:
        return ""
    return _s(
        row.get("visio_ap_name")
        or row.get("nearest_visio_ap_name")
        or row.get("ap_name")
    )


def _load_table(path: Path, sheet_name: str) -> list[dict]:
    if not path.is_file():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet_name not in wb.sheetnames:
        wb.close()
        return []
    rows = list(wb[sheet_name].iter_rows(values_only=True))
    wb.close()
    header_i = None
    headers = None
    markers = {"dnac_ap_name", "action_bucket", "alignment_bucket", "ap_name"}
    for i, row in enumerate(rows[:12]):
        vals = [_s(c) for c in row]
        if markers.intersection(vals):
            headers = vals
            header_i = i
            break
    if headers is None:
        return []
    out = []
    for row in rows[header_i + 1 :]:
        if not row or all(c is None or _s(c) == "" for c in row):
            continue
        item = {}
        for h, v in zip(headers, row):
            if h:
                item[h] = v
        out.append(item)
    return out


def _blank_edit() -> dict:
    return {
        "name_before": "",
        "name_attempted": "",
        "name_persisted": None,
        "port_before": "",
        "port_attempted": "",
        "port_persisted": None,
        "ip_before": "",
        "ip_attempted": "",
        "ip_persisted": None,
        "refused": "",
        "row_visio": "",
        "shape_names": [],
    }


def _shape_ap_names(text: str) -> list[str]:
    """Hostnames written on one Visio shape. Ignores a path split onto two lines."""
    found: list[str] = []
    seen: set[str] = set()
    for part in re.split(r"[\r\n]+", str(text or "")):
        line = _flat(part)
        if not re.search(r"(?i)\bAP\d", line):
            continue
        if re.search(r"(?i)^>?\s*port\b", line):
            continue
        if "/" not in line and "_" not in line and "-" not in line:
            continue
        key = line.casefold()
        if key in seen:
            continue
        seen.add(key)
        found.append(line)
    return found


def load_edit_log(results_dir: Path) -> dict[str, dict]:
    """Map hostname → what step 04 actually kept on the Visio file."""
    from apply_visio_04_core import resolve_visio_update_log_json

    path = resolve_visio_update_log_json(results_dir)
    if not path or not path.is_file():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    events = payload.get("events") if isinstance(payload, dict) else payload
    if not isinstance(events, list):
        return {}

    by: dict[str, dict] = {}

    def slot(*names: str) -> dict:
        info = None
        keys: list[str] = []
        for name in names:
            key = _s(name).casefold()
            if not key:
                continue
            keys.append(key)
            if info is None and key in by:
                info = by[key]
        if info is None:
            info = _blank_edit()
        for key in keys:
            by.setdefault(key, info)
        return info

    def _set_persisted(info: dict, field: str, persisted: bool) -> None:
        cur = info.get(field)
        if persisted:
            info[field] = True
        elif cur is not True:
            info[field] = False

    for ev in events:
        action = _s(ev.get("action"))
        if action not in {"modify", "error"}:
            continue
        dnac = _s(ev.get("dnac_ap_name"))
        vis = _s(ev.get("visio_ap_name") or ev.get("ap"))
        # Index only this event's own AP. A shared shape lists other AP
        # names in the text; those must not inherit this edit.
        info = slot(dnac, vis)
        if vis and not info.get("row_visio"):
            info["row_visio"] = vis
        changes = ev.get("changes") or []
        if action == "error" and not changes:
            info["refused"] = _flat(
                _s(ev.get("error") or ev.get("reason"))
            ) or info["refused"]
            continue
        for ch in changes:
            field = _s(ch.get("field"))
            persisted = ch.get("verified_on_disk")
            if persisted is None:
                persisted = action == "modify"
            persisted = bool(persisted)
            if field == "ap_name":
                attempted = _s(ch.get("requested_ap")) or dnac
                if not attempted:
                    attempted = _hostname_from_label(str(ch.get("new") or ""))
                if attempted:
                    info["name_attempted"] = attempted
                names = _shape_ap_names(
                    str(ch.get("old") or "") + "\n" + str(ch.get("new") or "")
                )
                if len(names) > len(info.get("shape_names") or []):
                    info["shape_names"] = names
                _set_persisted(info, "name_persisted", persisted)
            elif field == "port":
                before_p = _s(ch.get("old_port"))
                attempted_p = _s(ch.get("new_port"))
                if before_p and not info["port_before"]:
                    info["port_before"] = before_p
                if attempted_p:
                    info["port_attempted"] = attempted_p
                _set_persisted(info, "port_persisted", persisted)
            elif field == "ip":
                before_ip = _s(ch.get("old_ip"))
                attempted_ip = _s(ch.get("new_ip"))
                if before_ip and not info["ip_before"]:
                    info["ip_before"] = before_ip
                if attempted_ip:
                    info["ip_attempted"] = attempted_ip
                _set_persisted(info, "ip_persisted", persisted)
    return by


def _find_edit(edits: dict[str, dict], *names: str) -> dict:
    for name in names:
        key = _s(name).casefold()
        if key and key in edits:
            return edits[key]
    return _blank_edit()


def _align_row_is_stale_review(align: dict | None) -> bool:
    """Stale / duplicate catalog twin — must not own the Visio shape."""
    if not align:
        return False
    bucket = _s(align.get("alignment_bucket"))
    if bucket in {
        "SAME_SOURCE_DUP_REVIEW",
        "IDENTITY_SPLIT_REVIEW",
        "DO_NOT_ADD_UNREACHABLE",
    }:
        return True
    return _prefer_catalog(align) == "stale"


def _is_soft_path_align(align: dict | None) -> bool:
    """Catalog row soft-paired to a Visio near-miss (Path A), not hard >=4/5."""
    al = align or {}
    if _flag(al.get("soft_hint")) or _flag(al.get("soft_port_hint")):
        return True
    if _s(al.get("soft_path")).upper() == "A":
        return True
    vm = _s(al.get("visio_pair_method")).lower()
    if vm.startswith("soft_path"):
        return True
    if _visio_name(al) and not _flag(al.get("paired")) and (
        _s(al.get("nearest_visio_ap_name")) or vm == "soft_path_a"
    ):
        return bool(_s(al.get("nearest_visio_ap_name")))
    return False


def _row_visio_owner(
    align: dict | None,
    catalog: dict | None,
    *,
    bucket: str = "",
    soft_report: bool = False,
) -> bool:
    """Live twin that should carry Visio (DNAC+LLDP/NCE), not DNAC-only stale."""
    if _align_row_is_stale_review(align):
        return False
    al = align or {}
    if soft_report and _is_soft_path_align(al) and _visio_name(al):
        return True
    # Alignment pairing beats catalog lookup (twins share a hostname).
    if _flag(al.get("paired")) or _s(al.get("visio_ap_name")):
        return True
    cat = catalog or {}
    if _flag(al.get("in_LLDP")) or _flag(cat.get("in_LLDP")):
        if not _catalog_hit_is_stale(cat):
            return True
    ap_src = _s(al.get("ap_sources") or cat.get("sources_present")).upper()
    if "LLDP" in ap_src and ("DNAC" in ap_src or "NCE" in ap_src):
        if not (cat and _catalog_hit_is_stale(cat) and bucket in {
            "SAME_SOURCE_DUP_REVIEW",
            "IDENTITY_SPLIT_REVIEW",
        }):
            return True
    if bucket in {"ALIGNED", "AUTO_EDIT_READY", "SWITCH_DIFF_REVIEW"}:
        return True
    if catalog and _catalog_hit_is_stale(catalog):
        src = _catalog_sources(catalog)
        if src <= {"DNAC"} or (src <= {"DNAC", "NCE"} and "LLDP" not in src):
            return False
    return False


def _strip_visio_from_row(row: dict) -> None:
    where = _s(row.get("Where this AP is"))
    parts = [p.strip() for p in where.split(",") if p.strip() and p.strip() != "Visio"]
    row["Where this AP is"] = ", ".join(parts)
    for col in (
        "Visio name before",
        "Visio name after",
        "Visio page",
        "Visio file",
        "Visio IP before",
        "Visio IP after",
        "Name change",
        "Interface port before",
        "Interface port after",
        "Port change",
    ):
        if col in row:
            row[col] = ""
    # This row does not own the shape, so a leftover "Changed" is a false Visio edit.
    row["Name change"] = ""
    row["Port change"] = ""
    changed = _s(row.get("What changed"))
    if changed and (
        "AP name was changed" in changed
        or "interface port was changed" in changed.casefold()
    ):
        row["What changed"] = ""
    visio_edit_codes = {
        CODE_NO_NEIGHBOR,
        CODE_FINISHED_MATCH,
        CODE_FINISHED_UPDATED,
        CODE_FAIL_NAME,
        CODE_FAIL_PORT,
        CODE_FAIL_IP,
    }
    codes = [c for c in (row.get("_issue_codes") or []) if c not in visio_edit_codes]
    if codes != list(row.get("_issue_codes") or []):
        row["_issue_codes"] = codes
        row["Detail reasons"] = _format_detail_reasons(codes)


def _stamp_visio_on_rows(rows: list[dict], vis_by_fold: dict[str, dict]) -> None:
    """Stamp Visio fields only on the row that owns the shape (live DNAC+LLDP twin)."""
    for row in rows:
        if _controller_status_is_up(_s(row.get("Controller status"))):
            row["Potential delete in"] = ""
        if row.get("_visio_owner") is False:
            _strip_visio_from_row(row)
            continue
        if row.get("_visio_owner") is not True:
            continue
        if row.get("_soft") == "yes":
            name = _s(row.get("Visio name before") or row.get("Catalog AP name"))
        else:
            name = _s(row.get("Catalog AP name") or row.get("Visio name before"))
        vis = vis_by_fold.get(name.casefold()) if name else None
        if not vis:
            continue
        where = _s(row.get("Where this AP is"))
        parts = [part.strip() for part in where.split(",") if part.strip()]
        if "Visio" not in parts:
            parts.append("Visio")
            row["Where this AP is"] = ", ".join(parts)
        if not _s(row.get("Visio page")):
            row["Visio page"] = _s(vis.get("page") or vis.get("visio_page"))
        if not _s(row.get("Visio file")):
            row["Visio file"] = _file_name(
                _s(vis.get("source_file") or vis.get("visio_source_file"))
            )
        if not _s(row.get("Visio name before")) and not _s(row.get("Visio name after")):
            row["Visio name before"] = _visio_name(vis) or name


def _row_is_on_visio(row: dict) -> bool:
    if row.get("_visio_owner") is False:
        return False
    if "Visio" in _where_parts(row):
        return True
    return row.get("_visio_owner") is True and bool(
        _s(row.get("Visio name before")) or _s(row.get("Visio page"))
    )


def _lookup_visio_shape(row: dict, vis_by_fold: dict[str, dict]) -> dict | None:
    for name in (
        _s(row.get("Visio name before")),
        _s(row.get("Catalog AP name")),
        _s(row.get("Visio name after")),
    ):
        hit = vis_by_fold.get(name.casefold()) if name else None
        if hit:
            return hit
    return None


def _sync_visio_compare(rows: list[dict], vis_by_fold: dict[str, dict]) -> None:
    """Name/port/IP compare columns follow whether this row owns a Visio shape.

    A catalog row with no drawing must not say the Visio name or port was
    "Not changed". A row that does own a shape shows before and after, including
    when the text was left as drawn.
    """
    for row in rows:
        if not _row_is_on_visio(row):
            row["Name change"] = ""
            row["Port change"] = ""
            row["Visio name before"] = ""
            row["Visio name after"] = ""
            row["Interface port before"] = ""
            row["Interface port after"] = ""
            row["Visio IP before"] = ""
            row["Visio IP after"] = ""
            continue
        vis = _lookup_visio_shape(row, vis_by_fold) or {}
        before_name = _s(row.get("Visio name before")) or _visio_name(vis)
        after_name = _s(row.get("Visio name after"))
        name_change = _s(row.get("Name change"))
        if before_name and not after_name and name_change != "Changed":
            row["Visio name before"] = before_name
            row["Visio name after"] = before_name
            row["Name change"] = "Not changed"
        elif before_name and not _s(row.get("Visio name before")):
            row["Visio name before"] = before_name
        before_port = _s(row.get("Interface port before")) or _s(
            vis.get("visio_port") or vis.get("port")
        )
        after_port = _s(row.get("Interface port after"))
        port_change = _s(row.get("Port change"))
        if before_port and not after_port and port_change != "Changed":
            row["Interface port before"] = before_port
            row["Interface port after"] = before_port
            row["Port change"] = "Not changed"
        elif before_port and not _s(row.get("Interface port before")):
            row["Interface port before"] = before_port
        vis_ip = normalize_ip(_s(vis.get("visio_ip") or vis.get("ip")))
        trusted = normalize_ip(_s(row.get("Trusted IP")))
        ip_vs = _s(row.get("IP vs trusted source"))
        if vis_ip and not _s(row.get("Visio IP before")):
            row["Visio IP before"] = vis_ip
        if vis_ip and ip_vs in {"", IP_NO_AP_IN_VISIO, IP_NO_IP_ON_SHAPE}:
            row["Visio IP before"] = vis_ip
            row["Visio IP after"] = vis_ip
            if trusted and vis_ip == trusted:
                row["IP vs trusted source"] = IP_ALIGNED
            elif trusted:
                row["IP vs trusted source"] = IP_NOT_UPDATED
            else:
                row["IP vs trusted source"] = IP_VISIO_ONLY
            how = _s(row.get("How Visio found the IP"))
            if not how or how == _human_ip_grade("none"):
                row["How Visio found the IP"] = _human_ip_grade(
                    _s(vis.get("visio_ip_grade")) or "high"
                )
        elif not vis_ip and ip_vs == IP_NO_AP_IN_VISIO:
            row["IP vs trusted source"] = IP_NO_IP_ON_SHAPE
            row["How Visio found the IP"] = _human_ip_grade("none")
        codes = list(row.get("_issue_codes") or [])
        if vis_ip:
            codes = [c for c in codes if c != CODE_IP_NO_AP_IN_VISIO]
            if trusted and vis_ip == trusted and CODE_IP_ALIGNED not in codes:
                codes.append(CODE_IP_ALIGNED)
        elif CODE_IP_NO_AP_IN_VISIO in codes:
            codes = [
                CODE_IP_MISSING_ON_SHAPE if c == CODE_IP_NO_AP_IN_VISIO else c
                for c in codes
            ]
        if codes != list(row.get("_issue_codes") or []):
            row["_issue_codes"] = codes
            row["Detail reasons"] = _format_detail_reasons(codes)
        if (
            _s(row.get("Next step")) == "Add this AP on Visio"
            and not any(
                _s(c) in {CODE_ADD, CODE_MISS_CATALOG, CODE_IP_NO_AP_IN_VISIO}
                for c in codes
            )
        ):
            row["Next step"] = _short_next_step(
                _s(row.get("Status")) or "Needs a person", codes, {}
            )


def _visio_twin_priority_score(row: dict) -> int:
    """Higher = should own the one Visio shape for this hostname."""
    where = _s(row.get("Where this AP is")).upper()
    score = 0
    if "LLDP" in where:
        score += 40
    if "NCE" in where:
        score += 25
    if "DNAC" in where and "LLDP" not in where and "NCE" not in where:
        score -= 50
    if _s(row.get("Visio name before")) or _s(row.get("Visio page")):
        score += 10
    if _row_has_code(row, CODE_FINISHED_MATCH) or _row_has_code(
        row, CODE_FINISHED_UPDATED
    ):
        score += 5
    if _row_has_code(row, CODE_SAME_SOURCE_DUP):
        score -= 60
    return score


def _fix_same_name_visio_owners(decided: dict[tuple, dict]) -> None:
    """One Visio shape per hostname — prefer DNAC+LLDP (or NCE+LLDP) over DNAC-only."""
    by_name: dict[str, list[tuple]] = defaultdict(list)
    for key, row in decided.items():
        name = _s(row.get("Catalog AP name")).casefold()
        if name:
            by_name[name].append((key, row))
    for _name, items in by_name.items():
        if len(items) < 2:
            continue
        owner_key, owner_row = max(items, key=lambda kr: _visio_twin_priority_score(kr[1]))
        owner_row["_visio_owner"] = True
        for key, row in items:
            if key == owner_key:
                continue
            row["_visio_owner"] = False
            _strip_visio_from_row(row)
            finished = _row_has_code(row, CODE_FINISHED_MATCH) or _row_has_code(
                row, CODE_FINISHED_UPDATED
            )
            if finished:
                codes = _strip_finished_codes(list(row.get("_issue_codes") or []))
                where = _s(row.get("Where this AP is"))
                if "LLDP" not in where and "NCE" not in where and "DNAC" in where:
                    if CODE_SAME_SOURCE_DUP not in codes:
                        codes.insert(0, CODE_SAME_SOURCE_DUP)
                elif CODE_IDENTITY_SPLIT not in codes and CODE_SAME_SOURCE_DUP not in codes:
                    codes.insert(0, CODE_IDENTITY_SPLIT)
                row["_issue_codes"] = codes
                row["Detail reasons"] = _format_detail_reasons(codes)
                row["Status"] = "Needs a person"
                row["_needs"] = True
                row["Still needs a person"] = "Yes"
                row["Read this first"] = (
                    "Not finished. This catalog row is not the Visio owner for this hostname."
                )
                row["Next step"] = _short_next_step("Needs a person", codes, {})


def _where_parts(row: dict) -> set[str]:
    return {p.strip() for p in _s(row.get("Where this AP is")).split(",") if p.strip()}


def _split_controller_tag_tokens(raw: str) -> list[str]:
    if not raw:
        return []
    return [p.strip() for p in re.split(r"[,;|]+", raw) if p.strip()]


def _tag_token_key(token: str) -> str:
    return _s(token).casefold()


def _tag_token_display(token: str) -> str:
    key = _tag_token_key(token)
    if re.search(r"(?i)\bdecom(?:mission(?:ed)?)?\b", key):
        return "decom"
    if "under maintenance" in key or "under_maintenance" in key:
        return "under maintenance"
    if re.search(r"(?i)\btest(?:ing)?\b", key):
        return "test"
    return _s(token)


def _nce_inferred_tag_tokens(ap_name: str) -> list[str]:
    name = _s(ap_name)
    if not name:
        return []
    low = name.casefold()
    tokens: list[str] = []
    if "under maintenance" in low or "under_maintenance" in low:
        tokens.append("under maintenance")
    if re.search(r"(?i)\bdecom(?:mission(?:ed)?)?\b|\(\s*decom|\(\s*old\s*\)|discom", low):
        tokens.append("decom")
    if re.search(r"(?i)\btest(?:ing)?\b", low):
        tokens.append("test")
    if not tokens and is_lifecycle_tainted("", name):
        tokens.append("decom")
    dedup: dict[str, str] = {}
    for t in tokens:
        dedup[_tag_token_key(t)] = _tag_token_display(t)
    return list(dedup.values())


def _sources_for_tags(
    catalog: dict | None, align: dict | None, where: str
) -> set[str]:
    parts = {p for p in _where_parts({"Where this AP is": where}) if p in {"DNAC", "NCE", "LLDP"}}
    if not parts:
        hit = catalog or align or {}
        parts = _catalog_sources(hit)
    return {p for p in parts if p in {"DNAC", "NCE", "LLDP"}}


def _format_controller_tags(
    catalog: dict | None, align: dict | None, where: str
) -> str:
    """Per catalog identity: ``decom (DNAC)`` or ``decom (DNAC, NCE)`` — never sibling bleed."""
    hit = catalog or align or {}
    sources = _sources_for_tags(catalog, align, where)
    if not sources:
        return ""
    name = _s(hit.get("ap_name") or hit.get("dnac_ap_name"))
    grouped: dict[str, tuple[str, set[str]]] = {}

    def add(tag: str, source: str) -> None:
        tok = _s(tag)
        if not tok or source not in sources:
            return
        key = _tag_token_key(tok)
        disp = _tag_token_display(tok)
        entry = grouped.get(key)
        if entry is None:
            grouped[key] = (disp, {source})
        else:
            grouped[key][1].add(source)

    if "DNAC" in sources:
        raw = _s(hit.get("DNAC_tags"))
        if not raw and catalog and align:
            raw = _s(catalog.get("DNAC_tags") or align.get("DNAC_tags"))
        for tok in _split_controller_tag_tokens(raw):
            add(tok, "DNAC")
    if "NCE" in sources:
        raw = _s(hit.get("NCE_tags"))
        for tok in _split_controller_tag_tokens(raw):
            add(tok, "NCE")
        if _flag(hit.get("NCE_lifecycle_tainted")):
            for tok in _nce_inferred_tag_tokens(name):
                add(tok, "NCE")
        elif not raw and is_lifecycle_tainted("", name):
            for tok in _nce_inferred_tag_tokens(name):
                add(tok, "NCE")
    # LLDP has no controller tags in extract today — omit when empty.

    if not grouped:
        return ""
    order = sorted(grouped.items(), key=lambda kv: kv[1][0].casefold())
    parts_out: list[str] = []
    for _key, (disp, srcs) in order:
        parts_out.append(f"{disp} ({', '.join(sorted(srcs))})")
    return ", ".join(parts_out)


def _twin_identity_conflict_kind(group: list[dict]) -> str:
    """Same AP hostname only — not same-IP / different-name replacement rows."""
    ips: set[str] = set()
    macs: set[str] = set()
    for row in group:
        ip = normalize_ip(_s(row.get("IP")))
        if ip:
            ips.add(ip)
        mac = normalize_mac(_s(row.get("MAC")))
        if mac:
            macs.add(mac)
    ip_diff = len(ips) > 1
    mac_diff = len(macs) > 1
    if ip_diff and mac_diff:
        return "IP and MAC"
    if ip_diff:
        return "IP"
    if mac_diff:
        return "MAC"
    return ""


def _same_name_diff_phrase(kind: str) -> str:
    if kind == "IP":
        return "different IP"
    if kind == "MAC":
        return "different MAC"
    if kind == "IP and MAC":
        return "different IP and MAC"
    return "different IP/MAC"


def _patch_next_step_diff_phrase(step: str, kind: str) -> str:
    if not kind or not step:
        return step
    phrase = _same_name_diff_phrase(kind)
    if phrase == "different IP/MAC":
        return step
    return step.replace("different IP/MAC", phrase)


def _twin_hint(row: dict, group: list[dict], kind: str) -> str:
    if not kind or len(group) < 2:
        return ""
    parts = _where_parts(row)
    name = _s(row.get("Catalog AP name"))
    any_visio = any("Visio" in _where_parts(r) for r in group)
    tags = _s(row.get("Controller tags"))
    tag_note = f"; see Controller tags ({tags})" if tags else ""
    if "Visio" in parts:
        return f"Pair: live row — has Visio ({kind} differs vs sibling){tag_note}"
    if any_visio and (parts <= {"DNAC"} or parts <= {"NCE"}):
        src = "DNAC" if "DNAC" in parts else "NCE"
        return f"Pair: stale {src} duplicate ({kind} differs){tag_note}"
    if not any_visio:
        return f"Pair: trust conflict — not on Visio ({kind} differs){tag_note}"
    return f"Pair: same hostname ({kind} differs){tag_note}"


def _read_this_first_for_twin(
    row: dict, group: list[dict], kind: str, tags: str
) -> str:
    parts = _where_parts(row)
    any_visio = any("Visio" in _where_parts(r) for r in group)
    diff = _same_name_diff_phrase(kind)
    tag_bit = (
        f" Controller tags on this row: {tags}."
        if tags
        else ""
    )
    if "Visio" in parts:
        return (
            f"Not finished. Same AP name, {diff} vs the other catalog row. "
            f"This row is the one on the drawing — fix name/port/IP here if needed. "
            f"The other row is a spare controller record.{tag_bit}"
        )
    if any_visio and (parts <= {"DNAC"} or parts <= {"NCE"}):
        src = "DNAC" if "DNAC" in parts else "NCE"
        return (
            f"Not finished. Same AP name, {diff} on this row. "
            f"This row is not on the drawing — the other same-name row has Visio. "
            f"Action: review deleting or fixing this unreachable {src} duplicate "
            f"(Potential delete).{tag_bit}"
        )
    if not any_visio:
        return (
            f"Not finished. Same AP name, {diff} between catalog rows and not on Visio yet. "
            f"Decide which source to trust before adding a shape.{tag_bit}"
        )
    return (
        "Not finished. A person still has to act. Same-hostname twin — see Twin hint."
        + tag_bit
    )


def _story_row_on_visio(row: dict) -> bool:
    return "Visio" in _where_parts(row) or _row_is_on_visio(row)


def _scrub_stale_dup_ip_tags(row: dict) -> None:
    """Stale same-source twin: do not show Visio-success IP tags on controller-only rows."""
    codes = list(row.get("_issue_codes") or [])
    if CODE_SAME_SOURCE_DUP not in codes:
        return
    if _story_row_on_visio(row):
        return
    drop = {CODE_IP_ALIGNED, CODE_IP_UPDATED}
    filtered = [c for c in codes if c not in drop]
    if filtered != codes:
        row["_issue_codes"] = filtered
        row["Detail reasons"] = _format_detail_reasons(filtered)
    ip_vs = _s(row.get("IP vs trusted source"))
    if ip_vs in {IP_ALIGNED, IP_UPDATED, "Aligned", "Changed"}:
        row["IP vs trusted source"] = IP_NO_AP_IN_VISIO


def _apply_live_same_source_dup_copy(row: dict, phrase: str) -> None:
    """Visio owner row: Next step is keep drawing, not 'repeated record'."""
    if CODE_SAME_SOURCE_DUP not in (row.get("_issue_codes") or []):
        return
    if not _story_row_on_visio(row):
        return
    field = phrase.replace("different ", "")
    row["Next step"] = (
        f"Same name, {phrase} — keep Visio on this row; retire duplicate in controller"
    )
    tags = _s(row.get("Controller tags"))
    tag_bit = f" Controller tags: {tags}." if tags else ""
    row["What to do"] = (
        f"This row is the AP on the drawing (same hostname, {phrase} vs the other catalog row). "
        "Fix name, port, or IP here if needed. Delete or fix the unreachable duplicate "
        f"controller record on the sibling row — do not add a second shape.{tag_bit}"
    )
    row["Why"] = (
        f"Two DNAC (or NCE) inventory lines share one hostname with {field} different. "
        "This row matches LLDP/Visio; the other line is cleanup only."
    )
    row["Read this first"] = (
        f"Not finished for the sibling record. This row is the live AP on Visio "
        f"({phrase} vs stale row). Retire the duplicate in DNAC/NCE when Potential delete says so."
        + tag_bit
    )
    if row.get("_needs"):
        row["What the person should do"] = row["What to do"]
        row["Why it is not finished"] = row["Why"]


def _reconcile_name_variant_same_ip(rows: list[dict]) -> None:
    """Same IP, different catalog names (hyphen vs underscore) — not hostname twins."""
    for _ip, group in _group_rows_by_report_ip(rows).items():
        names = _distinct_catalog_names_in_group(group)
        if len(names) < 2 or not _catalog_names_look_like_spelling_variants(names):
            continue
        for row in group:
            codes = row.get("_issue_codes") or []
            if CODE_SAME_IP_REPLACE not in codes:
                continue
            row["Twin hint"] = (
                "Same IP, different catalog name — not a hostname twin (check spelling / migration)"
            )
            row["Twin conflict"] = ""
            ns = _s(row.get("Next step"))
            row["Read this first"] = (
                "Not finished. Two different catalog names share this IP — not two rows for "
                "one hostname. Confirm which name is on Visio, then retire the obsolete "
                "controller record (Potential delete when shown)."
            )
            if CODE_IDENTITY_SPLIT in codes:
                row["What to do"] = (
                    "This is a name variant or Cisco→Huawei rename, not a same-name MAC twin. "
                    "Keep Visio on the live spelling. Delete or fix the leftover DNAC/NCE name "
                    "after you confirm which record is live."
                )
                row["Why"] = (
                    "Catalog names differ (e.g. hyphen vs underscore) while IP matches. "
                    "Do not use same-hostname twin steps."
                )
                row["What the person should do"] = row["What to do"]
                row["Why it is not finished"] = row["Why"]


def _enrich_same_ip_replace_visio_delete(rows: list[dict]) -> None:
    for row in rows:
        if CODE_SAME_IP_REPLACE not in (row.get("_issue_codes") or []):
            continue
        pd = _s(row.get("Potential delete in"))
        if not pd.startswith("Yes"):
            continue
        if "Visio" not in _where_parts(row):
            continue
        if _s(row.get("Read this first")).startswith("Not finished. Two different catalog"):
            continue
        row["Read this first"] = (
            "Not finished. This name is still on Visio. Potential delete marks the "
            "controller record to retire after you confirm which AP owns the IP — "
            "do not delete the Visio shape until the live AP name is confirmed."
        )


def _row_report_ip(row: dict) -> str:
    ip = normalize_ip(_s(row.get("IP")))
    if not ip:
        ip = normalize_ip(_s(row.get("Trusted IP")))
    return ip


def _row_all_candidate_ips(row: dict) -> set[str]:
    """Every normalized address that might identify this row on the report."""
    ips: set[str] = set()
    for key in ("IP", "Trusted IP", "DNAC IP", "NCE IP", "LLDP IP"):
        ip = normalize_ip(_s(row.get(key)))
        if ip:
            ips.add(ip)
    return ips


def _distinct_rows_in_group(group: list[dict]) -> list[dict]:
    seen: set[int] = set()
    out: list[dict] = []
    for row in group:
        rid = id(row)
        if rid in seen:
            continue
        seen.add(rid)
        out.append(row)
    return out


def _distinct_catalog_names_in_group(group: list[dict]) -> list[str]:
    out: dict[str, str] = {}
    for row in group:
        name = _s(row.get("Catalog AP name"))
        if name:
            out[name.casefold()] = name
    return list(out.values())


def _group_rows_by_report_ip(rows: list[dict]) -> dict[str, list[dict]]:
    """Cross-name groups: same IP on report, Trusted IP, or any up source column."""
    by_ip: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        for ip in _row_all_candidate_ips(row):
            by_ip[ip].append(row)
    out: dict[str, list[dict]] = {}
    for ip, grp in by_ip.items():
        uniq = _distinct_rows_in_group(grp)
        if len(_distinct_catalog_names_in_group(uniq)) >= 2:
            out[ip] = uniq
    return out


def _shared_ip_peer_group(
    row: dict, rows: list[dict], groups: dict[str, list[dict]] | None = None
) -> list[dict]:
    """All rows that share any catalog/report IP with this row."""
    if groups is None:
        groups = _group_rows_by_report_ip(rows)
    merged: dict[int, dict] = {}
    for ip in _row_all_candidate_ips(row):
        for peer in groups.get(ip, []):
            merged[id(peer)] = peer
    return list(merged.values())


def _backfill_report_ip_column(rows: list[dict]) -> None:
    """Set report IP when DNAC/NCE/LLDP agree on one address (enables duplicate-IP logic)."""
    for row in rows:
        if normalize_ip(_s(row.get("IP"))):
            continue
        from_sources = [
            normalize_ip(_s(row.get(key)))
            for key in ("Trusted IP", "DNAC IP", "NCE IP", "LLDP IP")
        ]
        from_sources = [ip for ip in from_sources if ip]
        if not from_sources:
            continue
        uniq = set(from_sources)
        if len(uniq) == 1:
            row["IP"] = next(iter(uniq))
        else:
            _append_detail_phrase(
                row,
                "Report IP blank — source IPs differ (" + "; ".join(sorted(uniq)) + ")",
            )


def _inject_same_ip_replace_from_groups(rows: list[dict]) -> None:
    for _ip, group in _group_rows_by_report_ip(rows).items():
        if len(_distinct_catalog_names_in_group(group)) < 2:
            continue
        for row in group:
            if not row.get("_needs"):
                continue
            codes = list(row.get("_issue_codes") or [])
            if CODE_SAME_IP_REPLACE not in codes:
                codes.insert(0, CODE_SAME_IP_REPLACE)
            row["_issue_codes"] = codes
            row["Detail reasons"] = _format_detail_reasons(codes)


def _catalog_names_look_like_spelling_variants(names: list[str]) -> bool:
    if len(names) != 2:
        return False

    def fold(n: str) -> str:
        return re.sub(r"[-_\s]+", "", n.casefold())

    return fold(names[0]) == fold(names[1]) and names[0].casefold() != names[1].casefold()


def _append_detail_phrase(row: dict, phrase: str) -> None:
    if not phrase:
        return
    dr = _s(row.get("Detail reasons"))
    if phrase in dr:
        return
    row["Detail reasons"] = (dr + "; " + phrase if dr else phrase).strip()


def _enrich_shared_ip_on_rows(rows: list[dict]) -> None:
    """Every row with a duplicate catalog IP gets Shared IP with + Detail tag."""
    for ip, group in _group_rows_by_report_ip(rows).items():
        names = _distinct_catalog_names_in_group(group)
        for row in group:
            me = _s(row.get("Catalog AP name"))
            others = [n for n in names if n.casefold() != me.casefold()]
            if not others:
                continue
            shown_ip = _s(row.get("IP")) or ip
            row["Shared IP with"] = (
                f"Duplicate IP {shown_ip} — also: " + "; ".join(others)
            )
            _append_detail_phrase(
                row,
                "Duplicate IP — shared with "
                + "; ".join(others)
                + (". Retire unreachable duplicate after confirm." if _row_controller_down(row) else ""),
            )


def _same_hostname_rows_on_report(rows: list[dict], name: str) -> list[dict]:
    key = _s(name).casefold()
    if not key:
        return []
    return [r for r in rows if _s(r.get("Catalog AP name")).casefold() == key]


def _catalog_identity_strength(row: dict) -> int:
    """Rank which catalog row is the stronger live identity (cross-IP, same hostname)."""
    where = _where_parts(row)
    score = 0
    if "LLDP" in where:
        score += 50
    if "NCE" in where:
        score += 35
    if "Visio" in where:
        score += 30
    if _row_controller_down(row):
        score -= 90
    elif _controller_status_is_up(_s(row.get("Controller status"))):
        score += 25
    if where <= {"DNAC"}:
        score -= 45
    if not row.get("_needs"):
        score += 10
    return score


def _find_stronger_same_hostname_elsewhere(
    row: dict, all_rows: list[dict]
) -> dict | None:
    """Another report row, same catalog hostname, different IP, clearly stronger."""
    me = _s(row.get("Catalog AP name")).casefold()
    my_ip = _row_report_ip(row)
    if not me or not my_ip:
        return None
    my_score = _catalog_identity_strength(row)
    best: dict | None = None
    best_score = my_score + 20
    for other in all_rows:
        if other is row:
            continue
        if _s(other.get("Catalog AP name")).casefold() != me:
            continue
        oip = _row_report_ip(other)
        if not oip or oip == my_ip:
            continue
        sc = _catalog_identity_strength(other)
        if sc > best_score:
            best_score = sc
            best = other
    return best


def _where_summary(row: dict) -> str:
    where = _s(row.get("Where this AP is"))
    return where or "?"


def _rows_are_paired_catalog_records(a: dict, b: dict) -> bool:
    """True when two All APs rows are duplicate inventory / twins worth cross-linking."""
    if a is b:
        return False
    name_a = _s(a.get("Catalog AP name")).casefold()
    name_b = _s(b.get("Catalog AP name")).casefold()
    if not name_a or not name_b:
        return False
    if name_a != name_b:
        return bool(_row_all_candidate_ips(a) & _row_all_candidate_ips(b))
    ip_a = _row_report_ip(a)
    ip_b = _row_report_ip(b)
    mac_a = normalize_mac(_s(a.get("MAC")))
    mac_b = normalize_mac(_s(b.get("MAC")))
    if ip_a and ip_b and ip_a != ip_b:
        return True
    if mac_a and mac_b and mac_a != mac_b:
        return True
    return id(a) != id(b)


def _format_paired_all_aps_tip(row: dict, peer: dict, excel_row: int) -> str:
    me = _s(row.get("Catalog AP name"))
    other = _s(peer.get("Catalog AP name"))
    line = f"All APs row {excel_row}"
    if me.casefold() != other.casefold():
        return f"{other} — {line}"
    peer_ip = _row_report_ip(peer)
    mac = _s(peer.get("MAC"))
    where = _where_summary(peer)
    parts: list[str] = ["Same name — also:"]
    if peer_ip and peer_ip != _row_report_ip(row):
        parts.append(f"IP {peer_ip}")
    if mac:
        parts.append(f"MAC {mac}")
    parts.append(f"({where})")
    return " ".join(parts) + f" — {line}"


def _enrich_paired_all_aps_row_pointers(all_aps: list[dict]) -> None:
    """After final All APs sort: jump hints to the other duplicate/twin row(s) on this sheet."""
    if not all_aps:
        return
    line_by_id = {id(row): idx + 2 for idx, row in enumerate(all_aps)}
    col = "Paired record — All APs row"
    # Same pair test as the full scan. Index by catalog name and by each
    # candidate IP so a row only checks the rows that can possibly pair.
    by_name: dict[str, list[dict]] = defaultdict(list)
    by_ip: dict[str, list[dict]] = defaultdict(list)
    ips_by_id: dict[int, set[str]] = {}
    for row in all_aps:
        name = _s(row.get("Catalog AP name")).casefold()
        if name:
            by_name[name].append(row)
        ips = _row_all_candidate_ips(row)
        ips_by_id[id(row)] = ips
        if name:
            for ip in ips:
                by_ip[ip].append(row)
    for row in all_aps:
        peers: dict[int, dict] = {}
        name = _s(row.get("Catalog AP name")).casefold()
        if name:
            candidates: dict[int, dict] = {}
            for other in by_name.get(name, []):
                candidates[id(other)] = other
            for ip in ips_by_id[id(row)]:
                for other in by_ip.get(ip, []):
                    candidates[id(other)] = other
            for other in candidates.values():
                if not _rows_are_paired_catalog_records(row, other):
                    continue
                peers[id(other)] = other
        if not peers:
            row[col] = ""
            continue
        tips = [
            _format_paired_all_aps_tip(row, peer, line_by_id[id(peer)])
            for peer in sorted(peers.values(), key=lambda r: line_by_id.get(id(r), 0))
        ]
        row[col] = "; ".join(tips)


def _enrich_same_hostname_cross_ip(rows: list[dict]) -> None:
    """Same catalog hostname on two+ IPs — surface the live row on each line."""
    by_name: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        key = _s(row.get("Catalog AP name")).casefold()
        if key:
            by_name[key].append(row)
    for group in by_name.values():
        ips = {_row_report_ip(r) for r in group if _row_report_ip(r)}
        if len(ips) < 2:
            continue
        for row in group:
            my_ip = _row_report_ip(row)
            parts: list[str] = []
            for other in group:
                if other is row:
                    continue
                oip = _row_report_ip(other)
                if not oip or oip == my_ip:
                    continue
                ctrl = _s(other.get("Controller status")) or "?"
                parts.append(f"IP {oip} ({_where_summary(other)}; {ctrl})")
            if not parts:
                continue
            row["Same name elsewhere"] = (
                "Same hostname — also on report: " + "; ".join(parts)
            )
            _append_detail_phrase(
                row,
                "Same hostname, different IP on this report — see Same name elsewhere",
            )
            stronger = _find_stronger_same_hostname_elsewhere(row, rows)
            if stronger and row.get("_needs"):
                hint = (
                    f"Live identity for this hostname is likely IP {_row_report_ip(stronger)} "
                    f"({_where_summary(stronger)}) — not this row's IP."
                )
                th = _s(row.get("Twin hint"))
                if hint not in th:
                    row["Twin hint"] = (th + " " + hint).strip() if th else hint


def _shared_ip_same_hostname_twin(row: dict, group: list[dict]) -> tuple[bool, str]:
    me = _s(row.get("Catalog AP name")).casefold()
    hostname_peers = [
        r for r in group if _s(r.get("Catalog AP name")).casefold() == me
    ]
    if len(hostname_peers) < 2:
        return False, ""
    kind = _twin_identity_conflict_kind(hostname_peers)
    return bool(kind), kind


def _shared_ip_group_uncertain(group: list[dict]) -> bool:
    """True when live vs obsolete cannot be assigned without on-site confirm."""
    names = _distinct_catalog_names_in_group(group)
    if len(names) < 2:
        return False
    visio_anchors = [r for r in group if "Visio" in _where_parts(r)]
    if len(visio_anchors) == 1:
        return False
    if len(visio_anchors) >= 2:
        return True
    visio_live = [
        r
        for r in group
        if "Visio" in _where_parts(r) and not _row_controller_down(r)
    ]
    if len(visio_live) == 1:
        return False
    if len(visio_live) >= 2:
        return True
    if any(CODE_REACH_SPLIT in (r.get("_issue_codes") or []) for r in group):
        return True
    up_rows = [r for r in group if not _row_controller_down(r)]
    if len(up_rows) == len(group) and not visio_live:
        scores = [_catalog_identity_strength(r) for r in group]
        if max(scores) - min(scores) < 30:
            return True
    owner = max(group, key=_visio_twin_priority_score)
    if _row_controller_down(owner) and "Visio" not in _where_parts(owner):
        if any(not _row_controller_down(r) for r in group if r is not owner):
            return True
    return False


def _shared_ip_row_is_live(
    row: dict, group: list[dict], owner: dict, all_rows: list[dict]
) -> bool:
    """Prefer Visio owner; otherwise higher twin score than siblings on this IP."""
    elsewhere = _find_stronger_same_hostname_elsewhere(row, all_rows)
    if elsewhere and _row_controller_down(row):
        parts = _where_parts(row)
        if parts <= {"DNAC"} or _catalog_identity_strength(elsewhere) > _catalog_identity_strength(
            row
        ) + 15:
            return False
    if row is owner:
        if "Visio" in _where_parts(row):
            return not _row_controller_down(row) or any(
                not _row_controller_down(r) for r in group if r is not row
            )
        if _row_controller_down(row):
            return False
        others = [r for r in group if r is not row]
        if not others:
            return True
        best_other = max(others, key=_visio_twin_priority_score)
        return _visio_twin_priority_score(row) >= _visio_twin_priority_score(best_other)
    if "Visio" in _where_parts(row) and not _row_controller_down(row):
        return True
    if _row_controller_down(row) and "Visio" not in _where_parts(row):
        return False
    if _visio_twin_priority_score(row) > _visio_twin_priority_score(owner):
        return True
    if _visio_twin_priority_score(row) < _visio_twin_priority_score(owner):
        return False
    return "Visio" in _where_parts(row)


def _apply_shared_ip_pair_next_steps(
    group: list[dict], owner: dict, all_rows: list[dict]
) -> None:
    """Parallel Next step labels for every open row on a duplicate IP."""
    group = _distinct_rows_in_group(group)
    names = _distinct_catalog_names_in_group(group)
    if len(names) < 2:
        return
    uncertain = _shared_ip_group_uncertain(group)
    if uncertain:
        others_by_name = names
        confirm_extra = (
            "Shared IP (see Shared IP with). Automation cannot prove which catalog "
            "name is live — confirm on-site (label, neighbor, Visio) before retiring "
            "either record or changing the drawing."
        )
        for row in group:
            if CODE_SAME_IP_REPLACE not in (row.get("_issue_codes") or []):
                continue
            if not row.get("_needs"):
                continue
            row["Next step"] = NS_SHARED_IP_CONFIRM
            me = _s(row.get("Catalog AP name"))
            peers = [n for n in others_by_name if n.casefold() != me.casefold()]
            row["Read this first"] = (
                "Not finished. This IP is shared with "
                f'"{peers[0] if peers else "?"}". No automatic live/obsolete split — '
                "confirm which name is on the AP before delete or Visio edits."
            )
            row["Twin hint"] = (
                "Duplicate IP — both names may show Up. Compare Visio, DNAC IP, "
                "NCE IP, and LLDP IP columns before you retire a record."
            )
            row["Potential delete in"] = ""
            what = _s(row.get("What to do"))
            for lead in (
                "Add this AP to Visio",
                "Add this AP on Visio",
                "AP not up",
            ):
                if what.startswith(lead):
                    what = ""
                    break
            if confirm_extra not in what:
                row["What to do"] = (what + "\n" + confirm_extra).strip() if what else confirm_extra
                row["What the person should do"] = row["What to do"]
        return
    for row in group:
        if CODE_SAME_IP_REPLACE not in (row.get("_issue_codes") or []):
            continue
        if not row.get("_needs"):
            continue
        same_host, kind = _shared_ip_same_hostname_twin(row, group)
        live = _shared_ip_row_is_live(row, group, owner, all_rows)
        elsewhere = _find_stronger_same_hostname_elsewhere(row, all_rows)
        if same_host and kind and live and "Visio" in _where_parts(row):
            phrase = _same_name_diff_phrase(kind)
            row["Next step"] = (
                f"Same name, {phrase} — keep Visio on this row; retire duplicate in controller"
            )
            row["Twin conflict"] = kind
        elif live:
            row["Next step"] = NS_SHARED_IP_LIVE
            if _catalog_names_look_like_spelling_variants(names):
                row["Twin hint"] = (
                    "Duplicate IP + spelling variant — keep the live name on Visio"
                )
            else:
                row["Twin hint"] = (
                    "Duplicate IP — this row is the likely live AP (keep Visio / this inventory)"
                )
        else:
            row["Next step"] = NS_SHARED_IP_OBSOLETE
            if elsewhere:
                row["Twin hint"] = (
                    "Stale record on this IP — live same hostname is likely at "
                    f"IP {_row_report_ip(elsewhere)} ({_where_summary(elsewhere)}). "
                    "Retire this DNAC/NCE line after confirm."
                )
            else:
                row["Twin hint"] = (
                    "Duplicate IP — likely obsolete catalog row; retire after you confirm the live name"
                )
            if (
                not elsewhere
                and not _row_controller_down(row)
                and "Visio" not in _where_parts(row)
                and _s(row.get("Next step")) == NS_SHARED_IP_OBSOLETE
            ):
                row["Twin hint"] = (
                    (row.get("Twin hint") or "")
                    + " NCE/DNAC may show up but Visio is on the sibling name — confirm before delete."
                ).strip()
            if len(names) >= 2 and not _catalog_names_look_like_spelling_variants(names):
                hint = (
                    "Same IP, different catalog names — confirm replacement vs bad IP "
                    "before retiring the down/gym/closet record."
                )
                th = _s(row.get("Twin hint"))
                if hint not in th:
                    row["Twin hint"] = (th + " " + hint).strip() if th else hint
            parts = _where_parts(row)
            src = "DNAC" if "DNAC" in parts else ("NCE" if "NCE" in parts else "")
            if src and _row_controller_down(row) and not _s(row.get("Potential delete in")):
                row["Potential delete in"] = f"Yes ({src})"

        others = [n for n in names if n.casefold() != _s(row.get("Catalog AP name")).casefold()]
        if live:
            row["Read this first"] = (
                "Not finished. This IP is shared with another catalog name "
                f'("{others[0] if others else "?"}"). Treat this row as the likely live AP — '
                "keep Visio aligned here; retire the obsolete record on the sibling row."
            )
            extra = (
                "Shared IP (see Shared IP with). Do not add a second shape for the other name. "
                "After on-site confirm, retire the obsolete catalog row."
            )
        else:
            if elsewhere:
                row["Read this first"] = (
                    "Not finished. This IP is shared with another catalog name "
                    f'("{others[0] if others else "?"}"). This row is a stale line on this IP; '
                    f"the likely live row for this same hostname is at IP "
                    f"{_row_report_ip(elsewhere)} (see Same name elsewhere)."
                )
                extra = (
                    "Obsolete on this IP only — retire this controller record. "
                    "Keep Visio and live inventory on the same-hostname row at the other IP."
                )
            else:
                row["Read this first"] = (
                    "Not finished. This IP is shared with another catalog name "
                    f'("{others[0] if others else "?"}"). This row is likely the obsolete or '
                    "replaced AP — retire it in DNAC/NCE once the live row is confirmed."
                )
                if _row_controller_down(row):
                    extra = (
                        "Shared IP (see Shared IP with). Potential delete / decom this "
                        "unreachable record — do not draw a new AP for this name if the IP "
                        "moved to the live row."
                    )
                else:
                    extra = (
                        "Shared IP (see Shared IP with). The sibling catalog name likely "
                        "owns Visio on this IP — confirm on-site, then retire or decom this "
                        "extra name. The controller may still show Up; do not add a new Visio "
                        "shape for this name."
                    )
                    parts = _where_parts(row)
                    src = "DNAC" if "DNAC" in parts else ("NCE" if "NCE" in parts else "")
                    if src and not _s(row.get("Potential delete in")):
                        row["Potential delete in"] = f"Review ({src})"
        what = _s(row.get("What to do"))
        if not live:
            add_leads = (
                "Add this AP to Visio",
                "Add this AP to the Visio",
                "Add this AP on Visio",
                "Leave this AP off the drawing",
            )
            if any(what.startswith(p) for p in add_leads):
                what = ""
        if extra not in what:
            row["What to do"] = (what + "\n" + extra).strip() if what else extra
            row["What the person should do"] = row["What to do"]
        if not row.get("Why it is not finished"):
            row["Why it is not finished"] = (
                "Two catalog identities share one IP until inventory is reconciled."
            )


def _apply_shared_ip_pair_next_steps_all(rows: list[dict]) -> None:
    for _ip, group in _group_rows_by_report_ip(rows).items():
        owner = max(group, key=_visio_twin_priority_score)
        _apply_shared_ip_pair_next_steps(group, owner, rows)


def _fix_mislabeled_shared_ip_next_steps(rows: list[dict]) -> None:
    """HOST keep only when same hostname differs by IP — not on a duplicate-IP pair row."""
    for row in rows:
        if _s(row.get("Shared IP with")):
            continue
        if _row_in_cross_name_duplicate_ip_group(row, rows):
            continue
        ns = _s(row.get("Next step"))
        if ns not in {NS_SHARED_IP_LIVE, NS_SHARED_IP_OBSOLETE, NS_SHARED_IP_CONFIRM}:
            continue
        strength = _catalog_identity_strength(row)
        if strength >= 55 and "Visio" in _where_parts(row):
            row["Next step"] = NS_SAME_HOSTNAME_KEEP
            row["Read this first"] = (
                "Not finished until the stale same-hostname row on another IP is retired. "
                "This row is the likely live identity — keep Visio here (see Same name elsewhere)."
            )
            extra = (
                "This IP is not shared with another catalog name on this report. "
                "Clean up the weaker same-hostname catalog line, then this row can close."
            )
            what = _s(row.get("What to do"))
            if extra not in what:
                row["What to do"] = (what + "\n" + extra).strip() if what else extra
                row["What the person should do"] = row["What to do"]
        elif ns == NS_SHARED_IP_OBSOLETE:
            elsewhere = _find_stronger_same_hostname_elsewhere(row, rows)
            if elsewhere:
                row["Next step"] = NS_SHARED_IP_OBSOLETE
            else:
                row["Next step"] = _short_next_step(
                    "Needs a person", row.get("_issue_codes") or [], {}
                )


def _reopen_finished_shared_ip(rows: list[dict]) -> None:
    """Two catalog names share one IP → both stay open until inventory is reconciled."""
    for _ip, group in _group_rows_by_report_ip(rows).items():
        if len(_distinct_catalog_names_in_group(group)) < 2:
            continue
        owner = max(group, key=_visio_twin_priority_score)
        names = _distinct_catalog_names_in_group(group)
        for row in group:
            codes = list(row.get("_issue_codes") or [])
            if CODE_SAME_IP_REPLACE not in codes:
                codes.insert(0, CODE_SAME_IP_REPLACE)
            me = _s(row.get("Catalog AP name"))
            hostname_peers = [
                r
                for r in group
                if _s(r.get("Catalog AP name")).casefold() == me.casefold()
            ]
            if len(hostname_peers) >= 2:
                if CODE_IDENTITY_SPLIT not in codes and CODE_SAME_SOURCE_DUP not in codes:
                    codes.insert(0, CODE_IDENTITY_SPLIT)
            row["_issue_codes"] = codes
            status = _s(row.get("Status"))
            if status in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}:
                codes = _strip_finished_codes(codes)
                if CODE_SAME_IP_REPLACE not in codes:
                    codes.insert(0, CODE_SAME_IP_REPLACE)
                row["_issue_codes"] = codes
                story = {
                    "catalog": me,
                    "same_ip_replace": {
                        "ip": _row_report_ip(row),
                        "other_name": next(
                            (n for n in names if n.casefold() != me.casefold()),
                            "",
                        ),
                    },
                }
                _sync_row_workflow_from_codes(row, story)
            elif row.get("_needs"):
                row["Detail reasons"] = _format_detail_reasons(row["_issue_codes"])
            if len(hostname_peers) < 2:
                codes = [
                    c for c in (row.get("_issue_codes") or []) if c != CODE_IDENTITY_SPLIT
                ]
                if CODE_SAME_IP_REPLACE not in codes:
                    codes.insert(0, CODE_SAME_IP_REPLACE)
                row["_issue_codes"] = codes
                row["Detail reasons"] = _format_detail_reasons(codes)


def _row_in_cross_name_duplicate_ip_group(row: dict, all_rows: list[dict]) -> bool:
    peers = _shared_ip_peer_group(row, all_rows)
    return len(_distinct_catalog_names_in_group(peers)) >= 2


def _enforce_shared_ip_priority_on_issues(rows: list[dict]) -> None:
    """Same-IP replacement outranks add / AP-down labels before finalize."""
    for _ip, group in _group_rows_by_report_ip(rows).items():
        if len(_distinct_catalog_names_in_group(group)) < 2:
            continue
        drop = {
            CODE_AP_DOWN,
            CODE_ADD,
            CODE_MISS_CATALOG,
            CODE_UNREACHABLE,
            CODE_REVIEW,
            CODE_IDENTITY_SPLIT,
        }
        for row in group:
            if CODE_SAME_IP_REPLACE not in (row.get("_issue_codes") or []):
                continue
            codes = [c for c in (row.get("_issue_codes") or []) if c not in drop]
            peers = [
                r
                for r in group
                if _s(r.get("Catalog AP name")).casefold()
                == _s(row.get("Catalog AP name")).casefold()
            ]
            if len(peers) < 2 and CODE_IDENTITY_SPLIT in (row.get("_issue_codes") or []):
                codes = [c for c in codes if c != CODE_IDENTITY_SPLIT]
            if CODE_SAME_IP_REPLACE not in codes:
                codes.insert(0, CODE_SAME_IP_REPLACE)
            row["_issue_codes"] = codes
            if row.get("_needs"):
                row["Detail reasons"] = _format_detail_reasons(codes)


def _force_shared_ip_next_step_overrides(rows: list[dict]) -> None:
    """Re-apply paired labels after Shared IP with exists; fix review-both on duplicate IP."""
    for _ip, group in _group_rows_by_report_ip(rows).items():
        if len(_distinct_catalog_names_in_group(group)) < 2:
            continue
        owner = max(group, key=_visio_twin_priority_score)
        _apply_shared_ip_pair_next_steps(group, owner, rows)
    stale_generic = (
        "Same name, different IP/MAC — review both records",
        "Add this AP on Visio",
        "AP not up — check controller before adding",
        NS_SAME_HOSTNAME_KEEP,
    )
    groups = _group_rows_by_report_ip(rows)
    for row in rows:
        if not _s(row.get("Shared IP with")) or not row.get("_needs"):
            continue
        ns = _s(row.get("Next step"))
        if ns in stale_generic or (
            "review both records" in ns and CODE_SAME_IP_REPLACE in (row.get("_issue_codes") or [])
        ):
            group = _shared_ip_peer_group(row, rows, groups)
            if len(_distinct_catalog_names_in_group(group)) >= 2:
                owner = max(group, key=_visio_twin_priority_score)
                _apply_shared_ip_pair_next_steps(group, owner, rows)


def _enrich_duplicate_ip_contradiction_copy(rows: list[dict]) -> None:
    for row in rows:
        if not row.get("_needs"):
            continue
        if CODE_REACH_SPLIT not in (row.get("_issue_codes") or []):
            continue
        pd = _s(row.get("Potential delete in"))
        if not pd.startswith("Yes"):
            continue
        extra = (
            "Controller status contradicts — reconcile up/down before delete. "
            "Potential delete applies only after sources agree."
        )
        what = _s(row.get("What to do"))
        if extra not in what:
            row["What to do"] = (what + "\n" + extra).strip() if what else extra
            row["What the person should do"] = row["What to do"]


_READ_FIRST_TEMPLATES: dict[str, str] = {
    "Add this AP on Visio": (
        "Not finished. This AP is in the controllers but not on the drawing yet. "
        "Add the shape on the page shown when the source is trusted."
    ),
    "AP not up — check controller before adding": (
        "Not finished. Every controller source reports this AP down. "
        "Check power, cabling, or replacement before drawing it."
    ),
    "Check CDP/LLDP neighbor": (
        "Not finished. No trusted neighbor port to copy onto Visio. "
        "Enable CDP/LLDP or type the interface after the neighbor is learned."
    ),
    "Visio-only AP": (
        "Not finished. This shape is on Visio but not in DNAC/NCE/LLDP — "
        "add to a controller if real, or remove the shape if dead."
    ),
    "Unreachable AP, check again if Visio marked unreachable": (
        "Not finished. Controller says down but Visio still shows the AP — "
        "confirm decom or removal on the map."
    ),
    NS_SHARED_IP_LIVE: (
        "Not finished. Two catalog names share this IP — this row is the likely live AP. "
        "Keep Visio here; retire the obsolete name on the sibling row when sure."
    ),
    NS_SHARED_IP_OBSOLETE: (
        "Not finished. Two catalog names share this IP — this row is likely obsolete. "
        "Retire or delete the controller record after you confirm the live AP."
    ),
    NS_SHARED_IP_CONFIRM: (
        "Not finished. Two catalog names share this IP — automation cannot pick "
        "the live name. Confirm on-site before Visio or controller changes."
    ),
}


def _reconcile_potential_delete_with_contradictions(rows: list[dict]) -> None:
    """Do not say Yes delete while controller status still contradicts."""
    for row in rows:
        codes = row.get("_issue_codes") or []
        if CODE_REACH_SPLIT not in codes and CODE_STATUS_SPLIT not in codes:
            continue
        pd = _s(row.get("Potential delete in"))
        if not pd.startswith("Yes"):
            continue
        src = ""
        if pd.startswith("Yes (") and pd.endswith(")"):
            src = pd[5:-1]
        row["Potential delete in"] = (
            f"After reconcile ({src})" if src else "After reconcile — controller status"
        )


def _read_this_first_by_next_step(rows: list[dict]) -> None:
    generic = "Not finished. A person still has to act"
    for row in rows:
        if not row.get("_needs"):
            continue
        current = _s(row.get("Read this first"))
        if current and not current.startswith(generic):
            continue
        ns = _s(row.get("Next step"))
        for prefix, text in _READ_FIRST_TEMPLATES.items():
            if ns == prefix or ns.startswith(prefix):
                row["Read this first"] = text
                break


def _enrich_same_name_human_copy(rows: list[dict]) -> None:
    """IP/MAC-specific Next step, Twin hint, Read this first — same hostname twins only."""
    by_name: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        name = _s(row.get("Catalog AP name")).casefold()
        if name:
            by_name[name].append(row)
    for group in by_name.values():
        if len(group) < 2:
            continue
        kind = _twin_identity_conflict_kind(group)
        if not kind:
            continue
        phrase = _same_name_diff_phrase(kind)
        for row in group:
            row["Twin conflict"] = kind
            row["Twin hint"] = _twin_hint(row, group, kind)
            ns = _s(row.get("Next step"))
            if ns and "keep Visio on this row" not in ns:
                row["Next step"] = _patch_next_step_diff_phrase(ns, kind)
            codes = row.get("_issue_codes") or []
            if CODE_SAME_SOURCE_DUP in codes:
                _scrub_stale_dup_ip_tags(row)
                _apply_live_same_source_dup_copy(row, phrase)
                codes = row.get("_issue_codes") or []
            if row.get("_needs") and (
                CODE_IDENTITY_SPLIT in codes or CODE_SAME_SOURCE_DUP in codes
            ):
                if not _story_row_on_visio(row) or CODE_IDENTITY_SPLIT in codes:
                    row["Read this first"] = _read_this_first_for_twin(
                        row, group, kind, _s(row.get("Controller tags"))
                    )
            what = _s(row.get("What to do"))
            if what and "IP/MAC" in what and "keep Visio on this row" not in what:
                field = kind if kind else "IP/MAC"
                row["What to do"] = (
                    what.replace("different IP/MAC", phrase).replace("IP/MAC", field)
                )
            why = _s(row.get("Why"))
            if why and "IP/MAC" in why and "LLDP/Visio" not in why:
                field = kind if kind else "IP/MAC"
                row["Why"] = (
                    why.replace("different IP/MAC", phrase).replace("IP/MAC", field)
                )
            if row.get("_needs"):
                row["What the person should do"] = row.get("What to do") or ""
                row["Why it is not finished"] = row.get("Why") or ""


def _row_has_twin_delete_code(row: dict) -> bool:
    return any(_row_has_code(row, c) for c in _TWIN_DELETE_CODES)


def _strip_finished_codes(codes: list[str]) -> list[str]:
    return [c for c in codes if c not in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}]


def _sync_row_workflow_from_codes(row: dict, story: dict | None = None) -> None:
    """Recompute Status / Next step from _issue_codes after invariant fixes."""
    story = dict(story or {})
    if _s(row.get("Controller status conflict")):
        story.setdefault(
            "controller_status_conflict",
            {"summary": _s(row.get("Controller status conflict"))},
        )
    codes = list(row.get("_issue_codes") or [])
    whats: list[str] = []
    whys: list[str] = []
    for code in codes:
        if code in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}:
            continue
        what, why = _copy(
            code,
            story,
            dnac_port=_s(row.get("Neighbor port")),
            bucket="",
            reachability=_s(row.get("Controller status")),
        )
        if what:
            whats.append(what)
        if why:
            whys.append(why)
    status, needs = _classify_row_status(story, codes)
    row["Status"] = status
    row["_needs"] = needs
    row["Still needs a person"] = "Yes" if needs else "No"
    row["Next step"] = _short_next_step(status, codes, story)
    row["Detail reasons"] = _format_detail_reasons(codes)
    row["_issue_codes"] = codes
    if needs:
        row["What to do"] = "\n".join(whats)
        row["Why"] = "\n".join(whys)
        row["What the person should do"] = row["What to do"]
        row["Why it is not finished"] = row["Why"]
        if not _s(row.get("Read this first")).startswith("Not finished"):
            row["Read this first"] = (
                "Not finished. A person still has to act. The name change, if any, does not close this AP."
            )


def _norm_port_token(text: str) -> str:
    return re.sub(r"\s+", "", _s(text).upper())


def _row_trusted_ip_port_match(row: dict) -> tuple[bool, bool]:
    trusted = normalize_ip(_s(row.get("Trusted IP")))
    vis_ip = normalize_ip(
        _s(row.get("Visio IP after") or row.get("Visio IP before"))
    )
    neighbor = _s(row.get("Neighbor port"))
    vis_port = _s(
        row.get("Interface port after") or row.get("Interface port before")
    )
    ip_ok = bool(trusted) and trusted == vis_ip
    port_ok = bool(neighbor and vis_port) and _norm_port_token(neighbor) == _norm_port_token(
        vis_port
    )
    return ip_ok, port_ok


def _reopen_finished_weak_geometry(rows: list[dict]) -> None:
    """Weak Visio name↔port geometry must not stay Finished (Test default).

    Reopens when pairing is not auto-safe (e.g. nearest / order), even if IP and
    port already match DNAC/NCE — values matching sources does not prove the label
    on the drawing points at the right shape. Exception: MAC verified on the row.
    """
    for row in rows:
        if row.get("_needs"):
            continue
        if _s(row.get("Status")) not in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}:
            continue
        pair_method = _s(row.get("_pair_method"))
        _plt = _s(row.get("port_linkage_tier") or row.get("visio_port_linkage_tier"))
        _pc = _s(row.get("pair_confidence") or row.get("visio_pair_confidence"))
        if visio_pair_detect_only(pair_method, _plt, _pc):
            pass  # always reopen below
        elif not pair_method or visio_link_auto_edit_ok(pair_method, _plt, _pc):
            continue
        codes_existing = list(row.get("_issue_codes") or [])
        if CODE_MAC_VERIFIED in codes_existing:
            continue
        ip_ok, port_ok = _row_trusted_ip_port_match(row)
        codes = _strip_finished_codes(codes_existing)
        if CODE_WEAK_LINK not in codes:
            codes.insert(0, CODE_WEAK_LINK)
        row["_issue_codes"] = codes
        _sync_row_workflow_from_codes(row)
        if ip_ok and port_ok:
            row["Read this first"] = (
                "Not finished. Name, port, and IP match the controllers, but the "
                "Visio name↔port link used weak geometry — confirm on the drawing "
                "before closing this row."
            )
        elif not ip_ok and not port_ok:
            pass
        elif not ip_ok:
            row["Read this first"] = (
                "Not finished. Weak Visio name↔port link and IP still does not match "
                "the trusted source — confirm the shape and IP on the drawing."
            )
        else:
            row["Read this first"] = (
                "Not finished. Weak Visio name↔port link and port still differs from "
                "the neighbor — confirm which interface owns this AP name."
            )


def _reopen_finished_with_twin_delete_codes(rows: list[dict]) -> None:
    """Inventory delete / twin codes and Finished cannot coexist on one row."""
    for row in rows:
        if row.get("_needs"):
            continue
        if not _row_has_twin_delete_code(row):
            continue
        if _s(row.get("Status")) not in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}:
            continue
        codes = _strip_finished_codes(list(row.get("_issue_codes") or []))
        row["_issue_codes"] = codes
        _sync_row_workflow_from_codes(row)


def _reopen_finished_non_visio_owner_twins(rows: list[dict]) -> None:
    """Same hostname: only the Visio owner may be Finished when siblings exist."""
    by_name: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        name = _s(row.get("Catalog AP name")).casefold()
        if name:
            by_name[name].append(row)
    for _name, group in by_name.items():
        if len(group) < 2:
            continue
        if not any("Visio" in _where_parts(r) for r in group):
            continue
        owner = max(group, key=_visio_twin_priority_score)
        for row in group:
            if row is owner:
                continue
            if "Visio" in _where_parts(row):
                continue
            if _s(row.get("Status")) not in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}:
                continue
            parts = _where_parts(row)
            src = "DNAC" if "DNAC" in parts else ("NCE" if "NCE" in parts else "")
            codes = _strip_finished_codes(list(row.get("_issue_codes") or []))
            if CODE_SAME_SOURCE_DUP not in codes:
                codes.insert(0, CODE_SAME_SOURCE_DUP)
            row["_issue_codes"] = codes
            if _row_controller_down(row) and src:
                _set_open_followup(
                    row,
                    f"Potential delete — unreachable {src} duplicate",
                    f"Potential delete this unreachable {src} record. "
                    "The other same-name row is on Visio — do not mark this row already matched.",
                    f"Same hostname exists as a live twin on Visio. This {src}-only row "
                    "is a repeated controller record.",
                )
                row["Potential delete in"] = f"Yes ({src})"
            elif src:
                _set_open_followup(
                    row,
                    f"Review delete — duplicate {src} record (still Up)",
                    f"Review retiring this duplicate {src} record. It still shows Up in "
                    "the controller, but the live same-name row is on Visio (usually NCE+LLDP). "
                    "Confirm replacement, then delete or decom the extra record.",
                    "Same hostname: two catalog identities. The drawing follows the live twin; "
                    "this row is not finished until inventory is cleaned.",
                )
                row["Potential delete in"] = f"Review ({src})"
            else:
                _sync_row_workflow_from_codes(row)
            row["Detail reasons"] = _format_detail_reasons(row["_issue_codes"])


def _enforce_report_invariants(rows: list[dict]) -> None:
    """Final accuracy gate before Good / Human follow-up (keeps all prior rules)."""
    _reopen_finished_controller_contradictions(rows)
    _reopen_finished_with_twin_delete_codes(rows)
    _reopen_finished_non_visio_owner_twins(rows)
    _reopen_finished_shared_ip(rows)
    _enforce_shared_ip_priority_on_issues(rows)
    _reopen_finished_weak_geometry(rows)
    for row in rows:
        if _s(row.get("Controller status conflict")) and not row.get("_needs"):
            ctrl = _s(row.get("Controller status"))
            if _controller_status_has_up_down_split(ctrl):
                _reopen_finished_controller_contradictions([row])


def _reopen_finished_controller_contradictions(rows: list[dict]) -> None:
    """Rows built Finished before contradiction was applied must still open."""
    for row in rows:
        if row.get("_needs"):
            continue
        status = _s(row.get("Status"))
        if status not in {CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED}:
            continue
        ctrl = _s(row.get("Controller status"))
        if not _controller_status_has_up_down_split(ctrl):
            continue
        conflict = _s(row.get("Controller status conflict")) or ctrl
        row["Controller status conflict"] = conflict
        codes = list(row.get("_issue_codes") or [])
        if CODE_REACH_SPLIT not in codes:
            codes.insert(0, CODE_REACH_SPLIT)
        codes = [c for c in codes if c != CODE_STATUS_SPLIT]
        row["_issue_codes"] = codes
        row["Detail reasons"] = _format_detail_reasons(codes)
        story = {"controller_status_conflict": {"summary": conflict}, "Controller status": ctrl}
        what, why = _copy(CODE_REACH_SPLIT, story, dnac_port="", bucket="", reachability="")
        row["Next step"] = _short_next_step("Needs a person", codes, story)
        row["Status"] = "Needs a person"
        row["_needs"] = True
        row["Still needs a person"] = "Yes"
        row["What to do"] = what
        row["Why"] = why
        row["What the person should do"] = what
        row["Why it is not finished"] = why
        row["Read this first"] = (
            "Not finished. Controllers disagree on whether this AP is up. "
            "Visio may already match the live side; clean up NCE/DNAC/LLDP records."
        )


# Issue codes that forbid unattended Visio writes — person or retry required.
_AUTOMATION_BLOCKED_CODES = frozenset(
    {
        CODE_FAIL,
        CODE_FAIL_NAME,
        CODE_FAIL_PORT,
        CODE_FAIL_IP,
        CODE_SOURCE_CONFLICT,
        CODE_MAC_CONFLICT,
        CODE_PORT_RANGE,
        CODE_VISIO_ONLY,
        CODE_MISS_VISIO,
        CODE_REACH_SPLIT,
        CODE_IDENTITY_SPLIT,
        CODE_SAME_SOURCE_DUP,
        CODE_DELETE_OLD_DNAC,
        CODE_SAME_IP_REPLACE,
        CODE_REVIEW_AUTO_SOFT,
    }
)


def _catalog_name_looks_like_ap_path(name: str) -> bool:
    text = _s(name)
    if not text:
        return False
    if "/" in text and _hostname_has_ap_number(text):
        return True
    return False


def _nearest_catalog_name(
    vis_name: str, catalog_names: list[str], *, min_score: float = 0.92
) -> tuple[str, float]:
    best = ""
    best_score = 0.0
    target = _s(vis_name)
    if not target:
        return "", 0.0
    for cand in catalog_names:
        text = _s(cand)
        if not text or text.casefold() == target.casefold():
            continue
        score = ap_similarity(target, text)
        if score > best_score:
            best_score = score
            best = text
    if best_score >= min_score:
        return best, best_score
    return "", best_score


def _visio_automation_edits_on_row(row: dict) -> list[str]:
    """Which Visio fields 04 actually changed (for honest Automation outcome)."""
    edited: list[str] = []
    if _s(row.get("Name change")) == "Changed":
        edited.append("AP name")
    if _s(row.get("Port change")) == "Changed":
        edited.append("interface port")
    ip_vs = _s(row.get("IP vs trusted source"))
    if ip_vs in {IP_UPDATED, "Changed", "Updated to trusted source"}:
        edited.append("AP IP")
    else:
        before = normalize_ip(_s(row.get("Visio IP before")))
        after = normalize_ip(_s(row.get("Visio IP after")))
        if after and before != after:
            edited.append("AP IP")
    return edited


def _automation_outcome_for_row(row: dict) -> tuple[str, str]:
    """What the pipeline did or refused on Visio; blank detail when nothing blocked."""
    status = _s(row.get("Status"))
    codes = row.get("_issue_codes") or []
    needs = bool(row.get("_needs"))
    where = _where_parts(row)
    visio = "Visio" in where
    sources = {p for p in where if p != "Visio"}

    edit_fail = next(
        (
            c
            for c in codes
            if _s(c)
            in {
                CODE_FAIL,
                CODE_FAIL_NAME,
                CODE_FAIL_PORT,
                CODE_FAIL_IP,
            }
        ),
        "",
    )
    edited = _visio_automation_edits_on_row(row)
    if edited and not edit_fail:
        if status == CODE_FINISHED_UPDATED and not needs:
            return "Auto-updated Visio", ""
        parts = ", ".join(edited)
        return (
            "Auto-updated Visio (person must confirm)",
            f"04 changed Visio ({parts}). Follow-up is still open — confirm on the drawing.",
        )

    blocked_code = next(
        (c for c in codes if _s(c) in _AUTOMATION_BLOCKED_CODES),
        "",
    )
    if status == CODE_FINISHED_UPDATED and not needs:
        return "Auto-updated Visio", ""
    if status == CODE_FINISHED_MATCH and not needs:
        if len(sources) == 1:
            only = next(iter(sources))
            return (
                "No change needed (single source)",
                f"Only {only} on this row — no LLDP/NCE/DNAC cross-check on this catalog identity.",
            )
        return "No change needed", ""
    if blocked_code:
        labels = {
            CODE_FAIL: "Visio file refused the edit",
            CODE_FAIL_NAME: "Visio name edit did not stay",
            CODE_FAIL_PORT: "Visio port edit did not stay",
            CODE_FAIL_IP: "Visio IP edit did not stay",
            CODE_SOURCE_CONFLICT: "Sources disagree on uplink — Visio left unchanged",
            CODE_MAC_CONFLICT: "Wire MAC mismatch — Visio left unchanged",
            CODE_PORT_RANGE: "Shared port range — Visio not split automatically",
            CODE_VISIO_ONLY: "No DNAC/NCE/LLDP target for auto-edit",
            CODE_MISS_VISIO: "Catalog has no matching Visio shape to edit",
            CODE_REACH_SPLIT: "Controller status contradicts — fix inventory before closing",
            CODE_IDENTITY_SPLIT: "Twin hostname — do not auto-add a second shape",
            CODE_SAME_SOURCE_DUP: "Duplicate controller record — retire in DNAC/NCE first",
            CODE_DELETE_OLD_DNAC: "Cisco→Huawei cleanup — person deletes old DNAC",
            CODE_SAME_IP_REPLACE: "Same IP replacement — confirm before delete",
            CODE_REVIEW_AUTO_SOFT: "Soft pairing edit needs on-page review",
        }
        return "Blocked — person required", labels.get(blocked_code, _detail_reason_phrase(blocked_code))
    if _row_has_code(row, CODE_ADD) or _row_has_code(row, CODE_MISS_CATALOG):
        if not visio:
            name = _s(row.get("Catalog AP name"))
            if not _catalog_name_looks_like_ap_path(name):
                return (
                    "Cannot add on Visio automatically",
                    "Catalog name is not a site/AP path — open the floor plan and place the shape by hand.",
                )
            if not _s(row.get("Visio file")):
                return (
                    "Cannot add on Visio automatically",
                    "AP is in the catalog but not on any drawing — open the site Visio and add the AP text box; "
                    "the script does not know which page or coordinates.",
                )
        return "Cannot add on Visio automatically", "Add the AP on the correct floor plan; link name, port, and IP to trusted sources."
    if needs:
        return "Person required", "See Next step — automation cannot finish this row safely."
    return "No change needed", ""


def _refine_blocked_person_copy(
    row: dict, catalog_names: list[str] | None = None
) -> None:
    """Sharpen Next step / What to do when automation cannot act."""
    ns = _s(row.get("Next step"))
    what = _s(row.get("What to do"))
    pd = _s(row.get("Potential delete in"))

    if pd.startswith("Review") or pd.startswith("Yes"):
        extra = (
            "Automation cannot delete or decom in DNAC/NCE/LLDP — retire the duplicate record in the "
            f"controller ({pd}) after you confirm on-site."
        )
        if extra not in what:
            row["What to do"] = (what + "\n" + extra).strip() if what else extra

    if ns.startswith("Add this AP") or ns.startswith("Add on Visio"):
        name = _s(row.get("Catalog AP name"))
        port = _s(row.get("Neighbor port"))
        ip = _s(row.get("Trusted IP"))
        bits = []
        if name:
            bits.append(f'hostname "{name}"')
        if port:
            bits.append(f'interface "{port}"')
        if ip:
            bits.append(f"IP {ip}")
        hint = "Use " + ", ".join(bits) + " from this row on the floor plan." if bits else ""
        no_place = (
            "The pipeline cannot place a new shape — open the site/closet Visio page and add the AP box yourself."
        )
        combined = "\n".join(x for x in (hint, no_place) if x)
        if combined and combined not in what:
            row["What to do"] = (what + "\n" + combined).strip() if what else combined
            row["What the person should do"] = row["What to do"]

    if "Visio-only" in ns and catalog_names:
        vis = _s(row.get("Visio name before") or row.get("Catalog AP name"))
        near, score = _nearest_catalog_name(vis, catalog_names)
        if near:
            extra = (
                f'Visio-only label may be a spelling mismatch — closest catalog name is "{near}" '
                f"({round(score * 100, 1)}% match). Rename on Visio or fix the controller name, then re-run."
            )
            if extra not in what:
                row["What to do"] = (what + "\n" + extra).strip() if what else extra
                row["What the person should do"] = row["What to do"]
                row["Next step"] = "Visio-only AP — check catalog near-match"

    if _s(row.get("Controller status conflict")):
        extra = (
            "Automation may have aligned Visio to the live (up) source already; it cannot fix Offline/Unreachable "
            "in NCE/DNAC — reconcile controller status, then re-run."
        )
        if extra not in what:
            row["What to do"] = (what + "\n" + extra).strip() if what else extra
            row["What the person should do"] = row["What to do"]


def _apply_automation_outcomes(
    rows: list[dict], catalog_names: list[str] | None = None
) -> None:
    for row in rows:
        outcome, stopped = _automation_outcome_for_row(row)
        row["Automation outcome"] = outcome
        row["Why automation stopped"] = stopped
        if row.get("_needs") or stopped:
            _refine_blocked_person_copy(row, catalog_names)


_ACCURACY_STRICT_REASON_CODE: dict[str, str] = {
    "possible_port_swap_finished": CODE_WEAK_LINK,
    "soft_pairing_finished": CODE_REVIEW_AUTO_SOFT,
    "potential_delete_yes_while_finished": CODE_SAME_SOURCE_DUP,
    "shared_ip_and_same_hostname_finished": CODE_SAME_IP_REPLACE,
    "mixed_export_ages_finished": CODE_MIXED_EXPORT_VERIFY,
}


def _accuracy_strict_enabled() -> bool:
    return os.environ.get("ACCURACY_STRICT", "").strip().lower() in {
        "1",
        "true",
        "yes",
        "on",
    }


def _mark_weak_pairing_finished(rows: list[dict]) -> int:
    """Flag Finished rows that appear on Potential wrong pairing (weak link)."""
    marked = 0
    for row in rows:
        if row.get("_needs") or not _s(row.get("Status")).startswith("Finished"):
            continue
        pair_method = _s(row.get("_pair_method"))
        weak_link = bool(pair_method) and not visio_link_auto_edit_ok(pair_method)
        if not weak_link:
            continue
        row["_weak_pairing_finished"] = True
        marked += 1
    return marked


def _reopen_finished_substantive(
    rows: list[dict], prior_report: dict[str, dict] | None = None
) -> int:
    prior_report = prior_report or {}
    reopened = 0
    for row in rows:
        if row.get("_needs"):
            continue
        if not _s(row.get("Status")).startswith("Finished"):
            continue
        prev_fp = status_timeline.lookup_prior_report_fp(prior_report, row)
        if not status_timeline.catalog_vs_prior_is_substantive(
            row
        ) and not status_timeline.report_row_has_substantive_device_change(
            prev_fp, row
        ):
            continue
        codes = [
            c
            for c in (row.get("_issue_codes") or [])
            if c not in (CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED)
        ]
        if CODE_PRIOR_SUBSTANTIVE not in codes:
            codes.insert(0, CODE_PRIOR_SUBSTANTIVE)
        row["_issue_codes"] = codes
        _sync_row_workflow_from_codes(row)
        row["Read this first"] = (
            "Not finished. Meaningful fields changed vs the prior snapshot — "
            "read Diff vs previous detail before closing."
        )
        reopened += 1
    return reopened


def _reopen_finished_mixed_export(rows: list[dict]) -> int:
    """Finished rows that use LLDP with mixed-age exports need neighbor check."""
    reopened = 0
    for row in rows:
        if row.get("_needs") or not _s(row.get("Status")).startswith("Finished"):
            continue
        if _s(row.get("Mixed export sources")) != "Yes":
            continue
        raw = _s(row.get("Status from")).upper()
        if "LLDP" not in raw or not ("DNAC" in raw or "NCE" in raw):
            continue
        codes = [
            c
            for c in (row.get("_issue_codes") or [])
            if c not in (CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED)
        ]
        if CODE_MIXED_EXPORT_VERIFY not in codes:
            codes.insert(0, CODE_MIXED_EXPORT_VERIFY)
        row["_issue_codes"] = codes
        _sync_row_workflow_from_codes(row)
        reopened += 1
    return reopened


def _apply_post_diff_accuracy_pass(
    rows: list[dict],
    catalog_names: list[str] | None,
    *,
    prior_report: dict[str, dict] | None = None,
) -> int:
    """Single gate after timeline/diff: reopen unsafe Finished rows, refresh automation."""
    _mark_weak_pairing_finished(rows)
    n_needs_before = sum(1 for r in rows if r.get("_needs"))
    n_reopen = 0
    n_reopen += _reopen_finished_contradiction(rows, prior_report)
    n_reopen += _reopen_finished_substantive(rows, prior_report)
    n_reopen += _reopen_finished_mixed_export(rows)
    _reopen_finished_weak_geometry(rows)
    n_reopen += max(
        0, sum(1 for r in rows if r.get("_needs")) - n_needs_before
    )
    if _accuracy_strict_enabled():
        n_reopen += _reopen_finished_accuracy_strict(rows)
    if n_reopen:
        _apply_automation_outcomes(rows, catalog_names)
        accuracy_layer.enrich_all_rows(
            rows, link_auto_ok=visio_link_auto_edit_ok
        )
        focus_action.apply_focus_action(rows)
    return n_reopen


def _reopen_finished_contradiction(
    rows: list[dict], prior_report: dict[str, dict] | None = None
) -> int:
    """Finished rows that contradict the prior snapshot cannot stay closed."""
    prior_report = prior_report or {}
    reopened = 0
    for row in rows:
        if row.get("_needs"):
            continue
        if not _s(row.get("Status")).startswith("Finished"):
            continue
        if not _s(row.get("Controller status conflict")):
            continue
        prev_fp = status_timeline.lookup_prior_report_fp(prior_report, row)
        if not status_timeline.catalog_vs_prior_is_substantive(
            row
        ) and not status_timeline.report_row_has_substantive_device_change(
            prev_fp, row
        ):
            continue
        codes = [
            c
            for c in (row.get("_issue_codes") or [])
            if c not in (CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED)
        ]
        if CODE_PRIOR_CONTRADICTION not in codes:
            codes.insert(0, CODE_PRIOR_CONTRADICTION)
        row["_issue_codes"] = codes
        _sync_row_workflow_from_codes(row)
        row["Read this first"] = (
            "Not finished. This row contradicts the prior day's 05 snapshot — "
            "compare Diff vs previous detail before closing."
        )
        reopened += 1
    return reopened


def _work_verdict_rank(row: dict) -> int:
    v = _s(row.get("Work verdict"))
    if v.startswith("Do not trust"):
        return 0
    if v.startswith("Open — blocked"):
        return 1
    if v.startswith("Open — must verify"):
        return 2
    return 5


# Modified rows are rebuilt per Visio write; timeline + reader_clarity run on All APs only.
_MODIFIED_SYNC_FROM_ALL_APS = (
    "Work verdict",
    "Follow-up code",
    "Twin action",
    "Paired record — All APs row",
    "What to do",
    "Problems detected",
    "Confidence",
    "Status vs previous",
    "Status change detail",
    "Report run at",
    "Compared to snapshot",
    "Diff vs previous",
    "Diff vs previous detail",
    "Prior 05 run",
    "Change vs prior 05",
    "Change vs prior 05 detail",
    "Catalog vs prior 05",
    "Catalog vs prior 05 detail",
    "Stale source warning",
    "05 run day",
    "Controller snapshot date",
    "Controller export day",
    "DNAC export day",
    "NCE export day",
    "LLDP export day",
    "Mixed export sources",
    "Neighbor discovery scope",
)


def _lookup_all_aps_row(
    row: dict, by_key: dict, by_identity: dict
) -> dict | None:
    key = row.get("_key")
    if key and key in by_key:
        return by_key[key]
    ik = status_timeline.report_row_identity_key(row)
    if ik and ik in by_identity:
        return by_identity[ik]
    name = _s(row.get("Catalog AP name") or row.get("Visio name after")).casefold()
    if name:
        for base in by_identity.values():
            if _s(base.get("Catalog AP name")).casefold() == name:
                return base
    return None


def _sync_modified_sheet_from_all_aps(
    modified_rows: list[dict], all_aps: list[dict]
) -> int:
    """Copy post-enrichment columns so Modified matches All APs for the same AP."""
    by_key: dict = {}
    by_identity: dict = {}
    for r in all_aps:
        k = r.get("_key")
        if k:
            by_key[k] = r
        ik = status_timeline.report_row_identity_key(r)
        if ik:
            by_identity[ik] = r
    synced = 0
    for row in modified_rows:
        base = _lookup_all_aps_row(row, by_key, by_identity)
        if not base:
            continue
        for field in _MODIFIED_SYNC_FROM_ALL_APS:
            if field in base and _s(base.get(field)):
                row[field] = base[field]
        synced += 1
    return synced


def _rebuild_report_slices(all_aps: list[dict], modified_rows: list[dict]) -> dict:
    followups = sorted(
        (r for r in all_aps if r.get("_needs")),
        key=lambda r: (
            _work_verdict_rank(r),
            _s(r.get("Next step")).casefold(),
            _s(r.get("Catalog AP name") or r.get("Visio name before")).casefold(),
        ),
    )
    good_rows = [
        r
        for r in all_aps
        if not r.get("_needs")
        and r.get("Status") == CODE_FINISHED_MATCH
        and not _row_is_unreachable(r)
        and _s(r.get("Work verdict")).startswith("Closed")
    ]
    modified_out = [r for r in modified_rows if not _row_is_unreachable(r)]
    modified_out.sort(
        key=lambda r: (
            0 if r.get("Still needs a person") == "Yes" else 1,
            (r.get("Catalog AP name") or "").casefold(),
        )
    )
    return {
        "followups": followups,
        "good": good_rows,
        "modified": modified_out,
        "potential_wrong": _potential_wrong_rows(all_aps),
    }


def _reopen_finished_accuracy_strict(rows: list[dict]) -> int:
    """Narrow reopen of Finished rows when ACCURACY_STRICT is set (Test sandbox)."""
    finished = frozenset({CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED})
    reopened = 0
    for row in rows:
        reasons = accuracy_layer.strict_reopen_reasons(
            row,
            link_auto_ok=visio_link_auto_edit_ok,
            finished_statuses=finished,
        )
        if not reasons:
            continue
        codes = _strip_finished_codes(list(row.get("_issue_codes") or []))
        for reason in reasons:
            code = _ACCURACY_STRICT_REASON_CODE.get(reason)
            if code and code not in codes:
                codes.insert(0, code)
        row["_issue_codes"] = codes
        _sync_row_workflow_from_codes(row)
        row["Read this first"] = (
            "Not finished (ACCURACY_STRICT). This row was marked Finished, but "
            "accuracy rules still want confirmation — see Problems detected and Confidence."
        )
        reopened += 1
    return reopened


def _apply_accuracy_metadata(rows: list[dict]) -> None:
    finished = frozenset({CODE_FINISHED_MATCH, CODE_FINISHED_UPDATED})
    accuracy_layer.mark_strict_candidates(
        rows,
        link_auto_ok=visio_link_auto_edit_ok,
        finished_statuses=finished,
    )
    accuracy_layer.enrich_all_rows(rows, link_auto_ok=visio_link_auto_edit_ok)
    focus_action.apply_focus_action(rows)


def _finalize_human_readable_rows(
    rows: list[dict],
    catalog_names: list[str] | None = None,
    catalog_rows: list[dict] | None = None,
) -> None:
    _enforce_report_invariants(rows)
    _backfill_report_ip_column(rows)
    _inject_same_ip_replace_from_groups(rows)
    _reconcile_name_variant_same_ip(rows)
    _enrich_same_ip_replace_visio_delete(rows)
    _enrich_shared_ip_on_rows(rows)
    _apply_shared_ip_pair_next_steps_all(rows)
    _force_shared_ip_next_step_overrides(rows)
    _fix_mislabeled_shared_ip_next_steps(rows)
    _enrich_same_hostname_cross_ip(rows)
    _enrich_duplicate_ip_contradiction_copy(rows)
    _reconcile_potential_delete_with_contradictions(rows)
    _force_shared_ip_next_step_overrides(rows)
    _read_this_first_by_next_step(rows)
    _apply_automation_outcomes(rows, catalog_names)
    if _accuracy_strict_enabled():
        n = _reopen_finished_accuracy_strict(rows)
        if n:
            _apply_automation_outcomes(rows, catalog_names)
    if catalog_rows:
        neighbor_context.apply_neighbor_discovery_context(rows, catalog_rows)
    _apply_accuracy_metadata(rows)


def _row_controller_down(row: dict) -> bool:
    raw = _s(row.get("Controller status"))
    if not raw or _controller_status_is_up(raw):
        return False
    folded = raw.casefold()
    return any(
        token in folded
        for token in ("unreachable", "down", "offline", "decom", "non-registered")
    )


def _set_open_followup(row: dict, next_step: str, what: str, why: str) -> None:
    row["Status"] = "Needs a person"
    row["_needs"] = True
    row["Still needs a person"] = "Yes"
    row["Next step"] = next_step
    row["What to do"] = what
    row["Why"] = why
    row["What the person should do"] = what
    row["Why it is not finished"] = why
    row["Read this first"] = (
        "Not finished. A person still has to act. The name change, if any, does not close this AP."
    )
    codes = [
        c
        for c in (row.get("_issue_codes") or [])
        if c
        not in {
            CODE_FINISHED_MATCH,
            CODE_FINISHED_UPDATED,
            CODE_ADD,
            CODE_MISS_CATALOG,
            CODE_NO_NEIGHBOR,
            CODE_FAIL_NAME,
            CODE_FAIL_PORT,
            CODE_FAIL_IP,
        }
    ]
    row["_issue_codes"] = codes
    row["Detail reasons"] = _format_detail_reasons(codes)


def _align_split_hostname_actions(rows: list[dict]) -> None:
    """Next step for same-name twins after Visio is assigned.

    Unreachable DNAC/NCE-only row, while a sibling is on Visio: potential delete.
    No Visio anywhere and IP/MAC disagree: same review step on every row — do not
    add the AP from one source before trust is decided.
    """
    by_name: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        name = _s(row.get("Catalog AP name")).casefold()
        if name:
            by_name[name].append(row)
    for _name, group in by_name.items():
        if len(group) < 2:
            continue
        any_visio = any("Visio" in _where_parts(row) for row in group)
        ips = {_s(row.get("IP")) for row in group if _s(row.get("IP"))}
        macs = {_s(row.get("MAC")) for row in group if _s(row.get("MAC"))}
        identity_conflict = len(ips) > 1 or len(macs) > 1
        if identity_conflict and not any_visio:
            kind = _twin_identity_conflict_kind(group)
            diff = _same_name_diff_phrase(kind or "IP and MAC")
            field = kind.replace(" and ", " and ") if kind else "IP/MAC"
            if kind == "IP":
                field = "IP"
            elif kind == "MAC":
                field = "MAC"
            elif kind == "IP and MAC":
                field = "IP and MAC"
            else:
                field = "IP/MAC"
            step = f"Same name, {diff} — review which source to trust"
            what = (
                "Do not add this AP on Visio yet. The same hostname has "
                f"{diff} across DNAC, NCE, or LLDP, and the drawing does not have it. "
                "Decide which source to trust, then add or update Visio once."
            )
            why = (
                f"The {field} values do not match between the catalog rows for this name, "
                "so neither record is trusted enough to draw."
            )
            for row in group:
                codes = list(row.get("_issue_codes") or [])
                if CODE_IDENTITY_SPLIT not in codes and CODE_SAME_SOURCE_DUP not in codes:
                    codes.insert(0, CODE_IDENTITY_SPLIT)
                row["_issue_codes"] = codes
                _set_open_followup(row, step, what, why)
                row["Potential delete in"] = ""
                row["Detail reasons"] = _format_detail_reasons(row["_issue_codes"])
            continue
        if not any_visio:
            continue
        for row in group:
            parts = _where_parts(row)
            if "Visio" in parts:
                continue
            controller_only = parts <= {"DNAC"} or parts <= {"NCE"}
            if not controller_only:
                continue
            src = "DNAC" if "DNAC" in parts else "NCE"
            codes = list(row.get("_issue_codes") or [])
            if CODE_SAME_SOURCE_DUP not in codes:
                codes.insert(0, CODE_SAME_SOURCE_DUP)
            row["_issue_codes"] = codes
            if _row_controller_down(row):
                _set_open_followup(
                    row,
                    f"Potential delete — unreachable {src} duplicate",
                    f"Potential delete this unreachable {src} record. "
                    "The other same-name row (usually DNAC+LLDP, or NCE+LLDP) is the one on Visio. "
                    "Do not mark this row already matched.",
                    f"Same hostname exists as a live twin on Visio. This {src}-only row is unreachable "
                    "and is a repeated controller record, not a second drawing.",
                )
                row["Potential delete in"] = f"Yes ({src})"
            else:
                _set_open_followup(
                    row,
                    f"Review delete — duplicate {src} record (still Up)",
                    f"Review retiring this duplicate {src} record. It still shows Up in the "
                    "controller, but the live same-name row is on Visio. Confirm replacement, "
                    "then delete or decom the extra record.",
                    "Same hostname with Visio on the live twin; this controller-only row is not finished.",
                )
                row["Potential delete in"] = f"Review ({src})"
            row["Detail reasons"] = _format_detail_reasons(row["_issue_codes"])


def _dedupe_decided_by_catalog_key(decided: dict[tuple, dict]) -> None:
    """Drop a second All APs row for the same catalog identity (stale Finished dup)."""
    by_cat: dict[tuple, list[tuple]] = defaultdict(list)
    for key, row in decided.items():
        ck = row.get("_catalog_key")
        if ck:
            by_cat[ck].append((key, row))

    def rank(key: tuple, row: dict) -> tuple:
        return (
            0 if row.get("_visio_owner") else 1,
            0 if not isinstance(key, tuple) or key[0] != "cat" else 1,
            0 if row.get("_needs") else 1,
            1 if _row_has_code(row, CODE_FINISHED_MATCH) else 0,
        )

    for _ck, items in by_cat.items():
        if len(items) < 2:
            continue
        items.sort(key=lambda kr: rank(kr[0], kr[1]))
        keeper = items[0][0]
        for key, _row in items[1:]:
            if isinstance(key, tuple) and key and key[0] == "cat":
                decided.pop(key, None)
            elif isinstance(keeper, tuple) and keeper and keeper[0] == "cat":
                decided.pop(keeper, None)
                keeper = key
            else:
                decided.pop(key, None)


def _where(align: dict | None, catalog: dict | None, visio_name: str) -> str:
    parts = list(_sources_present_list(catalog, align))
    if visio_name and "Visio" not in parts:
        parts.append("Visio")
    if parts:
        return ", ".join(parts)
    return "Visio" if visio_name else ""


def _dnac_port(action: dict | None, align: dict | None, catalog: dict | None) -> str:
    for src in (action, align):
        if src and _real_port(src.get("dnac_port")):
            return _s(src.get("dnac_port"))
    if catalog and _s(catalog.get("uplink_source")).casefold() == "dnac":
        if _real_port(catalog.get("trusted_port")):
            return _s(catalog.get("trusted_port"))
    return ""


def _report_port_and_source(
    action: dict | None, align: dict | None, catalog: dict | None
) -> tuple[str, str]:
    """Trusted neighbor port and its source.

    A port is shown only when the catalog trusted that uplink.
    An LLDP port string that was not trusted stays blank, so the
    follow-up can still say there is no neighbor.
    Labels are DNAC, LLDP, or NCE(LLDP). NCE does not store a switch
    port, so a trusted NCE interface is the LLDP neighbor.
    """
    cat = catalog or {}
    al = align or {}

    def real(value) -> str:
        return _s(value) if _real_port(value) else ""

    trusted = real(cat.get("trusted_port") or al.get("trusted_port"))
    uplink = _s(cat.get("uplink_source") or al.get("uplink_source")).casefold()
    if not trusted or uplink not in {"dnac", "lldp"}:
        return "", ""
    bucket = _s(cat.get("trust_bucket") or al.get("trust_bucket"))
    in_nce = _flag(al.get("in_NCE") or cat.get("in_NCE"))
    in_dnac = _flag(al.get("in_DNAC") or cat.get("in_DNAC"))
    if uplink == "dnac":
        return trusted, "DNAC"
    if in_nce and (not in_dnac or bucket.startswith("NCE")):
        return trusted, "NCE(LLDP)"
    return trusted, "LLDP"


def _trusted_neighbor_port(
    action: dict | None, align: dict | None, catalog: dict | None
) -> str:
    """Same port the Neighbor port column shows. Follow-up uses this too."""
    port, _source = _report_port_and_source(action, align, catalog)
    return port


def _edit_failed_text(row: dict | None) -> bool:
    if not row:
        return False
    reason = _s(row.get("skip_reason")).casefold()
    return any(
        token in reason
        for token in (
            "edit failed",
            "did not persist",
            "refused",
            "could not locate",
            "verify_failed",
        )
    )


def _page_file(action: dict | None, align: dict | None) -> tuple[str, str]:
    page = _s((action or {}).get("visio_page") or (align or {}).get("visio_page") or (align or {}).get("page"))
    src = _s(
        (action or {}).get("visio_source_file")
        or (align or {}).get("visio_source_file")
        or (align or {}).get("source_file")
    )
    return page, _file_name(src)


def _enrich_soft_pair_story(
    story: dict,
    align: dict | None,
    catalog: dict | None,
    vis_hit: dict | None,
    edit: dict,
    vis_by_fold: dict,
    dnac_name: str,
    ml,
) -> None:
    """Fill Visio before/after for soft Path A when --soft-report (display only)."""
    al = align or {}
    edit = edit or {}
    vis_before = _s(edit.get("row_visio")) or _visio_name(al)
    live_name = _visio_name(vis_hit) or vis_before
    if edit.get("name_persisted") is True and edit.get("row_visio"):
        vis_before = _s(edit.get("row_visio"))
        name_after = _s(edit.get("name_attempted")) or live_name
    else:
        name_after = live_name or vis_before
    story["before_name"] = vis_before
    story["name_after"] = name_after or vis_before
    if (
        edit.get("name_persisted") is True
        and vis_before
        and name_after
        and vis_before != name_after
    ):
        story["name_change"] = "Changed"
    else:
        story["name_change"] = "Not changed"
        story["name_after"] = vis_before or name_after
    vis_port = _s(al.get("visio_port"))
    before_port = _s(edit.get("port_before")) or vis_port
    if edit.get("port_persisted") is True:
        after_port = _s(edit.get("port_attempted")) or before_port
    else:
        after_port = before_port
    if before_port:
        story["before_port"] = before_port
    if after_port:
        story["port_after"] = after_port
    if (
        edit.get("port_persisted") is True
        and before_port
        and after_port
        and _port_key(ml, before_port)
        and _port_key(ml, after_port)
        and _port_key(ml, before_port) != _port_key(ml, after_port)
    ):
        story["port_change"] = "Changed"
    else:
        story["port_change"] = "Not changed"
        if before_port:
            story["port_after"] = before_port
    story["soft_pair_display"] = "yes"
    story["visio_pair_method"] = (
        _s(al.get("visio_pair_method"))
        or (_s(al.get("soft_path")) and f"soft_path_{_s(al.get('soft_path'))}")
        or "soft_path_A"
    )


def _story(action: dict | None, edit: dict, ml, dnac_port: str) -> dict:
    """Before/after for one AP, from the update log when it has this AP."""
    edit = edit or _blank_edit()
    catalog = _s((action or {}).get("dnac_ap_name"))
    # The action row names this AP. Do not take the first hostname on a
    # shape that lists several APs.
    before_name = _visio_name(action) or _s(edit.get("row_visio"))
    attempted_name = edit.get("name_attempted") or ""
    name_kept = edit.get("name_persisted") is True or _s(
        (action or {}).get("action_bucket")
    ) == "modified_in_visio"
    will_name = bool(action) and _flag((action or {}).get("will_edit_ap")) and name_kept
    if not attempted_name and will_name:
        attempted_name = _s(
            ml.extract_recommended_ap(_s((action or {}).get("recommend_visio_ap_name")))
        ) or catalog
    refused = _s(edit.get("refused"))
    name_persisted = edit.get("name_persisted")
    name_failed = name_persisted is False or (
        name_persisted is not True
        and bool(refused or _edit_failed_text(action))
        and (will_name or bool(refused))
    )
    if name_failed:
        name_change = "Did not stay"
        name_after = before_name
    elif will_name or name_persisted is True:
        after = attempted_name or catalog or before_name
        if before_name and after and before_name != after:
            name_change = "Changed"
            name_after = after
        else:
            name_change = "Not changed"
            name_after = before_name or after
    else:
        name_change = "Not changed"
        name_after = before_name

    before_port = edit.get("port_before") or _s((action or {}).get("visio_port"))
    attempted_port = edit.get("port_attempted") or ""
    port_kept = edit.get("port_persisted") is True or _s(
        (action or {}).get("action_bucket")
    ) == "modified_in_visio"
    will_port = bool(action) and _flag((action or {}).get("will_edit_port")) and port_kept
    if not attempted_port and will_port:
        attempted_port = _s(
            ml.extract_recommended_port(_s((action or {}).get("recommend_visio_port")))
        )
    port_persisted = edit.get("port_persisted")
    port_failed = port_persisted is False
    if port_failed:
        port_change = "Did not stay"
        port_after = before_port
    elif will_port or port_persisted is True:
        after_p = attempted_port or before_port
        if (
            before_port
            and after_p
            and _port_key(ml, before_port)
            and _port_key(ml, after_p)
            and _port_key(ml, before_port) != _port_key(ml, after_p)
        ):
            port_change = "Changed"
            port_after = after_p
        elif before_port != after_p and after_p and before_port:
            port_change = "Changed"
            port_after = after_p
        else:
            port_change = "Not changed"
            port_after = before_port or after_p
    else:
        port_change = "Not changed"
        port_after = before_port

    changed: list[str] = []
    unchanged: list[str] = []
    if name_change == "Changed":
        changed.append(
            f'AP name was changed from "{before_name}" to "{name_after}".'
        )
    elif name_change == "Did not stay":
        target = attempted_name or catalog or "(catalog name)"
        shape_names = edit.get("shape_names") or []
        if len(shape_names) > 1:
            unchanged.append(
                f'The Visio shape for "{before_name}" was not updated. '
                "That one shape lists several APs: "
                + "; ".join(shape_names)
                + ". Split them so this AP has its own text."
            )
        elif target and target != before_name:
            unchanged.append(
                f'AP name is still "{before_name}". '
                f'The edit tried to write "{target}", but the Visio file did not keep it.'
            )
        else:
            unchanged.append(
                f'The Visio text for "{before_name}" was not updated. '
                "The saved drawing did not keep the edit."
            )
    else:
        shown = before_name or name_after or catalog
        unchanged.append(f'AP name was not changed ("{shown}").')
        if len(edit.get("shape_names") or []) > 1:
            unchanged.append(
                "This Visio shape lists more than one AP: "
                + "; ".join(edit.get("shape_names") or [])
                + "."
            )

    if port_change == "Changed":
        changed.append(
            f'Interface port was changed from "{before_port or "(blank)"}" '
            f'to "{port_after}".'
        )
    elif port_change == "Did not stay":
        unchanged.append(
            f'Interface port is still "{before_port or "(blank)"}". '
            f'The edit tried to write "{attempted_port}", but the Visio file did not keep it.'
        )
    else:
        extra = ""
        if _real_port(dnac_port) and _port_key(ml, before_port) and _port_key(ml, dnac_port):
            if _port_key(ml, before_port) != _port_key(ml, dnac_port):
                extra = f' DNAC/LLDP neighbor port is "{dnac_port}".'
        elif before_port and not _real_port(dnac_port):
            extra = " DNAC has no neighbor port, so this drawn port was not checked against DNAC."
        unchanged.append(
            f'Interface port was not changed ("{before_port or "(blank)"}").{extra}'
        )

    vis_sw = _s((action or {}).get("visio_switch"))
    dn_sw = _s((action or {}).get("dnac_switch"))
    if vis_sw and dn_sw and vis_sw.casefold() != dn_sw.casefold():
        switch_note = (
            f'Not changed. Visio still shows "{vis_sw}". Catalog shows "{dn_sw}".'
        )
    elif vis_sw or dn_sw:
        switch_note = "Not changed."
    else:
        switch_note = "No switch text was part of this edit."

    return {
        "catalog": catalog,
        "before_name": before_name,
        "name_after": name_after,
        "name_change": name_change,
        "attempted_name": attempted_name,
        "before_port": before_port,
        "port_after": port_after,
        "port_change": port_change,
        "attempted_port": attempted_port,
        "changed": changed,
        "unchanged": unchanged,
        "switch_note": switch_note,
        "refused": refused,
        "shape_names": list(edit.get("shape_names") or []),
    }


def _in_source_flag(catalog: dict | None, align: dict | None, key: str) -> bool:
    if catalog and any(
        _s(catalog.get(flag))
        for flag in ("in_DNAC", "in_NCE", "in_LLDP", "sources_present", "ap_name")
    ):
        value = _s(catalog.get(key))
    else:
        value = _s((catalog or {}).get(key) or (align or {}).get(key))
    return value in {"yes", "y", "true", "1"}


def _catalog_row_has_source(catalog: dict | None, source: str) -> bool:
    """Whether this catalog identity row includes DNAC / NCE / LLDP (not a hostname twin)."""
    if not catalog:
        return False
    src = _s(source).upper()
    if src not in {"DNAC", "NCE", "LLDP"}:
        return False
    if _in_source_flag(catalog, None, f"in_{src}"):
        return True
    return src in _sources_present_list(catalog, None)


def _per_source_field(
    catalog: dict | None,
    align: dict | None,
    source: str,
    *field_names: str,
) -> str:
    """Read IP/MAC/status for one source on this row. Never borrow a twin's align slice."""
    if catalog and not _catalog_row_has_source(catalog, source):
        return ""
    cat = catalog or {}
    al = align or {}
    for name in field_names:
        val = _s(cat.get(name))
        if val:
            return val
    if catalog:
        return ""
    for name in field_names:
        val = _s(al.get(name))
        if val:
            return val
    return ""


def _clamp_report_source_columns(row: dict) -> None:
    """Blank per-source IP columns when that source is not on this catalog identity."""
    parts = _where_parts(row)
    for src, col in (
        ("DNAC", "DNAC IP"),
        ("NCE", "NCE IP"),
        ("LLDP", "LLDP IP"),
    ):
        if src not in parts:
            row[col] = ""


def _human_ip_grade(grade: str) -> str:
    """Plain-English meaning of Visio IP ownership grade for any reader."""
    return {
        "certified": "Clear link (same text or one-AP box)",
        "corroborated": "Near the AP; already matches trusted IP",
        "high": "Near the AP (shared box or under the AP)",
        "weak": "Weak layout link",
        "split": "This Visio IP matches another AP's trusted IP",
        "seen_only": "Near the AP (review)",
        "none": "No Visio IP linked to this AP",
    }.get((grade or "").strip().lower(), (grade or "").strip())


def _valid_ip_split(catalog: dict | None, align: dict | None) -> str:
    """IPs from sources that are up, when those addresses are not the same.

    A down or blank source is not valid evidence. One up address, or several
    up sources that share one address, returns "".
    """
    cat = catalog or {}
    al = align or {}
    found: list[tuple[str, str]] = []
    specs = (
        ("DNAC", "DNAC_ip", ("DNAC_status", "DNAC_reachability")),
        ("NCE", "NCE_ip", ("NCE_status", "NCE_reachability")),
        ("LLDP", "LLDP_ip", ("LLDP_status", "LLDP_reachability")),
    )
    verdict = _s(cat.get("mac_verdict")) or _s(al.get("mac_verdict"))
    for src, ip_key, status_keys in specs:
        if catalog and not _catalog_row_has_source(cat, src):
            continue
        # A MAC verdict already proved this controller's record is stale:
        # its up IP cannot create a split.
        if (verdict == "NCE" and src == "DNAC") or (verdict == "DNAC" and src == "NCE"):
            continue
        ip = normalize_ip(_per_source_field(catalog, align, src, ip_key))
        if not ip:
            continue
        status = ""
        for key in status_keys:
            status = _s(cat.get(key) or al.get(key))
            if status:
                break
        if classify_reach_state(status) != "up":
            continue
        found.append((src, ip))
    if len({ip for _src, ip in found}) < 2:
        return ""
    return "; ".join(f"{src} {ip}" for src, ip in found)


def _ip_followup_codes(story: dict) -> list[str]:
    """Always return the IP follow-up tag for this AP's IP outcome."""
    change = _s(story.get("ip_change"))
    mapping = {
        IP_ALIGNED: CODE_IP_ALIGNED,
        IP_UPDATED: CODE_IP_UPDATED,
        IP_NO_TRUSTED: CODE_IP_NO_TRUSTED,
        IP_VISIO_ONLY: CODE_IP_VISIO_ONLY,
        IP_NO_IP_ON_SHAPE: CODE_IP_MISSING_ON_SHAPE,
        IP_NO_AP_IN_VISIO: CODE_IP_NO_AP_IN_VISIO,
        IP_NOT_UPDATED: CODE_IP_DIFF,
        IP_DID_NOT_STAY: CODE_FAIL_IP,
        # Legacy labels from older workbooks / mid-run values
        "Not changed": CODE_IP_ALIGNED,
        "Changed": CODE_IP_UPDATED,
        "No IP": CODE_IP_MISSING_ON_SHAPE,
        "Visio only": CODE_IP_VISIO_ONLY,
        "No trusted IP": CODE_IP_NO_TRUSTED,
        "Cannot modify": CODE_IP_DIFF,
        "Did not stay": CODE_FAIL_IP,
    }
    code = mapping.get(change)
    return [code] if code else []


def _apply_ip_story(
    story: dict,
    catalog: dict | None,
    align: dict | None,
    vis: dict | None,
    edit: dict | None,
) -> None:
    """Compare the Visio AP address with DNAC, NCE, and LLDP.

    Writes human-readable ``ip_change`` values for the Excel column
    ``IP vs trusted source``. Catalog-only APs (no Visio shape) use
    ``No such AP (and IP) in Visio``, not ``Visio AP has no IP``.
    """
    edit = edit or {}
    dnac_ip = normalize_ip(_per_source_field(catalog, align, "DNAC", "DNAC_ip"))
    nce_ip = normalize_ip(_per_source_field(catalog, align, "NCE", "NCE_ip"))
    lldp_ip = normalize_ip(_per_source_field(catalog, align, "LLDP", "LLDP_ip"))
    ap_vendor = _s((catalog or {}).get("ap_vendor") or (align or {}).get("ap_vendor"))
    switch_vendor = _s(
        (catalog or {}).get("switch_vendor") or (align or {}).get("switch_vendor")
    )
    trusted, trusted_from = trusted_ap_ip_live(
        ap_vendor,
        switch_vendor,
        dnac_ip,
        nce_ip,
        lldp_ip,
        _per_source_field(catalog, align, "DNAC", "DNAC_status", "DNAC_reachability")
        or _s((align or {}).get("DNAC_reachability")),
        _per_source_field(catalog, align, "NCE", "NCE_status", "NCE_reachability")
        or _s((align or {}).get("NCE_reachability")),
        _per_source_field(catalog, align, "LLDP", "LLDP_status", "LLDP_reachability")
        or _s((align or {}).get("LLDP_reachability")),
    )
    if catalog:
        in_sources = bool(_sources_present_list(catalog, None))
    else:
        in_sources = (
            _in_source_flag(catalog, align, "in_DNAC")
            or _in_source_flag(catalog, align, "in_NCE")
            or _in_source_flag(catalog, align, "in_LLDP")
            or bool(dnac_ip or nce_ip or lldp_ip)
        )
    visio_present = bool(
        vis
        or _s((align or {}).get("visio_ap_name"))
        or _s(story.get("before_name"))
        or _s((align or {}).get("ap_shape_id"))
        or _s((vis or {}).get("ap_shape_id") or (vis or {}).get("shape_id"))
    )
    read = _s((align or {}).get("visio_ip_read") or (vis or {}).get("visio_ip_read"))
    before = (
        _s(edit.get("ip_before"))
        or _s((align or {}).get("visio_ip"))
        or _s((vis or {}).get("visio_ip"))
    )
    if not read:
        read = "exact" if before else "none"
    pair_method = _s(
        (align or {}).get("visio_pair_method")
        or (align or {}).get("pair_method")
        or (vis or {}).get("pair_method")
        or (vis or {}).get("visio_pair_method")
    )
    ip_grade = _s((align or {}).get("visio_ip_grade") or (vis or {}).get("visio_ip_grade"))
    ip_auto_raw = (align or {}).get("visio_ip_auto_ok")
    if ip_auto_raw in (None, "") and (vis or {}).get("visio_ip_auto_ok") not in (None, ""):
        ip_auto_raw = (vis or {}).get("visio_ip_auto_ok")
    if ip_grade and ip_auto_raw not in (None, ""):
        ip_auto_ok = visio_ip_auto_ok_flag(ip_auto_raw)
    else:
        ip_grade, ip_auto_ok = grade_visio_ip_for_edit(
            pair_method=pair_method,
            visio_ip=before,
            visio_ip_read=read,
            trusted_ip=trusted,
            visio_ip_from=_s(
                (align or {}).get("visio_ip_from") or (vis or {}).get("visio_ip_from")
            ),
        )
    attempted = _s(edit.get("ip_attempted"))
    persisted = edit.get("ip_persisted")
    if not visio_present:
        change = IP_NO_AP_IN_VISIO
        after = ""
        before = ""
        read = "none"
        ip_grade = "none"
        ip_auto_ok = False
    elif read == "ambiguous":
        change = IP_NOT_UPDATED
        after = ""
        before = ""
    elif read == "none" or not before:
        change = IP_NO_IP_ON_SHAPE
        after = ""
        before = ""
    elif not trusted:
        change = IP_VISIO_ONLY if not in_sources else IP_NO_TRUSTED
        after = before
    elif persisted is False:
        change = IP_DID_NOT_STAY
        after = before
    elif persisted is True:
        after = attempted or trusted
        change = IP_UPDATED if before != after else IP_ALIGNED
    elif before == trusted:
        change = IP_ALIGNED
        after = before
    else:
        change = IP_NOT_UPDATED
        after = before
    story["dnac_ip"] = dnac_ip
    story["nce_ip"] = nce_ip
    story["lldp_ip"] = lldp_ip
    story["trusted_ip"] = trusted
    story["trusted_ip_from"] = trusted_from
    story["visio_ip_grade"] = ip_grade
    story["visio_ip_grade_label"] = _human_ip_grade(ip_grade)
    story["visio_ip_auto_ok"] = "Yes" if ip_auto_ok else "No"
    story["visio_pair_method"] = pair_method
    story["ip_before"] = before
    story["ip_after"] = after
    story["ip_change"] = change
    story["ip_source_split"] = _valid_ip_split(catalog, align)
    changed = story.setdefault("changed", [])
    unchanged = story.setdefault("unchanged", [])
    if change == IP_UPDATED:
        changed.append(
            f'AP IP was updated from "{before}" to "{after}" ({trusted_from or "trusted source"}).'
        )
    elif change == IP_DID_NOT_STAY:
        unchanged.append(
            f'AP IP is still "{before}". '
            f'The edit tried to write "{attempted or trusted}", '
            "but the Visio file did not keep it."
        )
    elif change == IP_NO_AP_IN_VISIO:
        unchanged.append(
            "This AP is in the catalog (DNAC/NCE/LLDP) but is not drawn on Visio, "
            "so there is no Visio AP IP to show or update."
        )
    elif change == IP_NO_IP_ON_SHAPE:
        unchanged.append(
            "Visio has this AP name, but the drawing has no IP address on that AP."
        )
    elif change == IP_VISIO_ONLY:
        unchanged.append(
            f'Visio shows AP IP "{before}". This AP is not in DNAC, NCE, or LLDP, '
            "so there is no source address to compare or write."
        )
    elif change == IP_NO_TRUSTED:
        bits = []
        if dnac_ip:
            bits.append(f"DNAC {dnac_ip}")
        if nce_ip:
            bits.append(f"NCE {nce_ip}")
        if lldp_ip:
            bits.append(f"LLDP {lldp_ip}")
        detail = (", ".join(bits) if bits else "the controllers disagree or left IP blank")
        unchanged.append(
            f'Visio shows AP IP "{before}". Sources have this AP ({detail}), '
            "but there is no single trusted IP for this vendor pair, "
            "so Visio was left unchanged."
        )
    elif change == IP_NOT_UPDATED:
        if read == "ambiguous":
            unchanged.append(
                "Visio IP was not updated. The shape lists more than one AP "
                "or more than one address, so no single AP IP was chosen."
            )
        elif not ip_auto_ok:
            unchanged.append(
                f'AP IP was not updated. Trusted is "{trusted}" ({trusted_from}). '
                "Visio did not pair this AP name to one AP IP."
            )
        else:
            unchanged.append(
                f'AP IP is still "{before}". Trusted is "{trusted}" ({trusted_from}). '
                "The drawing was not updated in this run."
            )
    else:
        unchanged.append(
            f'AP IP matches the trusted source ("{before}"'
            + (f", {trusted_from}" if trusted_from else "")
            + ")."
        )


# Primary open issue for Status + Next step (first match wins).
_ISSUE_ACTION_PRIORITY: list[tuple[str, str]] = [
    (CODE_PRIOR_CONTRADICTION, NS_PRIOR_CONTRADICTION),
    (CODE_PRIOR_SUBSTANTIVE, NS_PRIOR_SUBSTANTIVE),
    (CODE_SOURCE_CONFLICT, "Sources disagree on uplink — keep Visio, check on-site"),
    (CODE_REACH_SPLIT, "AP status contradicts between controllers"),
    (CODE_STATUS_CHANGED, NS_STATUS_CHANGED),
    (CODE_MAC_CONFLICT, "Wire MAC differs — check AP on-site"),
    (CODE_SAME_SOURCE_DUP, "Same name, different IP/MAC — DNAC/LLDP/NCE repeated record"),
    (CODE_IDENTITY_SPLIT, "Same name, different IP/MAC — review both records"),
    (CODE_SOURCE_IDENTITY, "DNAC/NCE/LLDP identity differs — do not modify Visio"),
    (CODE_SAME_IP_VISIO_NAME, "Same IP, Visio name differs — do not add a second AP"),
    (CODE_SAME_IP_REPLACE, NS_SHARED_IP_OBSOLETE),
    (CODE_DELETE_OLD_DNAC, "Cisco→Huawei migration, numbering issue"),
    (CODE_AP_DOWN, "AP not up — check controller before adding"),
    (CODE_ADD, "Add this AP on Visio"),
    (CODE_MISS_CATALOG, "Add this AP on Visio"),
    (CODE_IP_NO_AP_IN_VISIO, "Add this AP on Visio"),
    (CODE_UNREACHABLE, "Unreachable AP, check again if Visio marked unreachable"),
    (CODE_REVIEW, "Unreachable AP, check again if Visio marked unreachable"),
    (CODE_LLDP, neighbor_context.NS_SWITCH_CDP),
    (CODE_NO_NEIGHBOR, neighbor_context.NS_PORT_CDP),
    (CODE_MANUAL_PORT, "Type interface port on Visio"),
    (CODE_REVIEW_AUTO_PORT, "Review auto-updated"),
    (CODE_REVIEW_AUTO_SOFT, "Review auto-updated"),
    (CODE_PORT_DIFF, "Fix Visio port to match DNAC"),
    (CODE_WEAK_LINK, "Verify Visio name↔port link"),
    (CODE_PORT_RANGE, "1 text box more than 1 AP"),
    (CODE_IP_DIFF, "Fix Visio IP to trusted"),
    (CODE_IP_NO_TRUSTED, "DNAC/LLDP/NCE contradiction"),
    (CODE_IP_SOURCES_DIFFER, "DNAC/NCE/LLDP IP differ"),
    (CODE_VISIO_ONLY, "Visio-only AP"),
    (CODE_IP_VISIO_ONLY, "Visio-only AP"),
    (CODE_MISS_VISIO, "Review unmatched Visio AP"),
    (CODE_SAME_PLACE, "Cisco→Huawei migration, numbering issue"),
    (CODE_NO_AP_IN_NAME, "Visio AP no number"),
    (CODE_STATUS_SPLIT, "AP status contradicts between controllers"),
    (CODE_IP_MISSING_ON_SHAPE, "Add IP on Visio AP"),
    (CODE_FAIL_NAME, "Fix Visio name (edit did not stay)"),
    (CODE_FAIL_PORT, "Fix Visio port (edit did not stay)"),
    (CODE_FAIL_IP, "Fix Visio IP (edit did not stay)"),
    (CODE_FAIL, "Retry Visio edit"),
    (CODE_NOT_APPLIED, "Soft rules pairing"),
    (CODE_MIXED_EXPORT_VERIFY, NS_MIXED_EXPORT),
]


def _primary_open_issue_code(issues: list[str]) -> str:
    """Status line when the row still needs a person (matches Next step priority)."""
    for code, _label in _ISSUE_ACTION_PRIORITY:
        if any(_s(c) == _s(code) for c in issues):
            return _s(code)
    for c in issues:
        if _code_needs_person(c):
            return _s(c)
    return "Needs a person"


def _short_next_step(status: str, issues: list[str], story: dict | None = None) -> str:
    """One short line for Excel readers — not the full What to do / Detail reasons."""
    story = story or {}
    if status == CODE_FINISHED_MATCH:
        return "None — already matched"
    if status == CODE_FINISHED_UPDATED and not any(
        _code_needs_person(c) for c in issues
    ):
        return "None — Visio updated"
    if any(_s(c) == CODE_SOURCE_CONFLICT for c in issues):
        return "Sources disagree on uplink — keep Visio, check on-site"
    if any(_s(c) == CODE_REACH_SPLIT for c in issues):
        return "AP status contradicts between controllers"
    if any(_s(c) == CODE_STATUS_CHANGED for c in issues):
        return NS_STATUS_CHANGED
    if any(_s(c) == CODE_MAC_CONFLICT for c in issues):
        return "Wire MAC differs — check AP on-site"
    if any(_s(c) == CODE_SAME_SOURCE_DUP for c in issues):
        return "Same name, different IP/MAC — DNAC/LLDP/NCE repeated record"
    if any(_s(c) == CODE_IDENTITY_SPLIT for c in issues):
        return "Same name, different IP/MAC — review both records"
    # A Cisco→Huawei same-place pair is one migration, including the Visio
    # row that still shows the old AP number. That outranks a generic
    # "no safe edit" / unreachable label.
    place = story.get("same_place") or {}
    if place.get("cisco_to_huawei") == "yes" and any(
        _s(c) in {CODE_DELETE_OLD_DNAC, CODE_SAME_PLACE} for c in issues
    ):
        if not any(_s(c) == CODE_SOURCE_CONFLICT for c in issues):
            return "Cisco→Huawei migration, numbering issue"
    priority = _ISSUE_ACTION_PRIORITY
    # Visio-only / replacement / unreachable rows with no address → not "Add IP".
    if any(_s(c) == CODE_IP_MISSING_ON_SHAPE for c in issues):
        if any(
            _s(c)
            in {
                CODE_VISIO_ONLY,
                CODE_IP_VISIO_ONLY,
                CODE_MISS_VISIO,
                CODE_SAME_IP_REPLACE,
                CODE_SAME_PLACE,
                CODE_NO_AP_IN_NAME,
                CODE_UNREACHABLE,
                CODE_REVIEW,
            }
            for c in issues
        ):
            for code, label in priority:
                if code == CODE_IP_MISSING_ON_SHAPE:
                    continue
                if any(_s(c) == code for c in issues):
                    return label
        reach = _s((story or {}).get("reachability")).casefold()
        if any(x in reach for x in ("unreachable", "down", "offline")):
            return "Unreachable AP, check again if Visio marked unreachable"
        if not _s((story or {}).get("trusted_ip")):
            return "Visio-only AP"
    for code, label in priority:
        if any(_s(c) == code for c in issues):
            return label
    if _s(status).startswith("Needs a person —"):
        for code, label in _ISSUE_ACTION_PRIORITY:
            if _s(code) == _s(status):
                return label
    if status == "Needs a person" or any(_code_needs_person(c) for c in issues):
        return "See What to do on this row"
    if status == CODE_FINISHED_UPDATED:
        return "None — Visio updated"
    return "None"


def _copy(
    code: str,
    story: dict,
    *,
    dnac_port: str,
    bucket: str,
    reachability: str = "",
) -> tuple[str, str]:
    before = story.get("before_name") or ""
    after = story.get("name_after") or ""
    catalog = story.get("catalog") or after or before
    visio_port = story.get("port_after") or story.get("before_port") or ""
    refused = story.get("refused") or ""

    if code == CODE_FAIL_NAME:
        target = story.get("attempted_name") or catalog
        shape_names = story.get("shape_names") or []
        if len(shape_names) > 1:
            listed = "; ".join(shape_names)
            return (
                f'Split this Visio shape so this AP has its own text box reading "{target}". '
                f"The shape currently lists: {listed}.",
                "04 tried to rewrite that shared shape, and the saved file did not keep a single AP name.",
            )
        if target and target != before:
            return (
                f'Open the Visio shape and set the AP name to "{target}". '
                "The automatic rename did not stay on the file.",
                f'The Visio name is still "{before}". '
                f'04 tried to write "{target}", and the saved drawing did not keep it.'
                + (f" Detail: {refused}" if refused else ""),
            )
        return (
            f'Open the Visio shape for "{before}" and confirm the text matches the catalog name.',
            "04 tried to update this Visio text, and the saved file did not keep the change."
            + (f" Detail: {refused}" if refused else ""),
        )
    if code == CODE_FAIL_PORT:
        target = story.get("attempted_port") or dnac_port or "(the neighbor port)"
        return (
            f'Open the Visio interface box and set the port to "{target}". '
            "The automatic port edit did not stay on the file.",
            f'The interface port is still "{story.get("before_port") or "(blank)"}". '
            f'04 tried to write "{target}", and the saved drawing did not keep it.',
        )
    if code == CODE_FAIL_IP:
        target = story.get("trusted_ip") or story.get("ip_after") or "(the trusted IP)"
        return (
            f'Open the Visio AP shape and set the AP IP to "{target}". '
            "The automatic IP edit did not stay on the file.",
            f'The AP IP is still "{story.get("ip_before") or "(blank)"}". '
            f'04 tried to write "{target}", and the saved drawing did not keep it.',
        )
    if code == CODE_IP_DIFF:
        trusted = story.get("trusted_ip") or ""
        source = story.get("trusted_ip_from") or "trusted source"
        before = story.get("ip_before") or ""
        if not trusted:
            return (
                "Check DNAC IP, NCE IP, and LLDP IP. Do not type an address until one trusted value is clear.",
                "No trusted IP for this vendor pair (Cisco↔DNAC, Huawei↔NCE, cross↔LLDP).",
            )
        if not before:
            return (
                f'Type "{trusted}" ({source}) on this AP IP shape.',
                "Visio has no single replaceable AP IP (blank, several APs, or several addresses).",
            )
        return (
            f'Replace Visio IP "{before}" with "{trusted}" ({source}).',
            f'Visio still shows "{before}"; trusted is "{trusted}" ({source}). Not updated in this run.',
        )
    if code == CODE_IP_ALIGNED:
        before = story.get("ip_before") or story.get("trusted_ip") or ""
        source = story.get("trusted_ip_from") or "trusted source"
        return (
            "No IP action needed.",
            f'Visio IP matches the trusted source ("{before}", {source}).',
        )
    if code == CODE_IP_UPDATED:
        before = story.get("ip_before") or ""
        after = story.get("ip_after") or story.get("trusted_ip") or ""
        source = story.get("trusted_ip_from") or "trusted source"
        return (
            "Confirm the new IP on the drawing if you want a visual check.",
            f'Visio IP was updated from "{before}" to "{after}" ({source}).',
        )
    if code == CODE_IP_SOURCES_DIFFER:
        detail = _s(story.get("ip_source_split")) or "two up sources"
        trusted = _s(story.get("trusted_ip"))
        source = _s(story.get("trusted_ip_from")) or "the trusted source"
        visio_bit = ""
        if trusted and story.get("ip_change") in {IP_UPDATED, IP_ALIGNED}:
            shown = _s(story.get("ip_after")) or trusted
            visio_bit = f' Visio keeps "{shown}" from {source}.'
        return (
            f"Confirm which IP is correct. Up sources disagree: {detail}.{visio_bit} "
            "Leave the Visio address if it is the right one, and correct the other source.",
            f"More than one up source has an IP, and the addresses are not the same ({detail}).",
        )
    if code == CODE_IP_NO_TRUSTED:
        dnac = story.get("dnac_ip") or ""
        nce = story.get("nce_ip") or ""
        lldp = story.get("lldp_ip") or ""
        bits = []
        if dnac:
            bits.append(f"DNAC {dnac}")
        if nce:
            bits.append(f"NCE {nce}")
        if lldp:
            bits.append(f"LLDP {lldp}")
        detail = "; ".join(bits) if bits else "sources disagree or left IP blank"
        return (
            "Decide the correct IP from DNAC/NCE/LLDP (or enable LLDP), then update Visio by hand if needed.",
            f"No single trusted IP ({detail}). Visio was not auto-updated.",
        )
    if code == CODE_IP_VISIO_ONLY:
        before = story.get("ip_before") or ""
        return (
            "Add this AP to DNAC/NCE/LLDP if it should be managed, or leave the Visio IP as documentation only.",
            f'Visio shows IP "{before}", but the AP is not in DNAC, NCE, or LLDP.',
        )
    if code == CODE_IP_MISSING_ON_SHAPE:
        trusted = story.get("trusted_ip") or ""
        source = story.get("trusted_ip_from") or "trusted source"
        if trusted:
            return (
                f'Add IP "{trusted}" ({source}) on the Visio AP if the drawing should show it.',
                "Visio has this AP name, but no IP on that AP.",
            )
        return (
            "Add the AP IP on Visio when you know the correct address.",
            "Visio has this AP name, but no IP on that AP.",
        )
    if code == CODE_IP_NO_AP_IN_VISIO:
        trusted = story.get("trusted_ip") or ""
        return (
            "Add this AP to Visio (name, port, and IP) if it should appear on the drawing.",
            "Catalog has this AP"
            + (f' (trusted IP "{trusted}")' if trusted else "")
            + ", but Visio has no such AP — so there is no Visio IP to show.",
        )
    if code == CODE_FAIL:
        target = story.get("attempted_name") or catalog
        detail = refused or "the shape could not be edited"
        return (
            f'Open the Visio shape and set the AP name to "{target}" by hand.',
            f"Visio was not modified. The automatic edit was refused ({detail}).",
        )
    if code == CODE_NO_NEIGHBOR:
        if story.get("name_change") == "Changed":
            why = (
                f'04 changed the Visio name from "{before}" to "{after}". '
                "That corrects the name only. There is no trusted neighbor port, so the "
                f'interface on the drawing ("{visio_port or "(blank)"}") was not '
                "updated and was not checked. A person still has to confirm the port."
            )
        else:
            why = (
                "There is no trusted neighbor port, so the interface was not written from "
                f'the catalog. The port on the drawing is "{visio_port or "(blank)"}" '
                "and it still has to be confirmed by a person."
            )
        return (
            "Do not treat this AP as finished. Enable CDP/LLDP on the access "
            "switch so a trusted neighbor port is learned, confirm which interface "
            "the AP uses, and write that port on the Visio interface box.",
            why,
        )
    if code == CODE_PORT_DIFF:
        return (
            f'Set the Visio interface port to the neighbor port "{dnac_port}". '
            f'It is still "{visio_port}".',
            "A trusted neighbor port is on file, and the Visio interface was not brought "
            "into line with it. The name edit, if any, does not fix the port.",
        )
    if code == CODE_WEAK_LINK:
        return (
            "Verify on the Visio page which interface label belongs to this AP name "
            f'(neighbor port is "{dnac_port}"'
            + (f'; Visio currently shows "{visio_port}"' if visio_port else "")
            + ").",
            "The name↔port link came from weak geometry (nearest/order). "
            "Matching DNAC text alone is not enough to mark Finished.",
        )
    if code == CODE_REVIEW_AUTO_PORT:
        return (
            f'Review the auto-updated Visio port (now "{visio_port}"; '
            f'neighbor/DNAC is "{dnac_port}"). Confirm the name↔port link on the page.',
            "Port differed from DNAC/LLDP so Visio was updated first. "
            "The name↔port geometry was uncertain (weak link or mutual swap), "
            "so a person should confirm the connection.",
        )
    if code == CODE_REVIEW_AUTO_SOFT:
        return (
            f'Review the soft Path A auto-edit on Visio '
            f'(name now "{_s(after or before or catalog)}"'
            + (f'; port now "{visio_port}"' if visio_port else "")
            + "). Confirm this near-miss pair is the right shape.",
            "This AP was not hard-paired. Soft Path A recommend was written "
            "because --soft was enabled. Soft pairs are never Finished — "
            "a person must confirm the link.",
        )
    if code == CODE_NOT_APPLIED:
        return (
            f'Change the Visio AP name from "{before or "(blank)"}" to "{catalog}".',
            "The catalog name and the Visio name differ. An automatic rename was "
            "planned, and it was not written to the Visio file.",
        )
    if code == CODE_ADD:
        port_bit = (
            f' When you add it, use neighbor port "{dnac_port}".'
            if dnac_port
            else " There is no trusted neighbor port yet, so enable CDP/LLDP before you type the interface."
        )
        return (
            "Add this AP to the Visio drawing." + port_bit,
            "This AP is in the catalog and there is no Visio shape for it, so nothing could be edited on the drawing.",
        )
    if code == CODE_UNREACHABLE:
        return (
            "Leave this AP off the drawing until it is reachable. Then add it to Visio.",
            "This AP is in the catalog and it is unreachable, so it was left off Visio on purpose.",
        )
    if code == CODE_AP_DOWN:
        return (
            "Check why this AP is not up in DNAC/NCE/LLDP (power, cabling, replacement, "
            "decommission). Add it to the Visio drawing only after it comes up, or after "
            "you confirm on-site that it is a real working AP.",
            "Every controller source that knows this AP reports it down (Unreachable / "
            "Offline / Non-registered), so adding it to the map now would draw a "
            "non-working AP.",
        )
    if code == CODE_SAME_SOURCE_DUP:
        related = _s(story.get("related_ap_names") or story.get("review_tag"))
        delete_in = _s(story.get("potential_delete_in"))
        tags = _s(story.get("controller_tags") or story.get("dnac_tags") or story.get("lifecycle_tags"))
        tag_bit = (
            f" See Controller tags: {tags}."
            if tags
            else ""
        )
        if delete_in.startswith("Yes ("):
            ctrl = delete_in[5:-1]
        else:
            faux = {
                "sources_present": story.get("sources_present"),
                "in_DNAC": story.get("in_DNAC"),
                "in_NCE": story.get("in_NCE"),
                "in_LLDP": story.get("in_LLDP"),
            }
            ctrl = _delete_source_label(faux, None) or "DNAC"
        mark_bit = f" ({delete_in})" if delete_in else ""
        return (
            f"Delete this duplicate AP record in {ctrl}{mark_bit}.{tag_bit} "
            "Do not add a second Visio shape — the other same-name record (usually "
            "the reachable / LLDP-backed one) already covers the live AP.",
            "Two catalog rows share the same hostname inside one source "
            "(DNAC, NCE, or LLDP) but IP and/or MAC differ — a repeated inventory record. "
            "Twin conflict / Twin hint name which field differs."
            + (f" Related: {related}." if related else ""),
        )
    if code == CODE_IDENTITY_SPLIT:
        related = _s(story.get("related_ap_names") or story.get("review_tag"))
        delete_in = _s(story.get("potential_delete_in"))
        delete_bit = (
            f" Potential delete in column: {delete_in}."
            if delete_in
            else ""
        )
        return (
            "Do not add a second Visio shape. The same AP name exists on another "
            "catalog row with a different IP and/or MAC (often Cisco DNAC leftover vs "
            "Huawei NCE+LLDP live). The live twin already covers Visio. "
            "Read Twin conflict, Twin hint, and Controller tags."
            + delete_bit,
            "Catalog identity split: same hostname, different IP and/or MAC, so these "
            "are not one AP. Twin conflict names IP vs MAC."
            + (f" Related: {related}." if related else ""),
        )
    if code == CODE_MAC_CONFLICT:
        detail = _s(story.get("mac_conflict"))
        return (
            "Do not change this Visio AP. The MAC the AP broadcasts on the wire "
            "does not match the MAC in DNAC or NCE, so a different physical AP is "
            "on this port. Check on-site which AP this is, fix the controller "
            "record, then re-run.",
            "The wire MAC is observed from the AP itself and cannot be typed by a "
            "person. It matches no controller record for this name."
            + (f" {detail}." if detail else ""),
        )
    if code == CODE_MAC_VERIFIED:
        verdict = _s(story.get("mac_verdict"))
        other = "DNAC" if verdict == "NCE" else "NCE"
        return (
            "",
            f"The wire MAC equals the {verdict} MAC, so {verdict} owns the live AP "
            f"and the {other} record is old hardware. The trusted values come from "
            f"{verdict} and LLDP.",
        )
    if code == CODE_REACH_SPLIT:
        conflict = story.get("controller_status_conflict") or {}
        summary = _controller_status_conflict_label(conflict) or _s(
            story.get("Controller status")
        )
        up_side = _s(conflict.get("up_side") or "the up source(s)")
        down_side = _s(conflict.get("down_side") or "the down source(s)")
        split = (conflict.get("status_split") or story.get("status_split")) or {}
        up_status = _s(split.get("up_status"))
        down_status = _s(split.get("down_status"))
        port = _s(split.get("port_used"))
        port_from = _s(split.get("port_from"))
        detail = _s(story.get("reach_split"))
        what = (
            f"Controller status conflict: {summary}. "
            f"Trust {up_side} for live inventory on the drawing when name/IP/port "
            f"follow the trusted rules already applied in this run. "
            f"Fix or retire the stale record on {down_side}"
            + (f" ({down_status})" if down_status else "")
            + " after you confirm on-site."
        )
        if port:
            what += f' The trusted interface on this row is "{port}"' + (
                f" from {port_from}." if port_from else "."
            )
        elif not split:
            what += (
                " If Visio already matches the trusted up-side values, leave the "
                "drawing as-is — this row stays open until controllers agree."
            )
        why = (
            f"{up_side} reports this AP as up"
            + (f" ({up_status})" if up_status else "")
            + f" while {down_side} reports down"
            + (f" ({down_status})" if down_status else "")
            + ". The drawing may already follow the live side, but status must be "
            "reconciled in DNAC/NCE before this row can close."
        )
        if detail:
            why += f" {detail}."
        return (what, why)
    if code == CODE_STATUS_CHANGED:
        detail = _s(story.get("status_change_detail"))
        what = (
            "A controller reported different reachability since the last saved snapshot. "
            "Confirm outage, migration, or stale export before changing Visio or deleting "
            "inventory."
        )
        if detail:
            what += f" Detail: {detail}."
        return (
            what,
            "Day-over-day status diff (not the same as same-run DNAC vs LLDP reach split).",
        )
    if code == CODE_SOURCE_CONFLICT:
        detail = _s(story.get("source_conflict"))
        return (
            "Do not change anything on Visio for this AP yet — keep the original "
            "Visio name and interface port. Open DNAC, NCE and the CDP/LLDP neighbor, "
            "find which uplink is the real one, fix the wrong source, then re-run the "
            "pipeline. Edit Visio only after the sources agree."
            + (f" Conflict seen: {detail}." if detail else ""),
            "This AP is known to more than one source (DNAC / LLDP / NCE), the sources "
            "are up, but they point at different switch ports, so no source can be "
            "trusted to rewrite the drawing. Visio was left untouched on purpose.",
        )
    if code == CODE_LLDP:
        return (
            "Enable CDP/LLDP on the access switch. After DNAC shows the neighbor, write that interface port on the Visio box.",
            "This AP is up, and DNAC has no neighbor port, so the interface could not be copied onto Visio. Visio was not given a port.",
        )
    if code == CODE_VISIO_ONLY:
        return (
            "Open this Visio shape and confirm the hostname. Rename it to the matching catalog AP, or remove the shape if it is not a real AP.",
            "This name is on Visio only. It is not in DNAC, NCE, or LLDP, so it could not be matched or renamed automatically.",
        )
    if code == CODE_NO_AP_IN_NAME:
        return (
            "Rename this Visio label so the hostname includes the AP number, for example AP1, AP2. "
            "Then match it again to DNAC, NCE, or LLDP. Remove the shape if it is not an AP. "
            "If the catalog name also has no AP number, fix the controller hostname too.",
            "This hostname looks like an AP path (site/floor/closet) but has no APn token. "
            "Matching the catalog is not enough when the shared name still lacks an AP number.",
        )
    if code == CODE_MANUAL_PORT:
        return (
            "Type the interface port on the Visio text box. Enable CDP/LLDP first if DNAC does not show a neighbor.",
            "The AP is on Visio without an interface port, and the catalog has no port to copy, so the port was not written.",
        )
    if code == CODE_MISS_CATALOG:
        return (
            "Find this catalog AP on the drawings or add it to Visio. It was missing from the match list.",
            "This AP is in DNAC, NCE, or LLDP and was not on the alignment list or the 04 edit list.",
        )
    if code == CODE_MISS_VISIO:
        return (
            "Confirm this Visio label is a real AP. Then match it to a catalog name, or remove it.",
            "This AP is on a Visio drawing and was not on the alignment list or the 04 edit list.",
        )
    if code == CODE_REVIEW:
        same_name = bool(before) and before.casefold() == (catalog or "").casefold()
        down = "unreachable" in (reachability or "").casefold()
        if same_name and not dnac_port and (down or not (reachability or "").strip()):
            port_bit = (
                f'The interface still drawn is "{visio_port}". DNAC has no neighbor, so that port was not checked.'
                if visio_port
                else "The Visio shape has no interface port."
            )
            return (
                "Open this Visio shape. The name already matches the catalog, and the script left the drawing unchanged. "
                "Check whether the shape is marked device down. Delete the shape if this AP should come off the map. "
                "Leave the shape if that down mark is the record you want to keep.",
                "This AP is already on Visio and in the catalog, and the two names are the same. "
                "The controller reports the AP unreachable, and DNAC has no neighbor port, so nothing was written. "
                + port_bit,
            )
        return (
            "Open the Visio shape and compare it with the catalog row. The script did not change this drawing. "
            "Set the name and the port yourself if they should match.",
            "The script had no safe edit for this AP, so Visio was left unchanged.",
        )
    if code == CODE_PORT_RANGE:
        info = story.get("port_range") or {}
        shown = info.get("shown") or "a port range"
        ports = info.get("ports") or []
        names = story.get("label_names") or []
        port_list = ", ".join(ports)
        if len(names) >= 2:
            listed = "; ".join(names)
            return (
                f'This Visio shape writes the interface as "{shown}". '
                "That is one range, not one port per AP. Split the shape so each AP has its own port"
                + (f" ({port_list}). " if port_list else ". ")
                + f"The names on that shape are: {listed}.",
                "The AP stays paired with DNAC, NCE, or LLDP. This label is not the standard "
                "one-AP, one-port format, so it is not finished. A person separates the ports. "
                "The script does not rewrite that shared range.",
            )
        return (
            f'Replace the Visio interface "{shown}" with the single port this AP uses'
            + (f" (the range covers {port_list})." if port_list else "."),
            "A port written as a range is not the standard Visio format. "
            "The AP stays paired, and a person confirms the one interface.",
        )
    if code == CODE_STATUS_SPLIT:
        info = story.get("status_split") or {}
        dnac_status = info.get("dnac_status") or "(blank)"
        nce_status = info.get("nce_status") or "(blank)"
        up = info.get("up_side") or "the up side"
        up_status = info.get("up_status") or ""
        down = info.get("down_side") or "the other side"
        down_status = info.get("down_status") or ""
        port = info.get("port_used") or ""
        port_from = info.get("port_from") or ""
        pair = f"{dnac_status} (DNAC), {nce_status} (NCE)"
        what = (
            f"Controller status is {pair}. "
            f"They do not agree. The Visio interface follows the side that is up ({up}"
            + (f", {up_status}" if up_status else "")
            + "). "
        )
        if port and port_from == "LLDP" and up == "NCE":
            what += (
                f'The up side does not store a switch port, so the interface used is the LLDP neighbor "{port}". '
            )
        elif port and port_from == "DNAC" and up == "DNAC":
            what += f'The interface used is the DNAC port "{port}". '
        elif port and port_from == "DNAC" and up != "DNAC":
            what += (
                f'The DNAC port "{port}" is from the side that is down, so it is not copied onto Visio. '
            )
        elif port:
            what += f'The interface used is "{port}" from {port_from}. '
        else:
            what += "Neither side has a trusted switch port yet, so no interface was copied from the down controller. "
        what += "Confirm which controller record is the live AP."
        return (
            what,
            f"{down} reports {down_status} and {up} reports {up_status} for this same AP name. "
            "The two records stay one AP. The drawing can still be updated from the up side, "
            "and this tag stays until a person checks the disagreement.",
        )
    if code == CODE_SAME_PLACE:
        info = story.get("same_place") or {}
        up_name = info.get("up_name") or "the up AP"
        down_name = info.get("down_name") or "the down AP"
        ip = info.get("ip") or "(no IP)"
        up_port = info.get("up_port") or ""
        visio_port = info.get("visio_port") or ""
        slot = info.get("port_slot") or ""
        port_bit = ""
        if up_port and visio_port and slot:
            port_bit = (
                f' Visio port "{visio_port}" and the up side port "{up_port}" '
                f"are the same slot {slot}."
            )
        elif up_port or visio_port:
            port_bit = (
                f' Ports on file: Visio "{visio_port or "(none)"}", '
                f'up side "{up_port or "(none)"}".'
            )
        return (
            f"Do not add a second Visio shape. {up_name} is up and {down_name} is down "
            f"for the same closet, the same room, and IP {ip}.{port_bit} "
            f'If the up AP replaced the down AP, rename the existing Visio shape to "{up_name}".',
            "These two catalog names are one place with two AP numbers. "
            f'The other name is "{info.get("other_name") or ""}". '
            "The names were not hardcoded. The closet, the room text, and the IP matched, "
            "and only one side is up.",
        )
    if code == CODE_DELETE_OLD_DNAC:
        info = story.get("same_place") or {}
        up_name = info.get("up_name") or "the Huawei AP"
        down_name = info.get("down_name") or story.get("catalog") or "this AP"
        ip = info.get("ip") or "(no IP)"
        slot = info.get("port_slot") or ""
        slot_bit = f" The Visio port and the Huawei port are both slot {slot}." if slot else ""
        return (
            f'Delete "{down_name}" in DNAC. '
            f'The Cisco AP was replaced by the Huawei AP "{up_name}". '
            f"They use the same closet, the same room, and IP {ip}.{slot_bit}",
            "DNAC still has the old Cisco AP, and that AP is down. "
            "NCE has the new Huawei AP, and that AP is up. "
            "This is a Cisco to Huawei change. "
            "Delete the old AP in DNAC. Do not add a second Visio shape.",
        )
    if code == CODE_SAME_IP_REPLACE:
        info = story.get("same_ip_replace") or {}
        up_name = info.get("up_name") or "the up AP"
        down_name = info.get("down_name") or "the down AP"
        ip = info.get("ip") or "(no IP)"
        catalog_name = _s(story.get("catalog")).casefold()
        is_down = catalog_name == _s(down_name).casefold()
        cisco = info.get("cisco_to_huawei") == "yes"
        vendor_bit = (
            " The down side is Cisco-only in DNAC and the up side is Huawei-only in NCE."
            if cisco
            else ""
        )
        delete_in = _s(story.get("potential_delete_in"))
        delete_bit = (
            f" Potential delete in column: {delete_in}."
            if delete_in
            else ""
        )
        if is_down:
            what = (
                f'The old AP "{down_name}" is unreachable; its IP {ip} is now used by '
                f'the live AP "{up_name}".{vendor_bit} '
                "Do not add a second Visio shape — keep Visio on the live name. "
                f"Confirm the replacement on-site, then delete the old unreachable record."
                f"{delete_bit}"
            )
        else:
            what = (
                f'Live AP "{up_name}" reuses IP {ip} that still belongs to unreachable '
                f'"{down_name}" in a controller.{vendor_bit} '
                "Keep Visio on this live name; after you confirm the replacement, "
                f"delete the old unreachable record.{delete_bit}"
            )
        return (
            what,
            "Same IP, two AP names: the old AP is dead/unreachable and the IP was "
            "reassigned to a new AP. This is a likely replacement, not proof of the "
            f'same closet. The other name is "{info.get("other_name") or ""}".',
        )
    if code == CODE_FINISHED_UPDATED:
        return (
            "",
            "Visio text was updated, and DNAC has a neighbor port. "
            "The before/after record is on the Modified sheet.",
        )
    if code == CODE_FINISHED_MATCH:
        return (
            "",
            "Visio already had the catalog AP name and interface. Nothing was written.",
        )
    return ("Review this AP by hand.", "Visio was not given an automatic edit.")


def _bucket_code(bucket: str, *, potential_high: bool = False) -> str:
    if bucket == "VISIO_ONLY_REVIEW" and potential_high:
        return CODE_NO_AP_IN_NAME
    return {
        "ADD_TO_VISIO": CODE_ADD,
        "DO_NOT_ADD_UNREACHABLE": CODE_UNREACHABLE,
        "ENABLE_LLDP": CODE_LLDP,
        "VISIO_ONLY_REVIEW": CODE_VISIO_ONLY,
        "REVIEW": CODE_REVIEW,
        "MANUAL_PORT_ON_VISIO": CODE_MANUAL_PORT,
        "SOURCE_CONFLICT_REVIEW": CODE_SOURCE_CONFLICT,
        "REACH_SPLIT_REVIEW": CODE_REACH_SPLIT,
        "MAC_CONFLICT_REVIEW": CODE_MAC_CONFLICT,
        "IDENTITY_SPLIT_REVIEW": CODE_IDENTITY_SPLIT,
        "SAME_SOURCE_DUP_REVIEW": CODE_SAME_SOURCE_DUP,
        "SAME_IP_CROSS_NAME_REVIEW": CODE_SAME_IP_REPLACE,
    }.get(bucket, CODE_REVIEW)


def _issues_for(
    *,
    story: dict,
    bucket: str,
    on_modified: bool,
    on_good: bool,
    on_nm: bool,
    dnac_port: str,
    ml,
    action: dict | None,
) -> list[str]:
    issues: list[str] = []
    if story["name_change"] == "Did not stay":
        issues.append(CODE_FAIL_NAME)
    if story["port_change"] == "Did not stay":
        issues.append(CODE_FAIL_PORT)
    # IP problems count as open issues (so the row is not only "Finished").
    _ip_problem = {
        IP_DID_NOT_STAY: CODE_FAIL_IP,
        "Did not stay": CODE_FAIL_IP,
        IP_NOT_UPDATED: CODE_IP_DIFF,
        "Cannot modify": CODE_IP_DIFF,
        IP_NO_TRUSTED: CODE_IP_NO_TRUSTED,
        "No trusted IP": CODE_IP_NO_TRUSTED,
        IP_VISIO_ONLY: CODE_IP_VISIO_ONLY,
        "Visio only": CODE_IP_VISIO_ONLY,
        IP_NO_IP_ON_SHAPE: CODE_IP_MISSING_ON_SHAPE,
        IP_NO_AP_IN_VISIO: CODE_IP_NO_AP_IN_VISIO,
    }
    ip_ch = _s(story.get("ip_change"))
    if ip_ch in _ip_problem and _ip_problem[ip_ch] not in issues:
        issues.append(_ip_problem[ip_ch])
    if (
        not issues
        and story.get("refused")
        and story["name_change"] != "Changed"
    ):
        issues.append(CODE_FAIL)
    # Cross-source uplink conflict always surfaces, even when other codes
    # (e.g. IP differs) also fired — nothing may be touched on this AP.
    if bucket == "SOURCE_CONFLICT_REVIEW" and CODE_SOURCE_CONFLICT not in issues:
        issues.insert(0, CODE_SOURCE_CONFLICT)
    if bucket == "REACH_SPLIT_REVIEW" and CODE_REACH_SPLIT not in issues:
        issues.insert(0, CODE_REACH_SPLIT)
    if bucket == "MAC_CONFLICT_REVIEW" and CODE_MAC_CONFLICT not in issues:
        issues.insert(0, CODE_MAC_CONFLICT)
    if bucket == "IDENTITY_SPLIT_REVIEW" and CODE_IDENTITY_SPLIT not in issues:
        issues.insert(0, CODE_IDENTITY_SPLIT)
    if bucket == "SAME_SOURCE_DUP_REVIEW" and CODE_SAME_SOURCE_DUP not in issues:
        issues.insert(0, CODE_SAME_SOURCE_DUP)
    if bucket == "SAME_IP_CROSS_NAME_REVIEW" and CODE_SAME_IP_REPLACE not in issues:
        issues.insert(0, CODE_SAME_IP_REPLACE)
    if on_modified and not _real_port(dnac_port):
        issues.append(CODE_NO_NEIGHBOR)
    vis_key = _port_key(ml, story.get("port_after") or story.get("before_port") or "")
    dn_key = _port_key(ml, dnac_port)
    if (
        on_modified
        and dn_key
        and vis_key
        and vis_key != dn_key
        and story["port_change"] != "Changed"
        and CODE_FAIL_PORT not in issues
    ):
        issues.append(CODE_PORT_DIFF)
    if not issues:
        pot_high = _is_potential_high(story) or _is_potential_high(action)
        if bucket in HF_ALWAYS:
            issues = [_bucket_code(bucket, potential_high=pot_high)]
        elif bucket == "AUTO_EDIT_READY" and not on_modified and not on_good:
            # Often the real gap is port (names already match) — not a rename.
            name_before = _s(story.get("before_name"))
            catalog = _s(story.get("catalog"))
            names_same = bool(
                name_before
                and catalog
                and _norm(ml, name_before) == _norm(ml, catalog)
            )
            port_gap = bool(dn_key and vis_key and vis_key != dn_key)
            if names_same and port_gap:
                issues = [CODE_PORT_DIFF]
            elif names_same and not port_gap:
                issues = [CODE_REVIEW]
            else:
                issues = [CODE_NOT_APPLIED]
        elif on_nm and not on_modified and not on_good and _edit_failed_text(action):
            issues = [CODE_FAIL]
        elif on_modified:
            issues = [CODE_FINISHED_UPDATED]
        elif on_good or bucket in {"ALIGNED", "SWITCH_DIFF_REVIEW"}:
            issues = [CODE_FINISHED_MATCH]
        elif on_nm and bucket in OK_ALIGN:
            issues = [CODE_FINISHED_MATCH]
        elif bucket == "AUTO_EDIT_READY" and on_good:
            issues = [CODE_FINISHED_MATCH]
        else:
            issues = [CODE_REVIEW]
    if story.get("port_range") and CODE_PORT_RANGE not in issues:
        issues.append(CODE_PORT_RANGE)
    # Unreachable + missing Visio IP should surface as unreachable, not "Add IP".
    reach = _s(story.get("reachability")).casefold()
    if (
        any(_s(c) == CODE_IP_MISSING_ON_SHAPE for c in issues)
        and any(x in reach for x in ("unreachable", "down", "offline"))
        and CODE_UNREACHABLE not in issues
    ):
        issues.insert(0, CODE_UNREACHABLE)
    # Uncertain link tag after modify-first port write → review, do not pretend rename.
    review_tag = _s(
        story.get("link_review_tag")
        or (action or {}).get("link_review_tag")
    )
    if not review_tag:
        skip = _s((action or {}).get("skip_reason") or story.get("skip_reason"))
        low = skip.casefold()
        if "tag for review" in low and "swap" in low:
            review_tag = "review_port_swap"
        elif "tag for review" in low and "weak" in low:
            review_tag = "review_weak_link"
        elif "detect-only" in low or "loose_harvest" in low:
            review_tag = "review_loose_link"
        elif "applied with --soft" in low or "review_soft_path_a" in low:
            review_tag = "review_soft_path_a"
        elif _s((action or {}).get("soft_applied") or story.get("soft_applied")) == "yes":
            review_tag = "review_soft_path_a"
    if (
        review_tag in {"review_weak_link", "review_port_swap", "review_loose_link"}
        and _s(story.get("port_change")) == "Changed"
        and CODE_REVIEW_AUTO_PORT not in issues
    ):
        issues = [
            c
            for c in issues
            if c
            not in {
                CODE_FINISHED_MATCH,
                CODE_FINISHED_UPDATED,
                CODE_NOT_APPLIED,
                CODE_WEAK_LINK,
                CODE_PORT_DIFF,
            }
        ]
        issues.insert(0, CODE_REVIEW_AUTO_PORT)
    # Soft Path A writes (--soft): a stayed write is a normal Visio update.
    # A planned write that did not stay stays Needs a person.
    if review_tag == "review_soft_path_a" and CODE_REVIEW_AUTO_SOFT not in issues:
        soft_wrote = (
            on_modified
            or _s(story.get("port_change")) == "Changed"
            or _s(story.get("name_change")) == "Changed"
            or _visio_was_modified(story, issues)
        )
        if soft_wrote:
            issues = [
                c
                for c in issues
                if c
                not in {
                    CODE_REVIEW_AUTO_SOFT,
                    CODE_NOT_APPLIED,
                    CODE_WEAK_LINK,
                    CODE_PORT_DIFF,
                }
            ]
            if CODE_FINISHED_UPDATED not in issues:
                issues.insert(0, CODE_FINISHED_UPDATED)
        elif on_nm:
            issues = [
                c
                for c in issues
                if c
                not in {
                    CODE_FINISHED_MATCH,
                    CODE_FINISHED_UPDATED,
                    CODE_NOT_APPLIED,
                    CODE_WEAK_LINK,
                    CODE_PORT_DIFF,
                }
            ]
            if CODE_NOT_APPLIED not in issues and CODE_FAIL not in issues:
                issues.insert(0, CODE_REVIEW_AUTO_SOFT)
    # Weak Visio geometry (nearest / order): do not fake a rename failure.
    # To close as Finished, the weak name↔port link must be proven by BOTH
    # the Visio port matching DNAC/LLDP/NCE AND the Visio IP matching the
    # trusted IP. Port-only agreement can belong to a swapped pair or a
    # duplicated AP number, so it stays as a Verify name↔port link row.
    pair_method = _s(story.get("visio_pair_method"))
    _plt = _s(story.get("port_linkage_tier") or story.get("visio_port_linkage_tier"))
    _pc = _s(story.get("pair_confidence") or story.get("visio_pair_confidence"))
    _loose = visio_pair_detect_only(pair_method, _plt, _pc)
    if (
        (pair_method and not visio_link_auto_edit_ok(pair_method, _plt, _pc))
        or _loose
    ) and CODE_REVIEW_AUTO_PORT not in issues:
        issues = [
            c
            for c in issues
            if c
            not in {
                CODE_FINISHED_MATCH,
                CODE_FINISHED_UPDATED,
                CODE_NOT_APPLIED,
            }
        ]
        vis_key = _port_key(
            ml, story.get("port_after") or story.get("before_port") or ""
        )
        dn_key = _port_key(ml, dnac_port)
        port_corroborated = bool(vis_key and dn_key and vis_key == dn_key)
        trusted_ip = normalize_ip(_s(story.get("trusted_ip")))
        visio_ip = normalize_ip(_s(story.get("ip_after") or story.get("ip_before")))
        ip_corroborated = bool(trusted_ip) and trusted_ip == visio_ip
        if port_corroborated and ip_corroborated:
            if not any(_code_needs_person(c) for c in issues):
                if on_modified or _visio_was_modified(story, issues):
                    issues.insert(0, CODE_FINISHED_UPDATED)
                else:
                    issues.insert(0, CODE_FINISHED_MATCH)
        elif CODE_WEAK_LINK not in issues and CODE_PORT_DIFF not in issues:
            issues.insert(0, CODE_WEAK_LINK)
    if story.get("same_place"):
        info = story.get("same_place") or {}
        catalog_name = _s(story.get("catalog")).casefold()
        down_name = _s(info.get("down_name")).casefold()
        delete_old = (
            info.get("cisco_to_huawei") == "yes"
            and bool(info.get("port_slot"))
            and catalog_name == down_name
        )
        if delete_old:
            issues = [
                code
                for code in issues
                if code
                not in {
                    CODE_ADD,
                    CODE_MISS_CATALOG,
                    CODE_IP_NO_AP_IN_VISIO,
                    CODE_AP_DOWN,
                    CODE_NO_NEIGHBOR,
                    CODE_UNREACHABLE,
                    CODE_REVIEW,
                    CODE_NOT_APPLIED,
                    CODE_SAME_PLACE,
                    CODE_FINISHED_UPDATED,
                    CODE_FINISHED_MATCH,
                    CODE_LLDP,
                }
            ]
            issues.append(CODE_DELETE_OLD_DNAC)
        else:
            # Up side (and any same-place row that is not the old Cisco name).
            # A Cisco→Huawei pair must not keep the generic review label, which
            # the Next step column prints as "Unreachable AP".
            drop = {CODE_ADD}
            if info.get("cisco_to_huawei") == "yes":
                drop |= {
                    CODE_UNREACHABLE,
                    CODE_REVIEW,
                    CODE_NOT_APPLIED,
                    CODE_AP_DOWN,
                }
            issues = [code for code in issues if code not in drop and code != CODE_SAME_PLACE]
            issues.insert(0, CODE_SAME_PLACE)
        if not issues:
            issues = [CODE_DELETE_OLD_DNAC if delete_old else CODE_SAME_PLACE]
    info_ip = story.get("same_ip_replace") or {}
    if info_ip and not story.get("same_place"):
        catalog_name = _s(story.get("catalog")).casefold()
        down_name = _s(info_ip.get("down_name")).casefold()
        is_down = bool(catalog_name) and catalog_name == down_name
        weak = {
            CODE_UNREACHABLE,
            CODE_ADD,
            CODE_REVIEW,
            CODE_LLDP,
            CODE_NO_NEIGHBOR,
        }
        if is_down:
            issues = [code for code in issues if code not in weak]
            if CODE_SAME_IP_REPLACE not in issues:
                issues.append(CODE_SAME_IP_REPLACE)
        elif CODE_ADD in issues:
            issues = [code for code in issues if code != CODE_ADD]
            if CODE_SAME_IP_REPLACE not in issues:
                issues.append(CODE_SAME_IP_REPLACE)
        if not issues:
            issues = [CODE_SAME_IP_REPLACE]
    if _real_port(dnac_port):
        issues = [code for code in issues if code not in {CODE_NO_NEIGHBOR, CODE_LLDP}]
        if not issues:
            issues = [CODE_FINISHED_UPDATED if on_modified else CODE_FINISHED_MATCH]
    _apply_controller_status_contradiction_issues(story, issues)
    # Always keep a readable IP tag (aligned / updated / problem).
    on_visio = bool(_s(story.get("before_name")) or _s(story.get("name_after")))
    for ip_code in _ip_followup_codes(story):
        if (
            bucket == "SAME_SOURCE_DUP_REVIEW"
            and not on_visio
            and ip_code in {CODE_IP_ALIGNED, CODE_IP_UPDATED}
        ):
            continue
        if ip_code not in issues:
            issues.append(ip_code)
    # Up sources with different IPs stay open even after a trusted IP was written.
    if _s(story.get("ip_source_split")) and CODE_IP_SOURCES_DIFFER not in issues:
        issues.append(CODE_IP_SOURCES_DIFFER)
    # DNAC/NCE/LLDP disagree on MAC, IP, or name: keep Visio unchanged.
    story_bucket = _s(story.get("story_bucket") or story.get("_story_bucket") or story.get("bucket"))
    if (
        _s(story.get("source_identity_mismatch"))
        or story_bucket.startswith("Review [DNAC/NCE/LLDP identity differs")
    ):
        drop = {
            CODE_FINISHED_MATCH,
            CODE_FINISHED_UPDATED,
            CODE_PORT_DIFF,
            CODE_IP_DIFF,
            CODE_REVIEW,
            CODE_UNREACHABLE,
            CODE_NOT_APPLIED,
            CODE_ADD,
            CODE_AP_DOWN,
        }
        issues = [code for code in issues if code not in drop and code != CODE_SOURCE_IDENTITY]
        issues.insert(0, CODE_SOURCE_IDENTITY)
    if story_bucket.startswith("Review [same IP — Visio name differs"):
        drop = {
            CODE_FINISHED_MATCH,
            CODE_FINISHED_UPDATED,
            CODE_PORT_DIFF,
            CODE_IP_DIFF,
            CODE_REVIEW,
            CODE_UNREACHABLE,
            CODE_NOT_APPLIED,
            CODE_ADD,
            CODE_AP_DOWN,
            CODE_LLDP,
            CODE_NO_NEIGHBOR,
            CODE_MISS_CATALOG,
            CODE_IP_NO_AP_IN_VISIO,
        }
        issues = [code for code in issues if code not in drop and code != CODE_SAME_IP_VISIO_NAME]
        issues.insert(0, CODE_SAME_IP_VISIO_NAME)
    # Wire MAC matches no controller MAC: nothing about this AP is trusted.
    if _s(story.get("mac_conflict")):
        drop = {
            CODE_FINISHED_MATCH,
            CODE_FINISHED_UPDATED,
            CODE_PORT_DIFF,
            CODE_IP_DIFF,
            CODE_REVIEW,
            CODE_UNREACHABLE,
            CODE_NOT_APPLIED,
            CODE_ADD,
            CODE_AP_DOWN,
        }
        issues = [code for code in issues if code not in drop and code != CODE_MAC_CONFLICT]
        issues.insert(0, CODE_MAC_CONFLICT)
    # Wire MAC proved the owner: show the proof as an informational reason.
    if _s(story.get("mac_verdict")) in {"NCE", "DNAC"} and CODE_MAC_VERIFIED not in issues:
        issues.append(CODE_MAC_VERIFIED)
    # Same hostname split into two catalog identities (different IP/MAC).
    # Only rewrite the unpaired twin (bucket IDENTITY_SPLIT / add / enable LLDP).
    # The live paired sibling keeps its normal Finished / edit outcome.
    id_class = _s(story.get("identity_class"))
    # Only the stale twin (align bucket already chose delete/repeat) is rewritten.
    # The live LLDP-backed twin keeps Finished / Add / Enable LLDP as usual.
    if bucket == "SAME_SOURCE_DUP_REVIEW":
        drop = {
            CODE_ADD,
            CODE_MISS_CATALOG,
            CODE_IP_NO_AP_IN_VISIO,
            CODE_LLDP,
            CODE_NO_NEIGHBOR,
            CODE_AP_DOWN,
            CODE_FINISHED_MATCH,
            CODE_FINISHED_UPDATED,
            CODE_IDENTITY_SPLIT,
            CODE_STATUS_SPLIT,
        }
        issues = [c for c in issues if c not in drop and c != CODE_SAME_SOURCE_DUP]
        issues.insert(0, CODE_SAME_SOURCE_DUP)
    elif bucket == "IDENTITY_SPLIT_REVIEW":
        drop = {
            CODE_ADD,
            CODE_MISS_CATALOG,
            CODE_IP_NO_AP_IN_VISIO,
            CODE_LLDP,
            CODE_NO_NEIGHBOR,
            CODE_AP_DOWN,
            CODE_FINISHED_MATCH,
            CODE_FINISHED_UPDATED,
            CODE_STATUS_SPLIT,
        }
        issues = [c for c in issues if c not in drop and c != CODE_IDENTITY_SPLIT]
        issues.insert(0, CODE_IDENTITY_SPLIT)
    # Split identities are separate catalog rows — drop the legacy DNAC/NCE-only tag.
    # Controller status contradiction (up vs down across sources on this row) still applies.
    if id_class in {"split_out_name_ip_mac_conflict", "same_source_name_conflict"}:
        issues = [c for c in issues if c != CODE_STATUS_SPLIT]
    _apply_controller_status_contradiction_issues(story, issues)
    return _apply_no_ap_name_rule(issues, story)


def _ip_mac_fields(catalog: dict | None) -> tuple[str, str]:
    """IP and MAC for one AP. Per-source columns win. The single catalog value is the fallback."""
    cat = catalog or {}

    def _entries(kind: str) -> tuple:
        specs = (
            ("DNAC", "DNAC_ip", "DNAC_mac", "DNAC_status"),
            ("NCE", "NCE_ip", "NCE_mac", "NCE_status"),
            ("LLDP", "LLDP_ip", "LLDP_mac", "LLDP_status"),
        )
        out = []
        for src, ip_k, mac_k, st_k in specs:
            if cat and not _catalog_row_has_source(cat, src):
                continue
            if kind == "ip":
                out.append((src, cat.get(ip_k), cat.get(st_k)))
            else:
                out.append((src, cat.get(mac_k), cat.get(st_k)))
        return tuple(out)

    ip = format_sourced_identity(_entries("ip"), kind="ip")
    mac = format_sourced_identity(_entries("mac"), kind="mac")
    if not ip:
        ip = normalize_ip(_s(cat.get("ip") or cat.get("ip_candidates")))
    if not mac:
        mac = normalize_mac(_s(cat.get("mac") or cat.get("mac_candidates")))
    return ip, mac


def _code_needs_person(code: str) -> bool:
    """True when a follow-up code is an open action for a person.

    Finished Visio outcomes and successful IP tags (aligned / updated) are
    informational. Everything else — unpaired, unreachable, refused edit,
    status split, missing APn, IP not updated, etc. — needs a person.
    """
    text = _s(code)
    if not text:
        return False
    if text in _STATUS_OK_CODES or text.startswith("Finished"):
        return False
    return True


def _visio_was_modified(story: dict, issues: list[str]) -> bool:
    """True when 04 (or the story) shows a successful Visio text write."""
    if CODE_FINISHED_UPDATED in issues:
        return True
    if _s(story.get("name_change")) == "Changed":
        return True
    if _s(story.get("port_change")) == "Changed":
        return True
    ip_ch = _s(story.get("ip_change"))
    return ip_ch in {IP_UPDATED, "Changed"}


def _classify_row_status(story: dict, issues: list[str]) -> tuple[str, bool]:
    """Return (Status, needs_person) for Good / Modified / Human follow-up.

    - Good: name, port, and IP need no Visio change.
    - Modified (Finished — Visio text updated): at least one element was
      written, and no open follow-up remains.
    - Needs a person: unpaired, unreachable, failed edit, or any other
      open action (including catalog process items such as status split).
    """
    needs = any(_code_needs_person(code) for code in issues)
    if needs:
        return _primary_open_issue_code(issues), True
    if _visio_was_modified(story, issues):
        return CODE_FINISHED_UPDATED, False
    return CODE_FINISHED_MATCH, False


def _row_from(
    *,
    story: dict,
    issues: list[str],
    align: dict | None,
    catalog: dict | None,
    action: dict | None,
    dnac_port: str,
    bucket: str,
) -> dict:
    whats = []
    whys = []
    reachability = _s((align or {}).get("reachability") or (catalog or {}).get("reachability"))
    story["reachability"] = reachability or _s(story.get("reachability"))
    # Unreachable catalog AP with no Visio IP → check reachability, do not "Add IP".
    ctrl_status, ctrl_source = _controller_status_fields(align, catalog)
    if not story.get("reachability") and ctrl_status:
        story["reachability"] = ctrl_status
    # Cross-source uplink conflict detail (DNAC/LLDP/NCE disagree) for What/Why.
    story["source_conflict"] = _s((align or {}).get("source_conflict")) or _s(
        story.get("source_conflict")
    )
    story["reach_split"] = _s((align or {}).get("reach_split")) or _s(
        story.get("reach_split")
    )
    story["mac_conflict"] = _s((align or {}).get("mac_conflict")) or _s(
        story.get("mac_conflict")
    )
    story["mac_verdict"] = (
        _s((align or {}).get("mac_verdict"))
        or _s((catalog or {}).get("mac_verdict"))
        or _s(story.get("mac_verdict"))
    )
    story["identity_class"] = (
        _s((align or {}).get("identity_class"))
        or _s((catalog or {}).get("identity_class"))
        or _s(story.get("identity_class"))
    )
    story["related_ap_names"] = (
        _s((align or {}).get("related_ap_names"))
        or _s((catalog or {}).get("related_ap_names"))
        or _s(story.get("related_ap_names"))
    )
    story["review_tag"] = (
        _s((align or {}).get("review_tag"))
        or _s((catalog or {}).get("review_tag"))
        or _s(story.get("review_tag"))
    )
    story["dnac_tags"] = _s(
        story.get("dnac_tags")
        or (catalog or {}).get("DNAC_tags")
        or (align or {}).get("DNAC_tags")
    )
    if _s(story.get("identity_class")) in {
        "split_out_name_ip_mac_conflict",
        "same_source_name_conflict",
    }:
        story["status_split"] = None
    if not story.get("controller_status_conflict"):
        story["controller_status_conflict"] = _controller_status_contradiction_view(
            align, catalog
        )
    # Issues may have been classified before the per-row catalog view was known.
    _apply_controller_status_contradiction_issues(story, issues)
    story["potential_delete_in"] = _potential_delete_mark(
        story, catalog, align, issues, bucket
    )
    # Down-AP reclassification: when no controller source reports this AP up
    # (and at least one says down), "Add this AP on Visio" is the wrong advice
    # — check the controller first. Swap the add codes for CODE_AP_DOWN so the
    # Next step, What to do, guide and Summary all follow.
    add_codes = {CODE_ADD, CODE_MISS_CATALOG, CODE_IP_NO_AP_IN_VISIO}
    if (
        add_codes.intersection(issues)
        and CODE_DELETE_OLD_DNAC not in issues
        and _all_catalog_sources_down(align, catalog)
    ):
        issues[:] = [c for c in issues if c not in add_codes]
        if CODE_AP_DOWN not in issues:
            issues.append(CODE_AP_DOWN)
    visio_shown_for_where = story.get("before_name") or story.get("name_after") or ""
    story["controller_tags"] = _format_controller_tags(
        catalog, align, _where(align, catalog, visio_shown_for_where)
    )
    ip_text, mac_text = _ip_mac_fields(catalog)
    for code in issues:
        what, why = _copy(
            code,
            story,
            dnac_port=dnac_port,
            bucket=bucket,
            reachability=reachability,
        )
        if what:
            whats.append(what)
        if why:
            whys.append(why)
    status, needs = _classify_row_status(story, issues)
    page, filename = _page_file(action, align)
    visio_shown = story.get("before_name") or story.get("name_after") or ""
    catalog_name = story.get("catalog") or _s((catalog or {}).get("ap_name"))
    shown_port, port_from = _report_port_and_source(action, align, catalog)
    catalog_vendor = _s(
        (catalog or {}).get("ap_vendor") or (align or {}).get("ap_vendor")
    )
    visio_vendor = _s((align or {}).get("visio_vendor"))
    if catalog_vendor:
        ap_vendor = catalog_vendor
    elif visio_vendor:
        # Mark when the only vendor signal is the Visio drawing / 02b classify.
        ap_vendor = (
            visio_vendor
            if visio_vendor.casefold().endswith("(visio)")
            else f"{visio_vendor} (Visio)"
        )
    else:
        ap_vendor = ""
    switch_vendor = _s(
        (catalog or {}).get("switch_vendor") or (align or {}).get("switch_vendor")
    )
    if not switch_vendor:
        switch_name = _s(
            (catalog or {}).get("trusted_switch")
            or (catalog or {}).get("DNAC_switch")
            or (catalog or {}).get("LLDP_switch")
            or (align or {}).get("dnac_switch")
        )
        if re.search(
            r"(?i)C3650|C9300|(?:^|[-_])9300(?:$|[-_.])|IE-?4010",
            switch_name,
        ):
            switch_vendor = "potential Cisco"
    return {
        "Status": status,
        "Next step": _short_next_step(status, issues, story),
        "Focus action": "--",
        "Automation outcome": "",
        "Why automation stopped": "",
        "What to do": "\n".join(whats),
        "Why": "\n".join(whys),
        "Catalog AP name": catalog_name,
        "AP vendor": ap_vendor,
        "Switch vendor": switch_vendor,
        "IP": ip_text,
        "Shared IP with": "",
        "Same name elsewhere": "",
        "MAC": mac_text,
        "Visio name before": story.get("before_name") or "",
        "Visio name after": story.get("name_after") or "",
        "Name change": story.get("name_change") or "",
        "Interface port before": story.get("before_port") or "",
        "Interface port after": story.get("port_after") or "",
        "Port change": story.get("port_change") or "",
        "DNAC IP": story.get("dnac_ip") or "",
        "NCE IP": story.get("nce_ip") or "",
        "LLDP IP": story.get("lldp_ip") or "",
        "Trusted IP": story.get("trusted_ip") or "",
        "Trusted IP from": story.get("trusted_ip_from") or "",
        "How Visio found the IP": story.get("visio_ip_grade_label")
        or _human_ip_grade(_s(story.get("visio_ip_grade"))),
        "May auto-update IP?": story.get("visio_ip_auto_ok") or "",
        "Visio IP before": story.get("ip_before") or "",
        "Visio IP after": story.get("ip_after") or "",
        "IP vs trusted source": story.get("ip_change") or "",
        "DNAC/LLDP neighbor from:": port_from,
        "Neighbor port": shown_port,
        "_cat_name": _s((catalog or {}).get("ap_name")),
        "_cat_name_from": _s((catalog or {}).get("name_source")),
        "_dnac_name": _s(
            (catalog or {}).get("DNAC_name") or (align or {}).get("DNAC_name")
        ),
        "_nce_name": _s(
            (catalog or {}).get("NCE_name") or (align or {}).get("NCE_name")
        ),
        "_lldp_name": _s(
            (catalog or {}).get("LLDP_name") or (align or {}).get("LLDP_name")
        ),
        "_cat_ip": _s(story.get("trusted_ip")),
        "_cat_ip_from": _s(story.get("trusted_ip_from")),
        "_cat_port": shown_port,
        "_cat_port_from": port_from,
        "_cat_vendor": _s((catalog or {}).get("ap_vendor")),
        "_cat_vendor_from": _s((catalog or {}).get("vendor_source")),
        "_cat_switch": _catalog_switch_name(catalog),
        "_cat_switch_from": _catalog_switch_source(catalog),
        "Controller status": ctrl_status,
        "Controller status conflict": _controller_status_conflict_label(
            story.get("controller_status_conflict")
        ),
        "Status from": ctrl_source,
        "Where this AP is": _where(align, catalog, visio_shown),
        "Potential delete in": _s(story.get("potential_delete_in")),
        "Controller tags": _format_controller_tags(
            catalog, align, _where(align, catalog, visio_shown)
        ),
        "Twin hint": "",
        "Twin conflict": "",
        "Paired record — All APs row": "",
        "Visio page": page,
        "Visio file": filename,
        "Detail reasons": _format_detail_reasons(issues),
        "_issue_codes": list(issues),
        "_story_bucket": _s(
            (align or {}).get("bucket") or (align or {}).get("story_bucket")
        ),
        "_nce_name": _s((align or {}).get("NCE_name")),
        "_lldp_name": _s((align or {}).get("LLDP_name")),
        "_visio_ap_name": _s((align or {}).get("visio_ap_name")),
        "_same_ip_visio_name": _s((align or {}).get("same_ip_visio_name")),
        "_align_bucket": _s(bucket),
        "_pair_method": _s(
            story.get("visio_pair_method")
            or (action or {}).get("visio_pair_method")
            or (action or {}).get("pair_method")
            or (align or {}).get("visio_pair_method")
            or (align or {}).get("pair_method")
        ),
        "_skip_reason": _s(
            (action or {}).get("skip_reason")
            or story.get("skip_reason")
            or (align or {}).get("visio_fix_note")
        ),
        "_review_tag": _s(
            story.get("link_review_tag") or (action or {}).get("link_review_tag")
        ),
        "_swap": _s(
            story.get("port_swap_ambiguous") or (action or {}).get("port_swap_ambiguous")
        ),
        "_soft": _s(story.get("soft_applied") or (action or {}).get("soft_applied")),
        "_same_place": story.get("same_place"),
        "What changed": "\n".join(story.get("changed") or [])
        or (
            "Nothing stayed on the Visio file."
            if story.get("name_change") == "Did not stay"
            or story.get("port_change") == "Did not stay"
            or story.get("ip_change") == IP_DID_NOT_STAY
            or story.get("ip_change") == "Did not stay"
            else "Nothing was written."
        ),
        "What was not changed": "\n".join(story.get("unchanged") or []),
        "Switch text": story.get("switch_note") or "",
        "Still needs a person": "Yes" if needs else "No",
        "Why it is not finished": "\n".join(whys) if needs else "",
        "What the person should do": "\n".join(whats) if needs else "",
        "Read this first": (
            "Not finished. A person still has to act. The name change, if any, does not close this AP."
            if needs
            else "Finished. This row is the before/after record of what Visio kept."
        ),
        "_needs": needs,
        "_ip_source_split": _s(story.get("ip_source_split")),
        "_catalog_key": _catalog_coverage_key(catalog) if catalog else None,
        "Problems detected": "",
        "Confidence": "",
        "Source snapshot": "",
        "Controller export day": "",
        "DNAC export day": "",
        "NCE export day": "",
        "LLDP export day": "",
        "Work verdict": "",
        "Follow-up code": "",
        "Twin action": "",
        "Mixed export sources": "",
        "Controller snapshot date": "",
        "05 run day": "",
        "Visio drawing date": "",
        "Neighbor discovery scope": "",
        "Status vs previous": "",
        "Status change detail": "",
        "Report run at": "",
        "Compared to snapshot": "",
        "Diff vs previous": "",
        "Diff vs previous detail": "",
        "Prior 05 run": "",
        "Change vs prior 05": "",
        "Change vs prior 05 detail": "",
        "Catalog vs prior 05": "",
        "Catalog vs prior 05 detail": "",
        "Stale source warning": "",
    }


def _index_by_key(rows: list[dict]) -> dict[tuple, dict]:
    out: dict[tuple, dict] = {}
    for row in rows:
        key = s05._ap_identity_key(row)
        if key and key not in out:
            out[key] = row
    return out


def _catalog_sources(hit: dict) -> set[str]:
    parts: set[str] = set()
    sp = _s(hit.get("sources_present") or hit.get("ap_sources"))
    if sp:
        for token in re.split(r"[^A-Za-z]+", sp.upper()):
            if token in {"DNAC", "NCE", "LLDP"}:
                parts.add(token)
        if parts:
            return parts
    for flag, label in (("in_DNAC", "DNAC"), ("in_NCE", "NCE"), ("in_LLDP", "LLDP")):
        if _flag(hit.get(flag)):
            parts.add(label)
    return parts


def _catalog_hostname_has_sibling_identities(
    catalog: dict, decided: dict[tuple, dict] | None = None
) -> bool:
    """Another catalog row already uses this hostname with a different identity."""
    name = _s(catalog.get("ap_name")).casefold()
    if not name:
        return False
    if _s(catalog.get("identity_class")) in {
        "split_out_name_ip_mac_conflict",
        "same_source_name_conflict",
    }:
        return True
    key = _catalog_coverage_key(catalog)
    if not decided:
        return False
    for row in decided.values():
        if _s(row.get("Catalog AP name")).casefold() != name:
            continue
        if row.get("_catalog_key") and row.get("_catalog_key") != key:
            return True
    return False


def _catalog_hit_is_stale(hit: dict) -> bool:
    """Down, decom, or a controller-only twin that is not the LLDP live row."""
    sources = _catalog_sources(hit)
    if "LLDP" in sources:
        lldp = classify_reach_state(
            _s(hit.get("LLDP_status") or hit.get("LLDP_reachability"))
        )
        if lldp == "up":
            return False
    tags = _s(hit.get("DNAC_tags") or hit.get("tags"))
    if "decom" in tags.casefold() or "under maintenance" in tags.casefold():
        return True
    any_down = False
    any_up = False
    for src, fields in (
        ("DNAC", ("DNAC_status", "DNAC_reachability")),
        ("NCE", ("NCE_status", "NCE_reachability")),
        ("LLDP", ("LLDP_status", "LLDP_reachability")),
    ):
        if src not in sources and not _flag(hit.get(f"in_{src}")):
            continue
        raw = ""
        for field in fields:
            raw = _s(hit.get(field))
            if raw:
                break
        state = classify_reach_state(raw)
        if state == "up":
            any_up = True
        elif state == "down":
            any_down = True
    if any_up:
        return False
    if any_down:
        return True
    return sources == {"DNAC"} or (sources <= {"DNAC", "NCE"} and "LLDP" not in sources and any_down)


def _catalog_coverage_key(cat: dict) -> tuple:
    """Each catalog row is unique by name, vendor, source slice, and MAC."""
    name = _s(cat.get("ap_name")).casefold()
    vendor = _s(cat.get("ap_vendor")).casefold().split("(", 1)[0].strip()
    slug = sources_present_slug(
        _s(cat.get("sources_present")),
        in_dnac=_s(cat.get("in_DNAC")),
        in_nce=_s(cat.get("in_NCE")),
        in_lldp=_s(cat.get("in_LLDP")),
    )
    mac = _s(
        cat.get("mac")
        or cat.get("DNAC_mac")
        or cat.get("NCE_mac")
        or cat.get("LLDP_mac")
    ).casefold()
    return (name, vendor, slug, mac)


def _prefer_catalog(row: dict | None) -> str:
    """Which catalog twin this alignment row belongs to."""
    if not row:
        return ""
    bucket = _s(row.get("alignment_bucket"))
    ap_src = _s(row.get("ap_sources")).upper().replace(";", "+")
    if "LLDP" in ap_src and "DNAC" not in ap_src and "NCE" not in ap_src:
        return "LLDP"
    if ap_src.strip() == "DNAC" or (
        "DNAC" in ap_src and "NCE" not in ap_src and "LLDP" not in ap_src
    ):
        if bucket in {"IDENTITY_SPLIT_REVIEW", "SAME_SOURCE_DUP_REVIEW"}:
            return "stale"
        return "DNAC"
    if bucket in {"IDENTITY_SPLIT_REVIEW", "SAME_SOURCE_DUP_REVIEW"}:
        return "stale"
    flags = [
        label
        for flag, label in (("in_DNAC", "DNAC"), ("in_NCE", "NCE"), ("in_LLDP", "LLDP"))
        if _flag(row.get(flag))
    ]
    if flags:
        return "+".join(flags)
    src = _s(row.get("controller_status_source")).upper()
    if src in {"DNAC", "NCE", "LLDP"}:
        return src
    if _s(row.get("visio_ap_name")):
        return "live"
    return ""


def _index_alignment_rows(rows: list[dict]) -> dict[tuple, dict]:
    """Index alignment rows without dropping a same-name twin.

    The Visio-paired row keeps the plain name key so 04 still joins it.
    The other twin (usually the stale DNAC record) is stored beside it.
    """
    groups: dict[tuple, list[dict]] = {}
    for row in rows:
        key = s05._ap_identity_key(row)
        if not key:
            continue
        groups.setdefault(key, []).append(row)
    out: dict[tuple, dict] = {}
    for key, group in groups.items():
        if len(group) == 1:
            out[key] = group[0]
            continue
        ordered = sorted(
            group,
            key=lambda r: (
                1 if _s(r.get("visio_ap_name")) else 0,
                1 if _flag(r.get("paired")) else 0,
                1 if _flag(r.get("in_LLDP")) else 0,
                0 if _s(r.get("alignment_bucket")) in {
                    "IDENTITY_SPLIT_REVIEW",
                    "SAME_SOURCE_DUP_REVIEW",
                } else 1,
            ),
            reverse=True,
        )
        out[key] = ordered[0]
        used = {key}
        for extra in ordered[1:]:
            slug = sources_present_slug(
                _s(extra.get("ap_sources")),
                in_dnac=extra.get("in_DNAC"),
                in_nce=extra.get("in_NCE"),
                in_lldp=extra.get("in_LLDP"),
            )
            token = (
                slug
                or _s(extra.get("controller_status_source"))
                or _s(extra.get("alignment_bucket"))
                or "twin"
            ).casefold()
            alt = key + (token,)
            n = 2
            while alt in used or alt in out:
                alt = key + (f"{token}-{n}",)
                n += 1
            used.add(alt)
            out[alt] = extra
    return out


def _alignment_name_index(align_by: dict[tuple, dict]) -> dict[str, list[tuple]]:
    by_name: dict[str, list[tuple]] = {}
    for key in align_by:
        if key and len(key) >= 2 and key[1]:
            by_name.setdefault(key[1], []).append(key)
    return by_name


def _score_align_candidate(
    cand: tuple,
    align_by: dict[tuple, dict],
    action: dict,
) -> int:
    """Prefer DNAC+LLDP live / Visio-paired alignment over stale DNAC-only twin."""
    ar = align_by.get(cand) or {}
    score = 0
    bucket = _s(ar.get("alignment_bucket"))
    if bucket in {
        "SAME_SOURCE_DUP_REVIEW",
        "IDENTITY_SPLIT_REVIEW",
        "DO_NOT_ADD_UNREACHABLE",
    }:
        score -= 200
    if _flag(ar.get("paired")):
        score += 80
    vis = _s(action.get("visio_ap_name")).casefold()
    if vis and _s(ar.get("visio_ap_name")).casefold() == vis:
        score += 60
    if _flag(ar.get("in_LLDP")):
        score += 30
    ap_src = _s(ar.get("ap_sources")).upper()
    if "LLDP" in ap_src and ("DNAC" in ap_src or "NCE" in ap_src):
        score += 25
    elif ap_src.strip() == "DNAC":
        score -= 40
    if _prefer_catalog(ar) == "stale":
        score -= 150
    return score


def _alignment_key_for(
    row: dict,
    align_by: dict[tuple, dict],
    by_name: dict[str, list[tuple]],
) -> tuple | None:
    """Join a 04 row onto the alignment row for the same AP.

    Alignment keys include vendor. 04 rows do not. Matching the empty-vendor
    key would open a second report row for every AP.
    """
    key = s05._ap_identity_key(row)
    if key and key in align_by:
        ar = align_by[key]
        if not _align_row_is_stale_review(ar):
            return key
    name = key[1] if key and len(key) >= 2 else ""
    if not name:
        name = _s(row.get("dnac_ap_name") or row.get("visio_ap_name")).casefold()
    cands = by_name.get(name) or []
    if not cands:
        return key
    vis = _s(row.get("visio_ap_name")).casefold()
    if vis:
        for cand in cands:
            if _s(align_by[cand].get("visio_ap_name")).casefold() == vis:
                return cand
    ranked = sorted(
        cands,
        key=lambda cand: (_score_align_candidate(cand, align_by, row), cand),
        reverse=True,
    )
    if ranked and _score_align_candidate(ranked[0], align_by, row) > -50:
        return ranked[0]
    if len(cands) == 1:
        return cands[0]
    return ranked[0] if ranked else key


def _join_actions_to_alignment(
    rows: list[dict],
    align_by: dict[tuple, dict],
    by_name: dict[str, list[tuple]],
) -> dict[tuple, dict]:
    out: dict[tuple, dict] = {}
    for row in rows:
        key = _alignment_key_for(row, align_by, by_name)
        if key and key not in out:
            out[key] = row
    return out


def _catalog_index(rows: list[dict], ml) -> tuple[dict[str, list[dict]], dict[str, list[dict]]]:
    by_fold: dict[str, list[dict]] = {}
    by_norm: dict[str, list[dict]] = {}
    for row in rows:
        name = _s(row.get("ap_name"))
        if not name:
            continue
        by_fold.setdefault(name.casefold(), []).append(row)
        norm = _norm(ml, name)
        if norm:
            by_norm.setdefault(norm, []).append(row)
    return by_fold, by_norm


def _pick_catalog_hit(
    hits: list[dict], vendor: str = "", prefer: str = ""
) -> dict | None:
    if not hits:
        return None
    want = _s(vendor).casefold()
    if want:
        for hit in hits:
            if _s(hit.get("ap_vendor")).casefold() == want:
                return hit
        # Strip " (Visio)" style suffixes from report vendor cells.
        base = want.split("(", 1)[0].strip()
        if base and base != want:
            for hit in hits:
                if _s(hit.get("ap_vendor")).casefold() == base:
                    return hit
    prefer = _s(prefer)
    if prefer and prefer not in {"live", "stale"}:
        want_sources = set(prefer.split("+"))
        ranked = sorted(
            hits,
            key=lambda r: (
                1 if _catalog_sources(r) == want_sources else 0,
                len(_catalog_sources(r) & want_sources),
                -len(_catalog_sources(r) - want_sources),
            ),
            reverse=True,
        )
        if ranked and _catalog_sources(ranked[0]) & want_sources:
            return ranked[0]
    if prefer == "stale":
        stale = [hit for hit in hits if _catalog_hit_is_stale(hit)]
        if stale:
            stale.sort(key=lambda r: (len(_catalog_sources(r)), _s(r.get("ap_name"))))
            return stale[0]
    # Prefer the LLDP / NCE live twin when several share a hostname.
    ranked = sorted(
        hits,
        key=lambda r: (
            1 if _s(r.get("in_LLDP")).lower() in {"yes", "y", "true", "1"} else 0,
            1 if _s(r.get("in_NCE")).lower() in {"yes", "y", "true", "1"} else 0,
            1 if _s(r.get("status_valid")).lower() in {"yes", "y", "true", "1"} else 0,
        ),
        reverse=True,
    )
    return ranked[0]


def _lookup_catalog(
    by_fold,
    by_norm,
    ml,
    *names: str,
    vendor: str = "",
    prefer: str = "",
    used_ids: set[int] | None = None,
) -> dict | None:
    conflict_classes = {
        "split_out_name_ip_mac_conflict",
        "same_source_name_conflict",
    }

    def _hits_for(text: str) -> list[dict]:
        hits = list(by_fold.get(text.casefold()) or [])
        if not hits:
            hits = list(by_norm.get(_norm(ml, text)) or [])
        if used_ids is None or not hits:
            return hits
        conflict = any(_s(hit.get("identity_class")) in conflict_classes for hit in hits)
        if not conflict:
            return hits
        unused = [hit for hit in hits if id(hit) not in used_ids]
        return unused or hits

    for name in names:
        text = _s(name)
        if not text:
            continue
        hit = _pick_catalog_hit(_hits_for(text), vendor, prefer)
        if hit:
            if used_ids is not None:
                used_ids.add(id(hit))
            return hit
    return None


def _status_split_view(align: dict | None, catalog: dict | None) -> dict | None:
    """DNAC and NCE both present, one up and one down, including Non-registered."""
    cat = catalog or {}
    al = align or {}
    in_dnac = _flag(al.get("in_DNAC") or cat.get("in_DNAC"))
    in_nce = _flag(al.get("in_NCE") or cat.get("in_NCE"))
    if not (in_dnac and in_nce):
        return None
    dnac_status = _s(
        cat.get("DNAC_status") or al.get("DNAC_reachability") or al.get("DNAC_status")
    )
    nce_status = _s(
        cat.get("NCE_status") or al.get("NCE_reachability") or al.get("NCE_status")
    )
    sides = status_split_sides(dnac_status, nce_status)
    if not sides:
        return None
    up, down = sides
    uplink = _s(cat.get("uplink_source") or al.get("uplink_source"))
    trusted = _s(cat.get("trusted_port") or "")
    dnac_port = _s(cat.get("DNAC_port") or al.get("dnac_port"))
    lldp_port = _s(cat.get("LLDP_port") or "")
    cdp_good = _flag(cat.get("cdp_good"))
    if up == "DNAC" and cdp_good and _real_port(dnac_port):
        port_used, port_from = dnac_port, "DNAC"
    elif _real_port(lldp_port):
        port_used, port_from = lldp_port, "LLDP"
    elif up == "NCE":
        # NCE stores no port. A down DNAC CDP port is not the trusted interface.
        port_used, port_from = "", ""
    elif up == "DNAC" and _real_port(dnac_port):
        port_used, port_from = dnac_port, "DNAC"
    elif up == "DNAC" and uplink.casefold() == "dnac" and _real_port(trusted):
        port_used, port_from = trusted, "DNAC"
    elif _real_port(trusted) and uplink.casefold() != "dnac":
        port_used, port_from = trusted, uplink or "catalog"
    else:
        port_used, port_from = "", ""
    return {
        "dnac_status": dnac_status,
        "nce_status": nce_status,
        "up_side": up,
        "down_side": down,
        "up_status": dnac_status if up == "DNAC" else nce_status,
        "down_status": nce_status if up == "DNAC" else dnac_status,
        "port_used": port_used,
        "port_from": port_from,
    }


def _place_parts(name: str) -> tuple[str, str, str]:
    """Closet path, room text, and AP number from a hostname."""
    text = _s(name)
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


def _port_slot(port: str) -> str:
    match = re.search(r"(\d+(?:/\d+){1,3})", re.sub(r"\s+", "", _s(port)))
    return match.group(1) if match else ""


def _catalog_port(row: dict) -> str:
    for key in ("trusted_port", "LLDP_port", "DNAC_port", "dnac_port", "visio_port", "port"):
        if _real_port(row.get(key)):
            return _s(row.get(key))
    return ""


def find_same_place_number_changes(
    catalog_rows: list[dict],
    visio_port_by_norm: dict[str, str] | None = None,
    ml=None,
) -> dict[str, dict]:
    """Two names, one place: same closet, room text, and IP, different AP numbers.

    One side must be up and the other down. A group of any other size is left alone.
    """
    groups: dict[tuple[str, str, str], list[dict]] = {}
    for row in catalog_rows or []:
        name = _s(row.get("ap_name"))
        ip = _s(row.get("ip"))
        if not name or not ip:
            continue
        closet, room, number = _place_parts(name)
        if not closet or not room or not number:
            continue
        groups.setdefault((closet, room, ip.casefold()), []).append(row)

    found: dict[str, dict] = {}
    visio_ports = visio_port_by_norm or {}
    for (_closet, _room, ip_key), group in groups.items():
        names = {_s(row.get("ap_name")) for row in group}
        if len(names) != 2 or len(group) != 2:
            continue
        numbers = {_place_parts(_s(row.get("ap_name")))[2] for row in group}
        if len(numbers) != 2:
            continue
        states = [classify_reach_state(_s(row.get("reachability"))) for row in group]
        if sorted(states) != ["down", "up"]:
            continue
        up_row = group[0] if states[0] == "up" else group[1]
        down_row = group[1] if up_row is group[0] else group[0]

        def _side_port(row: dict) -> str:
            port = _catalog_port(row)
            if port or ml is None:
                return port
            return _s(visio_ports.get(_norm(ml, _s(row.get("ap_name")))))

        up_port = _side_port(up_row)
        down_port = _side_port(down_row)
        visio_port = ""
        if ml is not None:
            visio_port = _s(visio_ports.get(_norm(ml, _s(down_row.get("ap_name")))))
            if not visio_port:
                visio_port = _s(visio_ports.get(_norm(ml, _s(up_row.get("ap_name")))))
        up_slot = _port_slot(up_port)
        visio_slot = _port_slot(visio_port)
        slot = up_slot if up_slot and up_slot == visio_slot else ""
        ip_shown = _s(up_row.get("ip")) or _s(down_row.get("ip")) or ip_key
        down_cisco = _flag(down_row.get("in_DNAC")) and not _flag(down_row.get("in_NCE"))
        up_huawei = _flag(up_row.get("in_NCE")) and not _flag(up_row.get("in_DNAC"))
        base = {
            "ip": ip_shown,
            "up_name": _s(up_row.get("ap_name")),
            "down_name": _s(down_row.get("ap_name")),
            "up_status": _s(up_row.get("reachability")),
            "down_status": _s(down_row.get("reachability")),
            "up_port": up_port,
            "down_port": down_port,
            "visio_port": visio_port,
            "port_slot": slot,
            "cisco_to_huawei": "yes" if down_cisco and up_huawei else "",
        }
        for row, other in ((up_row, down_row), (down_row, up_row)):
            name = _s(row.get("ap_name"))
            found[name.casefold()] = {**base, "other_name": _s(other.get("ap_name"))}
    return found


def find_same_ip_replacements(
    catalog_rows: list[dict],
    same_place_index: dict[str, dict] | None = None,
) -> dict[str, dict]:
    """Same IP, one up and one down, names that failed the strict same-place rule.

    Already-proven same-place pairs stay on that stronger tag. Both-up pairs are ignored.
    """
    groups: dict[str, dict[str, dict]] = {}
    for row in catalog_rows or []:
        name = _s(row.get("ap_name"))
        ip = _s(row.get("ip"))
        if not name or not ip or "," in ip or " " in ip:
            continue
        groups.setdefault(ip.casefold(), {})[name] = row

    covered = set((same_place_index or {}).keys())
    found: dict[str, dict] = {}
    for ip_key, by_name in groups.items():
        if len(by_name) != 2:
            continue
        rows = list(by_name.values())
        states = [classify_reach_state(_s(row.get("reachability"))) for row in rows]
        if sorted(states) == ["down", "up"]:
            up_row = rows[0] if states[0] == "up" else rows[1]
            down_row = rows[1] if up_row is rows[0] else rows[0]
        elif states[0] == "up" and states[1] == "up":
            # Both up on same IP — never auto-pick obsolete/live; always human.
            continue
        else:
            continue
        up_name = _s(up_row.get("ap_name"))
        down_name = _s(down_row.get("ap_name"))
        if up_name.casefold() in covered and down_name.casefold() in covered:
            continue
        down_cisco = _flag(down_row.get("in_DNAC")) and not _flag(down_row.get("in_NCE"))
        up_huawei = _flag(up_row.get("in_NCE")) and not _flag(up_row.get("in_DNAC"))
        ip_shown = _s(up_row.get("ip")) or _s(down_row.get("ip")) or ip_key
        base = {
            "ip": ip_shown,
            "up_name": up_name,
            "down_name": down_name,
            "up_status": _s(up_row.get("reachability")),
            "down_status": _s(down_row.get("reachability")),
            "cisco_to_huawei": "yes" if down_cisco and up_huawei else "",
        }
        for row, other in ((up_row, down_row), (down_row, up_row)):
            name = _s(row.get("ap_name"))
            found[name.casefold()] = {**base, "other_name": _s(other.get("ap_name"))}
    return found


def _finish_huawei_row(row: dict, old_visio: str, up_name: str) -> None:
    """The drawing now shows the Huawei name. Record the old Visio name and close the row.

    An up-source IP disagreement stays Needs a person. The rename can stay.
    """
    if _s(row.get("_ip_source_split")):
        return
    row["Status"] = CODE_FINISHED_UPDATED
    row["Next step"] = "None — Visio updated"
    row["Visio name before"] = old_visio
    row["Visio name after"] = up_name
    row["Name change"] = "Changed"
    row["What to do"] = ""
    row["Why"] = (
        f'The Visio shape used to say "{old_visio}". '
        f'It now says "{up_name}". No second shape was added.'
    )
    row["Detail reasons"] = _format_detail_reasons([CODE_FINISHED_UPDATED])
    row["_issue_codes"] = [CODE_FINISHED_UPDATED]
    row["Still needs a person"] = "No"
    row["Why it is not finished"] = ""
    row["What the person should do"] = ""
    row["Read this first"] = "Finished. This row is the before/after record of what Visio kept."
    row["What changed"] = f'AP name was changed from "{old_visio}" to "{up_name}".'
    row["_needs"] = False


def _note_huawei_visio_before(decided: dict, modified_rows: list[dict], ml) -> None:
    """After the Visio rename, the Huawei row shows the old Visio name and is finished.

    The rename may be stored on the down row (the shape was paired to the old
    name) or on the up row (the shape was already paired to the Huawei name
    while the text was still the Cisco name).
    """
    rows = list(decided.values()) + list(modified_rows)
    finished: list[tuple[str, str]] = []
    seen: set[str] = set()
    for row in rows:
        info = row.get("_same_place") or {}
        if info.get("cisco_to_huawei") != "yes" or not info.get("port_slot"):
            continue
        up_name = _s(info.get("up_name"))
        down_name = _s(info.get("down_name"))
        if not up_name or up_name.casefold() in seen:
            continue
        catalog = _s(row.get("Catalog AP name")).casefold()
        if row.get("Name change") != "Changed":
            continue
        if _norm(ml, row.get("Visio name after")) != _norm(ml, up_name):
            continue
        before = _s(row.get("Visio name before"))
        owned_by_down = catalog == down_name.casefold()
        owned_by_up = (
            catalog == up_name.casefold()
            and bool(before)
            and _norm(ml, before) == _norm(ml, down_name)
        )
        if not owned_by_down and not owned_by_up:
            continue
        seen.add(up_name.casefold())
        finished.append((before or down_name, up_name))
    for old, up_name in finished:
        for row in rows:
            if _s(row.get("Catalog AP name")).casefold() != up_name.casefold():
                continue
            _finish_huawei_row(row, old, up_name)


def _same_place_for(index: dict[str, dict] | None, *names: str) -> dict | None:
    if not index:
        return None
    for name in names:
        text = _s(name)
        if text and text.casefold() in index:
            return index[text.casefold()]
    return None


def _label_blob(row: dict | None) -> str:
    if not row:
        return ""
    parts = [_s(row.get(key)) for key in ("ap_text", "interface_text", "text")]
    return "\n".join(part for part in parts if part)


def _attach_followup_facts(
    story: dict,
    ml,
    label: str,
    align,
    catalog,
    same_place_index: dict | None = None,
    same_ip_index: dict | None = None,
) -> None:
    story["port_range"] = ml.visio_port_range(label) if label else None
    story["label_names"] = ml.ap_names_in_label(label) if label else []
    story["status_split"] = _status_split_view(align, catalog)
    story["controller_status_conflict"] = _controller_status_contradiction_view(
        align, catalog
    )
    story["reach_split"] = _s((align or {}).get("reach_split"))
    story["mac_conflict"] = _s((align or {}).get("mac_conflict"))
    story["mac_verdict"] = _s((align or {}).get("mac_verdict")) or _s(
        (catalog or {}).get("mac_verdict")
    )
    story["identity_class"] = _s((align or {}).get("identity_class")) or _s(
        (catalog or {}).get("identity_class")
    )
    story["related_ap_names"] = _s((align or {}).get("related_ap_names")) or _s(
        (catalog or {}).get("related_ap_names")
    )
    story["review_tag"] = _s((align or {}).get("review_tag")) or _s(
        (catalog or {}).get("review_tag")
    )
    story["dnac_tags"] = _s((catalog or {}).get("DNAC_tags") or (align or {}).get("DNAC_tags"))
    cat = catalog or {}
    al = align or {}
    if cat:
        story["in_DNAC"] = cat.get("in_DNAC")
        story["in_NCE"] = cat.get("in_NCE")
        story["in_LLDP"] = cat.get("in_LLDP")
        story["sources_present"] = _s(cat.get("sources_present") or cat.get("ap_sources"))
    else:
        story["in_DNAC"] = al.get("in_DNAC")
        story["in_NCE"] = al.get("in_NCE")
        story["in_LLDP"] = al.get("in_LLDP")
        story["sources_present"] = _s(al.get("ap_sources"))
    # Identity-split twins are separate APs — never invent a DNAC/NCE status split
    # by reading the sibling's controller flags.
    if _s(story.get("identity_class")) in {
        "split_out_name_ip_mac_conflict",
        "same_source_name_conflict",
    }:
        story["status_split"] = None
    story["same_place"] = _same_place_for(
        same_place_index,
        _s((catalog or {}).get("ap_name")),
        _s((align or {}).get("dnac_ap_name")),
        _s((story or {}).get("catalog")),
        _s((align or {}).get("visio_ap_name")),
    )
    story["same_ip_replace"] = None if story.get("same_place") else _same_place_for(
        same_ip_index,
        _s((catalog or {}).get("ap_name")),
        _s((align or {}).get("dnac_ap_name")),
        _s((story or {}).get("catalog")),
        _s((align or {}).get("visio_ap_name")),
    )


def _next_step_paint_kind(next_step: str) -> str:
    """Color family for a Next step cell:
    gold = check / fix on the Visio drawing itself,
    blue = add an AP to Visio,
    orange = check a source / controller (DNAC, NCE, LLDP, cabling),
    "" = nothing to paint."""
    t = _s(next_step)
    if not t or t.startswith("None"):
        return ""
    if t.startswith("Add this AP") or t.startswith("Add on Visio —"):
        return "blue"
    if t.startswith("Same IP, different AP"):
        return "orange"
    if t.startswith(
        (
            "Review auto-updated",
            "Verify Visio",
            "Soft rules pairing",
            "Visio-only",
            "Visio AP no number",
            "1 text box",
            "Fix Visio",
            "Type interface port",
            "Add IP on Visio",
            "Review unmatched",
            "Retry Visio",
        )
    ):
        return "gold"
    return "orange"


POTENTIAL_WRONG_COLS = [
    "Check type",
    "What to check",
    "Catalog AP name",
    "Visio name before",
    "Visio name after",
    "Interface port before",
    "Interface port after",
    "Neighbor port",
    "Trusted IP",
    "Visio IP before",
    "Visio IP after",
    "Why it may be wrong",
    "Status",
    "Next step",
    "Visio page",
    "Visio file",
]


def _potential_wrong_rows(all_aps: list[dict]) -> list[dict]:
    """APs whose Visio name↔port↔IP pairing may be wrong even when every value
    matches DNAC/LLDP/NCE. Two check types are reported per row:
      Detection      — the link on the drawing may point at the wrong shape.
      Classification — the Status / Next step bucket may be wrong because of it.
    Rows come from: weak pairing geometry (nearest / order), possible port
    swaps, and soft-rule pairings. Sorted so Detection rows come first.
    """
    out: list[dict] = []
    for row in all_aps:
        checks: list[tuple[str, str]] = []
        pair_method = _s(row.get("_pair_method"))
        review_tag = _s(row.get("_review_tag"))
        weak_link = bool(pair_method) and not visio_link_auto_edit_ok(pair_method)
        if review_tag == "review_port_swap" or _s(row.get("_swap")) == "yes":
            checks.append(
                (
                    "Detection",
                    "Ports of two APs on this page look swapped. On the drawing, "
                    "confirm which interface port really belongs to this AP name.",
                )
            )
        if weak_link:
            checks.append(
                (
                    "Detection",
                    "Name↔port link came from weak geometry ("
                    + (pair_method or "nearest / order")
                    + "). Confirm the port label truly belongs to this AP name.",
                )
            )
        if review_tag == "review_soft_path_a" or _s(row.get("_soft")) == "yes":
            checks.append(
                (
                    "Classification",
                    "A soft-rule near match paired this Visio name to this catalog "
                    "AP. Confirm the pair is the right shape before accepting it.",
                )
            )
        if _row_has_code(row, CODE_NOT_APPLIED):
            checks.append(
                (
                    "Classification",
                    "Soft rules suggested this pairing but it was not written. "
                    "Confirm the pair is right, then rename by hand or re-run "
                    "04 with --soft.",
                )
            )
        if weak_link and not row.get("_needs"):
            checks.append(
                (
                    "Classification",
                    "Status is Finished although the link is weak. Confirm Status "
                    "really should be Finished (values matched DNAC/LLDP/NCE).",
                )
            )
        if not checks:
            continue
        kinds = {kind for kind, _ in checks}
        check_type = (
            "Detection + Classification" if len(kinds) > 1 else next(iter(kinds))
        )
        out.append(
            {
                "Check type": check_type,
                "What to check": "\n".join("- " + text for _, text in checks),
                "Catalog AP name": row.get("Catalog AP name")
                or row.get("Visio name before")
                or "",
                "Visio name before": row.get("Visio name before") or "",
                "Visio name after": row.get("Visio name after") or "",
                "Interface port before": row.get("Interface port before") or "",
                "Interface port after": row.get("Interface port after") or "",
                "Neighbor port": row.get("Neighbor port") or "",
                "Trusted IP": row.get("Trusted IP") or "",
                "Visio IP before": row.get("Visio IP before") or "",
                "Visio IP after": row.get("Visio IP after") or "",
                "Why it may be wrong": pair_method or review_tag or "soft rules",
                "Status": row.get("Status") or "",
                "Next step": row.get("Next step") or "",
                "Visio page": row.get("Visio page") or "",
                "Visio file": row.get("Visio file") or "",
                "_rank": {
                    "Detection": 0,
                    "Detection + Classification": 1,
                    "Classification": 2,
                }[check_type],
            }
        )
    out.sort(
        key=lambda r: (r["_rank"], _s(r.get("Catalog AP name")).casefold())
    )
    for r in out:
        r.pop("_rank", None)
    return out


def build_report(
    align_rows: list[dict],
    good: list[dict],
    modified: list[dict],
    not_modified: list[dict],
    catalog_rows: list[dict],
    visio_rows: list[dict],
    edits: dict[str, dict],
    ml,
    *,
    soft_report: bool = False,
) -> dict:
    visio_rows = list(visio_rows or [])
    for vis in visio_rows:
        if not vis.get("ap_text") and vis.get("text"):
            vis["ap_text"] = vis.get("text")
        if not vis.get("visio_ap_name"):
            vis["visio_ap_name"] = vis.get("ap_name") or vis.get("visio_ap_name") or ""
    assign_visio_ap_ips(visio_rows, progress="05")
    vis_by_fold: dict[str, dict] = {}
    for vis in visio_rows:
        vis_name = _visio_name(vis)
        if vis_name:
            vis_by_fold.setdefault(vis_name.casefold(), vis)

    align_by = _index_alignment_rows(align_rows)
    align_names = _alignment_name_index(align_by)
    good_by = _join_actions_to_alignment(good, align_by, align_names)
    mod_by = _join_actions_to_alignment(modified, align_by, align_names)
    nm_by = _join_actions_to_alignment(not_modified, align_by, align_names)
    cat_fold, cat_norm = _catalog_index(catalog_rows, ml)
    label_by_name: dict[str, str] = {}
    label_by_shape: dict[tuple[str, str], str] = {}
    for vis in visio_rows:
        blob = _label_blob(vis)
        if not blob:
            continue
        vis_name = _visio_name(vis)
        if vis_name:
            label_by_name.setdefault(vis_name.casefold(), blob)
        shape_id = _s(vis.get("ap_shape_id") or vis.get("shape_id"))
        shape_file = _file_name(
            _s(vis.get("source_file") or vis.get("visio_source_file"))
        ).casefold()
        if shape_id:
            label_by_shape.setdefault((shape_file, shape_id), blob)

    visio_port_by_norm: dict[str, str] = {}
    for vis in visio_rows:
        vis_name = _visio_name(vis)
        vis_port = _s(vis.get("visio_port") or vis.get("port"))
        if vis_name and _real_port(vis_port):
            visio_port_by_norm.setdefault(_norm(ml, vis_name), vis_port)
    same_place_index = find_same_place_number_changes(
        catalog_rows, visio_port_by_norm, ml
    )
    same_ip_index = find_same_ip_replacements(catalog_rows, same_place_index)

    def _label_for(*rows: dict | None) -> str:
        for row in rows:
            if not row:
                continue
            shape_id = _s(row.get("ap_shape_id") or row.get("shape_id"))
            shape_file = _file_name(
                _s(row.get("visio_source_file") or row.get("source_file"))
            ).casefold()
            if shape_id and (shape_file, shape_id) in label_by_shape:
                return label_by_shape[(shape_file, shape_id)]
        for row in rows:
            if not row:
                continue
            for key in ("visio_ap_name", "dnac_ap_name", "ap_name"):
                name = _s(row.get(key))
                if name and name.casefold() in label_by_name:
                    return label_by_name[name.casefold()]
            blob = _label_blob(row)
            if blob:
                return blob
        return ""

    keys = list(set(align_by) | set(mod_by) | set(good_by) | set(nm_by))
    decided: dict[tuple, dict] = {}
    used_catalog_ids: set[int] = set()
    n_keys = len(keys)
    print(f"05 classifying {n_keys} rows", flush=True)

    for n_key, key in enumerate(keys, 1):
        align = align_by.get(key) or {}
        mod = mod_by.get(key)
        g = good_by.get(key)
        nm = nm_by.get(key)
        if _align_row_is_stale_review(align):
            g = None
        action = mod or g or nm or align
        catalog = _lookup_catalog(
            cat_fold,
            cat_norm,
            ml,
            _s((action or {}).get("dnac_ap_name")),
            _visio_name(action),
            _s((align or {}).get("dnac_ap_name")),
            _visio_name(align),
            vendor=_s(
                (action or {}).get("ap_vendor")
                or (align or {}).get("ap_vendor")
            ),
            prefer=_prefer_catalog(align or action),
            used_ids=used_catalog_ids,
        )
        dnac_name = _s((action or {}).get("dnac_ap_name") or (catalog or {}).get("ap_name"))
        edit = _find_edit(
            edits,
            dnac_name,
            _visio_name(mod),
            _visio_name(action),
            _visio_name(align),
        )
        # Story must describe the edit row when this AP was modified.
        story_action = dict(mod or action or {})
        if mod is not None:
            story_action["action_bucket"] = "modified_in_visio"
        if dnac_name and not _s(story_action.get("dnac_ap_name")):
            story_action["dnac_ap_name"] = dnac_name
        if not _s(story_action.get("visio_switch")):
            story_action["visio_switch"] = _s((align or {}).get("visio_switch"))
        if not _s(story_action.get("dnac_switch")):
            story_action["dnac_switch"] = _s((align or {}).get("dnac_switch"))
        port = _trusted_neighbor_port(story_action, align, catalog)
        story = _story(story_action, edit, ml, port)
        if not story["catalog"]:
            story["catalog"] = dnac_name
        # A 04 row can omit the Visio name when that site or category was not
        # edited. Keep the 03 Visio name so the report still covers that shape.
        if not _s(story.get("before_name")):
            story["before_name"] = _visio_name(align) or _visio_name(story_action)
            if story["before_name"] and not _s(story.get("name_after")):
                story["name_after"] = story["before_name"]
        bucket = _s((align or {}).get("alignment_bucket"))
        vis_hit = None
        visio_owner = _row_visio_owner(
            align, catalog, bucket=bucket, soft_report=soft_report
        )
        if visio_owner:
            soft_names = (
                (_visio_name(align),)
                if soft_report and _is_soft_path_align(align)
                else ()
            )
            for candidate_name in (
                *soft_names,
                _visio_name(story_action),
                _visio_name(align),
                dnac_name,
            ):
                if candidate_name and candidate_name.casefold() in vis_by_fold:
                    vis_hit = vis_by_fold[candidate_name.casefold()]
                    break
        _apply_ip_story(story, catalog, align, vis_hit, edit)
        if soft_report and _is_soft_path_align(align):
            _enrich_soft_pair_story(
                story,
                align,
                catalog,
                vis_hit,
                edit,
                vis_by_fold,
                dnac_name,
                ml,
            )
            if not vis_hit and dnac_name and dnac_name.casefold() in vis_by_fold:
                vis_hit = vis_by_fold[dnac_name.casefold()]
                _apply_ip_story(story, catalog, align, vis_hit, edit)
        _attach_followup_facts(
            story,
            ml,
            _label_for(story_action, align),
            align,
            catalog,
            same_place_index,
            same_ip_index,
        )
        if _is_potential_high(align) or _is_potential_high(story_action):
            story["potential_high"] = "yes"
        story["link_review_tag"] = _s(
            (mod or {}).get("link_review_tag")
            or (action or {}).get("link_review_tag")
            or (nm or {}).get("link_review_tag")
            or story.get("link_review_tag")
        )
        story["reachability"] = _s(
            (align or {}).get("reachability")
            or (catalog or {}).get("reachability")
            or story.get("reachability")
        )
        if not story["reachability"]:
            ctrl_status, _src = _controller_status_fields(align, catalog)
            story["reachability"] = ctrl_status
        story["story_bucket"] = _s((align or {}).get("bucket") or (align or {}).get("story_bucket"))
        story["source_identity_mismatch"] = _s((align or {}).get("source_identity_mismatch"))
        issues = _issues_for(
            story=story,
            bucket=bucket,
            on_modified=mod is not None,
            on_good=g is not None and mod is None,
            on_nm=nm is not None,
            dnac_port=port,
            ml=ml,
            action=nm or mod or story_action,
        )
        row = _row_from(
            story=story,
            issues=issues,
            align=align,
            catalog=catalog,
            action=story_action,
            dnac_port=port,
            bucket=bucket,
        )
        row["_key"] = key
        row["_visio_owner"] = _row_visio_owner(
            align, catalog, bucket=bucket, soft_report=soft_report
        )
        if soft_report and story.get("soft_pair_display") == "yes":
            row["_soft"] = "yes"
        if not row["_visio_owner"]:
            _strip_visio_from_row(row)
        decided[key] = row
        if n_keys and (n_key == 1 or n_key % 50 == 0 or n_key == n_keys):
            shown = (
                _s(row.get("Catalog AP name"))
                or _s(row.get("Visio name before"))
                or _s(row.get("Visio name after"))
                or "(no name)"
            )
            print(
                f"05 report {n_key}/{n_keys} {shown} — {_s(row.get('Status')) or 'Needs a person'}",
                flush=True,
            )
            _progress_emit(
                "05",
                f"report rows {n_key}/{n_keys}",
                done=n_key,
                total=n_keys,
            )
    if n_keys:
        print(
            f"05 report rows classified ({n_keys}/{n_keys}) — "
            "continuing (accuracy, sheets, Excel save). Not finished yet.",
            flush=True,
        )
        _progress_emit(
            "05",
            "report rows done — accuracy and Excel next",
            done=n_keys,
            total=n_keys,
        )

    def _covered_norms(rows: list[dict]) -> tuple[set[str], set[str]]:
        folds: set[str] = set()
        norms: set[str] = set()
        for row in rows:
            for col in (
                "Catalog AP name",
                "Visio name before",
                "Visio name after",
                "_dnac_name",
                "_nce_name",
                "_lldp_name",
            ):
                text = _s(row.get(col))
                if not text:
                    continue
                folds.add(text.casefold())
                norm = _norm(ml, text)
                if norm:
                    norms.add(norm)
        return folds, norms

    def _stamp_identity_drawing_name(rows: list[dict]) -> None:
        """Keep the drawing name on an identity Review row so coverage stays one row."""
        for row in rows:
            story = _s(row.get("_story_bucket"))
            if "identity differs" not in story.casefold():
                continue
            if _s(row.get("Visio name before") or row.get("Visio name after")):
                continue
            for name in (
                _s(row.get("_lldp_name")),
                _s(row.get("_nce_name")),
                _s(row.get("_dnac_name")),
            ):
                vis = _visio_exact(name) if name else None
                if not vis:
                    continue
                vname = _visio_name(vis)
                row["Visio name before"] = vname
                row["Visio name after"] = vname
                row["Visio page"] = vis.get("page") or vis.get("visio_page") or ""
                row["Visio file"] = _file_name(
                    _s(vis.get("source_file") or vis.get("visio_source_file"))
                )
                where = _s(row.get("Where this AP is"))
                if "Visio" not in where:
                    row["Where this AP is"] = (
                        f"{where}, Visio" if where else "Visio"
                    )
                break

    added: list[dict] = []
    folds, norms = _covered_norms(list(decided.values()))

    vis_by_fold: dict[str, dict] = {}
    vis_by_norm: dict[str, dict] = {}
    for vis in visio_rows:
        vname = _visio_name(vis)
        if not vname:
            continue
        vis_by_fold.setdefault(vname.casefold(), vis)
        vnorm = _norm(ml, vname)
        if vnorm:
            vis_by_norm.setdefault(vnorm, vis)

    def _visio_exact(name: str) -> dict | None:
        text = _s(name)
        if not text:
            return None
        hit = vis_by_fold.get(text.casefold())
        if hit and _norm(ml, _visio_name(hit)) == _norm(ml, text):
            return hit
        hit = vis_by_norm.get(_norm(ml, text))
        if hit and _norm(ml, _visio_name(hit)) == _norm(ml, text):
            return hit
        return None

    def _finished_exact_pair(catalog: dict, vis: dict) -> dict:
        name = _s(catalog.get("ap_name")) or _visio_name(vis)
        port = _trusted_neighbor_port(None, None, catalog)
        vis_action = {
            "dnac_ap_name": name,
            "visio_ap_name": _visio_name(vis),
            "visio_port": vis.get("visio_port") or vis.get("port"),
            "visio_page": vis.get("page") or vis.get("visio_page"),
            "visio_source_file": vis.get("source_file") or vis.get("visio_source_file"),
            "ap_text": vis.get("ap_text") or "",
            "interface_text": vis.get("interface_text") or "",
            "ap_shape_id": vis.get("ap_shape_id") or vis.get("shape_id") or "",
            "potential_high": "yes" if _is_potential_high(vis) else "",
            "dnac_port": port,
        }
        story = _story(vis_action, _blank_edit(), ml, port)
        story["catalog"] = name
        story["before_name"] = _visio_name(vis)
        story["name_after"] = _visio_name(vis)
        story["name_change"] = "Not changed"
        _apply_ip_story(story, catalog, None, vis, _blank_edit())
        if _is_potential_high(vis):
            story["potential_high"] = "yes"
        _attach_followup_facts(
            story, ml, _label_for(vis, vis_action), None, catalog, same_place_index, same_ip_index
        )
        issues = [CODE_FINISHED_MATCH]
        for ip_code in _ip_followup_codes(story):
            if ip_code not in issues:
                issues.append(ip_code)
        _apply_controller_status_contradiction_issues(story, issues)
        if story.get("same_place"):
            issues.append(CODE_SAME_PLACE)
        issues = _apply_no_ap_name_rule(issues, story)
        row = _row_from(
            story=story,
            issues=issues,
            align=None,
            catalog=catalog,
            action=vis_action,
            dnac_port=port,
            bucket="ALIGNED",
        )
        row["_visio_owner"] = not (catalog and _catalog_hit_is_stale(catalog))
        if not row["_visio_owner"]:
            _strip_visio_from_row(row)
        return row

    def _take(name: str) -> None:
        text = _s(name)
        if not text:
            return
        folds.add(text.casefold())
        norm = _norm(ml, text)
        if norm:
            norms.add(norm)

    for src in list(align_rows) + list(good) + list(modified) + list(not_modified):
        _take(src.get("dnac_ap_name"))
        _take(_visio_name(src))
        _take(src.get("nearest_visio_ap_name"))
        _take(src.get("DNAC_name"))
        _take(src.get("NCE_name"))
        _take(src.get("LLDP_name"))
        _take(src.get("dnac_name"))
        _take(src.get("nce_name"))
        _take(src.get("lldp_name"))
    seen_edits: set[int] = set()
    for info in edits.values():
        marker = id(info)
        if marker in seen_edits:
            continue
        seen_edits.add(marker)
        _take(info.get("row_visio"))
        _take(info.get("name_attempted"))

    # Catalog "add to Visio" that already matches a Visio high-potential name
    # (same full name) is Finished, not a missing shape.
    for key, row in list(decided.items()):
        if not _row_has_code(row, CODE_ADD) and not _row_has_code(
            row, CODE_MISS_CATALOG
        ):
            continue
        align = align_by.get(key) or {}
        if _align_row_is_stale_review(align):
            continue
        cat_name = _s(row.get("Catalog AP name"))
        vis = _visio_exact(cat_name)
        if not vis:
            continue
        catalog = _lookup_catalog(
            cat_fold,
            cat_norm,
            ml,
            cat_name,
            vendor=_s(row.get("AP vendor")),
            prefer=_prefer_catalog(align) or "live",
        )
        if not catalog or _catalog_hit_is_stale(catalog):
            continue
        if _catalog_hostname_has_sibling_identities(catalog, decided):
            continue
        decided[key] = _finished_exact_pair(catalog, vis)
        decided[key]["_key"] = key
        decided[key]["_visio_owner"] = True

    covered_cat_keys = {
        key
        for r in decided.values()
        if (key := r.get("_catalog_key")) is not None
    }
    for cat in catalog_rows:
        name = _s(cat.get("ap_name"))
        if not name:
            continue
        vendor = _s(cat.get("ap_vendor"))
        cat_key = _catalog_coverage_key(cat)
        # Same hostname can be two identities (Cisco DNAC vs Huawei NCE).
        # Only skip when this exact name+vendor is already on the report.
        if cat_key in covered_cat_keys:
            continue
        if (
            name.casefold() in folds or _norm(ml, name) in norms
        ) and _s(cat.get("identity_class")) not in {
            "split_out_name_ip_mac_conflict",
            "same_source_name_conflict",
        }:
            continue
        vis = _visio_exact(name)
        # Identity-split twins must not steal the Visio shape already paired
        # to the live sibling — leave Visio on the LLDP/NCE row.
        if (
            vis
            and not _catalog_hit_is_stale(cat)
            and _s(cat.get("identity_class")) not in {
                "split_out_name_ip_mac_conflict",
                "same_source_name_conflict",
            }
            and not _catalog_hostname_has_sibling_identities(cat, decided)
        ):
            row = _finished_exact_pair(cat, vis)
            row["_key"] = ("cat", *cat_key)
            row["_visio_owner"] = True
            decided[row["_key"]] = row
            added.append(name)
            covered_cat_keys.add(cat_key)
            folds.add(name.casefold())
            norm = _norm(ml, name)
            if norm:
                norms.add(norm)
            continue
        port = _trusted_neighbor_port(None, None, cat)
        story = _story(
            {"dnac_ap_name": name, "ap_vendor": vendor},
            _blank_edit(),
            ml,
            port,
        )
        story["catalog"] = name
        _apply_ip_story(story, cat, None, None, _blank_edit())
        _attach_followup_facts(story, ml, "", None, cat, same_place_index, same_ip_index)
        id_class = _s(cat.get("identity_class"))
        if id_class == "same_source_name_conflict":
            miss_issues = [CODE_SAME_SOURCE_DUP]
            miss_bucket = "SAME_SOURCE_DUP_REVIEW"
        elif id_class == "split_out_name_ip_mac_conflict":
            miss_issues = [CODE_IDENTITY_SPLIT]
            miss_bucket = "IDENTITY_SPLIT_REVIEW"
        else:
            miss_issues = [CODE_MISS_CATALOG]
            miss_bucket = ""
        for ip_code in _ip_followup_codes(story):
            if ip_code not in miss_issues:
                miss_issues.append(ip_code)
        _apply_controller_status_contradiction_issues(story, miss_issues)
        if story.get("same_place"):
            miss_issues.append(CODE_SAME_PLACE)
        miss_issues = _apply_no_ap_name_rule(miss_issues, story)
        row = _row_from(
            story=story,
            issues=miss_issues,
            align=None,
            catalog=cat,
            action={"dnac_ap_name": name, "ap_vendor": vendor},
            dnac_port=port,
            bucket=miss_bucket,
        )
        row["_key"] = ("cat", *cat_key)
        row["_visio_owner"] = False
        _strip_visio_from_row(row)
        decided[row["_key"]] = row
        added.append(name)
        covered_cat_keys.add(cat_key)
        folds.add(name.casefold())
        norm = _norm(ml, name)
        if norm:
            norms.add(norm)

    _dedupe_decided_by_catalog_key(decided)
    _fix_same_name_visio_owners(decided)

    for cat in catalog_rows:
        _take(cat.get("ap_name"))
        _take(cat.get("DNAC_name"))
        _take(cat.get("NCE_name"))
        _take(cat.get("LLDP_name"))

    for vis in visio_rows:
        name = _visio_name(vis)
        if not name:
            continue
        if name.casefold() in folds or _norm(ml, name) in norms:
            continue
        pot_high = _is_potential_high(vis)
        catalog = _lookup_catalog(cat_fold, cat_norm, ml, name)
        exact_catalog = bool(
            catalog
            and _norm(ml, name)
            and _norm(ml, name) == _norm(ml, catalog.get("ap_name"))
        )
        vis_action = {
            "visio_ap_name": name,
            "visio_port": vis.get("visio_port") or vis.get("port"),
            "visio_page": vis.get("page") or vis.get("visio_page"),
            "visio_source_file": vis.get("source_file") or vis.get("visio_source_file"),
            "ap_text": vis.get("ap_text") or "",
            "interface_text": vis.get("interface_text") or "",
            "ap_shape_id": vis.get("ap_shape_id") or vis.get("shape_id") or "",
            "potential_high": "yes" if pot_high else "",
        }
        if exact_catalog:
            port = _trusted_neighbor_port(None, None, catalog)
            story = _story(
                {
                    **vis_action,
                    "dnac_ap_name": _s(catalog.get("ap_name")),
                    "dnac_port": port,
                },
                _blank_edit(),
                ml,
                port,
            )
            story["catalog"] = _s(catalog.get("ap_name"))
            story["before_name"] = name
            story["name_after"] = name
            story["name_change"] = "Not changed"
            _apply_ip_story(story, catalog, None, vis, _blank_edit())
            _attach_followup_facts(
                story, ml, _label_for(vis, vis_action), None, catalog, same_place_index, same_ip_index
            )
            miss_issues = [CODE_FINISHED_MATCH]
            for ip_code in _ip_followup_codes(story):
                if ip_code not in miss_issues:
                    miss_issues.append(ip_code)
            _apply_controller_status_contradiction_issues(story, miss_issues)
            if story.get("same_place"):
                miss_issues.append(CODE_SAME_PLACE)
            miss_issues = _apply_no_ap_name_rule(miss_issues, story)
            row = _row_from(
                story=story,
                issues=miss_issues,
                align=None,
                catalog=catalog,
                action=vis_action,
                dnac_port=port,
                bucket="ALIGNED",
            )
        else:
            story = _story(vis_action, _blank_edit(), ml, "")
            _apply_ip_story(story, catalog if exact_catalog else None, None, vis, _blank_edit())
            _attach_followup_facts(story, ml, _label_for(vis, vis_action), None, None)
            if pot_high:
                miss_issues = [CODE_NO_AP_IN_NAME]
            else:
                miss_issues = [CODE_MISS_VISIO]
            for ip_code in _ip_followup_codes(story):
                if ip_code not in miss_issues:
                    miss_issues.append(ip_code)
            if story.get("port_range"):
                miss_issues.append(CODE_PORT_RANGE)
            row = _row_from(
                story=story,
                issues=miss_issues,
                align=None,
                catalog=None,
                action={
                    "visio_ap_name": name,
                    "visio_port": vis.get("visio_port") or vis.get("port"),
                    "visio_page": vis.get("page") or vis.get("visio_page"),
                    "visio_source_file": vis.get("source_file") or vis.get("visio_source_file"),
                },
                dnac_port="",
                bucket="VISIO_ONLY_REVIEW",
            )
        row["_key"] = ("visio", name.casefold())
        if row["_key"] in decided:
            continue
        decided[row["_key"]] = row
        added.append(name)
        folds.add(name.casefold())
        norm = _norm(ml, name)
        if norm:
            norms.add(norm)

    all_aps = list(decided.values())
    all_aps.sort(
        key=lambda r: (
            0 if r.get("_needs") else 1,
            r.get("Detail reasons") or "",
            (r.get("Catalog AP name") or r.get("Visio name before") or "").casefold(),
        )
    )

    followups = [r for r in all_aps if r.get("_needs")]
    good_rows = [
        r
        for r in all_aps
        if not r.get("_needs")
        and r.get("Status") == CODE_FINISHED_MATCH
        and not _row_is_unreachable(r)
    ]

    modified_rows = []
    for src in modified:
        key = _alignment_key_for(src, align_by, align_names)
        base = dict(decided.get(key) or {})
        # Recompute the story from this specific write so each Modified row
        # matches that shape's log line.
        align = align_by.get(key) or {}
        catalog = _lookup_catalog(
            cat_fold,
            cat_norm,
            ml,
            _s(src.get("dnac_ap_name")),
            _visio_name(src),
            vendor=_s(src.get("ap_vendor") or align.get("ap_vendor")),
            prefer=_prefer_catalog(align or src),
        )
        port = _trusted_neighbor_port(src, align, catalog)
        edit = _find_edit(edits, _s(src.get("dnac_ap_name")), _visio_name(src))
        src = dict(src)
        src["action_bucket"] = _s(src.get("action_bucket")) or "modified_in_visio"
        story = _story(src, edit, ml, port)
        if not story["catalog"]:
            story["catalog"] = _s(src.get("dnac_ap_name") or (catalog or {}).get("ap_name"))
        dnac_nm = _s(src.get("dnac_ap_name") or story.get("catalog"))
        vis_hit = None
        if soft_report and _is_soft_path_align(align):
            for candidate_name in (_visio_name(align), _visio_name(src), dnac_nm):
                if candidate_name and candidate_name.casefold() in vis_by_fold:
                    vis_hit = vis_by_fold[candidate_name.casefold()]
                    break
            _enrich_soft_pair_story(
                story,
                align,
                catalog,
                vis_hit,
                edit,
                vis_by_fold,
                dnac_nm,
                ml,
            )
        _attach_followup_facts(story, ml, _label_for(src, align), align, catalog, same_place_index, same_ip_index)
        bucket = _s(align.get("alignment_bucket"))
        story["ip_source_split"] = _valid_ip_split(catalog, align)
        story["story_bucket"] = _s((align or {}).get("bucket") or (align or {}).get("story_bucket"))
        story["source_identity_mismatch"] = _s((align or {}).get("source_identity_mismatch"))
        issues = _issues_for(
            story=story,
            bucket=bucket,
            on_modified=True,
            on_good=False,
            on_nm=key in nm_by if key else False,
            dnac_port=port,
            ml=ml,
            action=nm_by.get(key) if key else src,
        )
        row = _row_from(
            story=story,
            issues=issues,
            align=align,
            catalog=catalog,
            action=src,
            dnac_port=port,
            bucket=bucket,
        )
        # Keep All APs and this write in agreement: if this write still needs
        # a person, the key's All APs row must say so too.
        if key:
            row["_key"] = key
        if key and row.get("_needs") and key in decided and not decided[key].get("_needs"):
            decided[key] = row
        if base and not row.get("Where this AP is"):
            row["Where this AP is"] = base.get("Where this AP is", "")
        if soft_report and story.get("soft_pair_display") == "yes":
            row["_visio_owner"] = True
            row["_soft"] = "yes"
        elif key and decided.get(key, {}).get("_visio_owner") is True:
            row["_visio_owner"] = True
        elif row.get("_visio_owner") is not False:
            row["_visio_owner"] = _row_visio_owner(
                align, catalog, bucket=bucket, soft_report=soft_report
            )
        if row.get("_visio_owner") is False:
            _strip_visio_from_row(row)
        _stamp_visio_on_rows([row], vis_by_fold)
        modified_rows.append(row)

    # Rebuild All APs if any per-write row upgraded a key to needs-a-person.
    _note_huawei_visio_before(decided, modified_rows, ml)
    _fix_same_name_visio_owners(decided)
    all_aps = list(decided.values())
    _stamp_visio_on_rows(all_aps, vis_by_fold)
    _stamp_identity_drawing_name(all_aps)
    _sync_visio_compare(all_aps, vis_by_fold)
    _sync_visio_compare(modified_rows, vis_by_fold)
    _align_split_hostname_actions(all_aps)
    _enrich_same_name_human_copy(all_aps)
    catalog_names = [_s(c.get("ap_name")) for c in catalog_rows if _s(c.get("ap_name"))]
    _finalize_human_readable_rows(all_aps, catalog_names, catalog_rows)
    _apply_automation_outcomes(modified_rows, catalog_names)
    _apply_accuracy_metadata(modified_rows)
    focus_action.apply_focus_action(modified_rows)
    for row in all_aps:
        _clamp_report_source_columns(row)
    for row in modified_rows:
        _clamp_report_source_columns(row)
    all_aps.sort(
        key=lambda r: (
            0 if r.get("_needs") else 1,
            r.get("Detail reasons") or "",
            (r.get("Catalog AP name") or r.get("Visio name before") or "").casefold(),
        )
    )
    _enrich_paired_all_aps_row_pointers(all_aps)
    # Group the work list by Next step so a person can work top to bottom,
    # one kind of task at a time. Alphabetical Next step order is deliberate:
    # identical tasks stay next to each other.
    followups = sorted(
        (r for r in all_aps if r.get("_needs")),
        key=lambda r: (
            _s(r.get("Next step")).casefold(),
            _s(r.get("Catalog AP name") or r.get("Visio name before")).casefold(),
        ),
    )
    # Good / Modified: exclude unreachable APs (they stay on All APs + Human follow-up).
    good_rows = [
        r
        for r in all_aps
        if not r.get("_needs")
        and r.get("Status") == CODE_FINISHED_MATCH
        and not _row_is_unreachable(r)
    ]
    modified_rows = [r for r in modified_rows if not _row_is_unreachable(r)]
    modified_rows.sort(
        key=lambda r: (
            0 if r.get("Still needs a person") == "Yes" else 1,
            (r.get("Catalog AP name") or "").casefold(),
        )
    )

    folds, norms = _covered_norms(all_aps)
    missing: list[str] = []
    for cat in catalog_rows:
        name = _s(cat.get("ap_name"))
        if not name:
            continue
        if name.casefold() not in folds and _norm(ml, name) not in norms:
            missing.append(f"catalog: {name}")
    for vis in visio_rows:
        name = _visio_name(vis)
        if not name:
            continue
        if name.casefold() not in folds and _norm(ml, name) not in norms:
            missing.append(f"visio: {name}")
    decided_catalog_keys = {
        r.get("_catalog_key") for r in all_aps if r.get("_catalog_key") is not None
    }
    for key, src in align_by.items():
        if key in decided:
            continue
        cat = _lookup_catalog(
            cat_fold,
            cat_norm,
            ml,
            _s(src.get("dnac_ap_name")),
            _visio_name(src),
            vendor=_s(src.get("ap_vendor")),
            prefer=_prefer_catalog(src),
        )
        ck = _catalog_coverage_key(cat) if cat else None
        if ck and ck in decided_catalog_keys:
            continue
        if key not in {r.get("_key") for r in all_aps}:
            missing.append(
                "alignment: "
                + (_s(src.get("dnac_ap_name")) or _visio_name(src) or str(key))
            )
    action_keys = set(mod_by) | set(good_by) | set(nm_by)
    have = {r.get("_key") for r in all_aps}
    for key in action_keys:
        if key not in have and key not in decided:
            src = mod_by.get(key) or good_by.get(key) or nm_by.get(key) or {}
            missing.append(
                "04: " + (_s(src.get("dnac_ap_name")) or _visio_name(src) or str(key))
            )

    return {
        "all_aps": all_aps,
        "good": good_rows,
        "modified": modified_rows,
        "followups": followups,
        "potential_wrong": _potential_wrong_rows(all_aps),
        "added": added,
        "missing": missing,
        "catalog_count": sum(1 for r in catalog_rows if _s(r.get("ap_name"))),
        "visio_count": len({_norm(ml, _visio_name(r)) for r in visio_rows if _visio_name(r)}),
        "alignment_count": len(align_by),
        "align_rows": list(align_rows),
        "modified_source_count": len(modified),
        "good_source_count": len(good_by),
    }


def _widths(cols: list[str]) -> dict[str, int]:
    """Compact default widths; wrap fills the rest (IP/MAC often 2 lines)."""
    wide = {
        "Status": 22,
        "Next step": 42,
        "Focus action": 40,
        "Automation outcome": 28,
        "Why automation stopped": 36,
        "What to do": 34,
        "Why": 38,
        "What changed": 32,
        "What was not changed": 34,
        "Why it is not finished": 38,
        "What the person should do": 34,
        "Read this first": 28,
        "Switch text": 28,
        "Detail reasons": 40,
        "Problems detected": 44,
        "Confidence": 36,
        "Source snapshot": 52,
        "Catalog AP name": 32,
        "AP vendor": 10,
        "Switch vendor": 12,
        "IP": 18,
        "Shared IP with": 52,
        "Same name elsewhere": 52,
        "MAC": 20,
        "Visio name before": 30,
        "Visio name after": 30,
        "Name change": 12,
        "Interface port before": 14,
        "Interface port after": 14,
        "Port change": 12,
        "DNAC IP": 14,
        "NCE IP": 14,
        "LLDP IP": 14,
        "Trusted IP": 14,
        "Trusted IP from": 12,
        "How Visio found the IP": 28,
        "May auto-update IP?": 12,
        "Visio IP before": 14,
        "Visio IP after": 14,
        "IP vs trusted source": 22,
        "Where this AP is": 18,
        "Potential delete in": 14,
        "Controller tags": 26,
        "Twin hint": 36,
        "Twin conflict": 14,
        "Paired record — All APs row": 56,
        "Visio page": 18,
        "Visio file": 22,
        "Controller status": 18,
        "Controller status conflict": 28,
        "Work verdict": 28,
        "Follow-up code": 36,
        "Twin action": 36,
        "Status from": 12,
        "Controller export day": 14,
        "DNAC export day": 12,
        "NCE export day": 12,
        "LLDP export day": 12,
        "Mixed export sources": 10,
        "Controller snapshot date": 36,
        "05 run day": 12,
        "Visio drawing date": 14,
        "Neighbor discovery scope": 16,
        "Status vs previous": 28,
        "Status change detail": 44,
        "Report run at": 20,
        "Compared to snapshot": 28,
        "Diff vs previous": 18,
        "Diff vs previous detail": 36,
        "Prior 05 run": 22,
        "Change vs prior 05": 44,
        "Change vs prior 05 detail": 36,
        "Stale source warning": 40,
        "Neighbor port": 14,
        "DNAC/LLDP neighbor from:": 14,
        "Still needs a person": 12,
        "Person action": 56,
        "What was modified": 22,
        "What to do": 56,
        "Why": 44,
        "Result": 18,
        "AP name": 32,
        "AP IP": 16,
        "AP interface port": 20,
        "AP vendor": 12,
        "AP connected switch": 28,
        "Information from": 46,
        "Visio name": 30,
        "Port before": 16,
        "Port after": 16,
        "IP before": 16,
        "IP after": 16,
        "AP status": 22,
        "Status from": 16,
    }
    return {c: _scale_col_width(wide.get(c, 14)) for c in cols}


def _paint(cell, kind: str) -> None:
    if kind == "needs":
        cell.fill = s05.FILL_WARN
    elif kind == "updated":
        cell.fill = s05.FILL_NOTE
    elif kind == "ok":
        cell.fill = s05.FILL_OK
    elif kind == "bad":
        cell.fill = s05.FILL_BAD


def _write_table(wb: Workbook, title: str, rows: list[dict], cols: list[str]) -> None:
    ws = wb.create_sheet(title)
    bold_header = Font(bold=True, color="FFFFFF")
    for col_i, name in enumerate(cols, 1):
        cell = ws.cell(1, col_i, name)
        cell.fill = s05.HEADER_FILL
        cell.font = bold_header
        cell.alignment = WRAP_MID
    ws.row_dimensions[1].height = 32
    widths = _widths(cols)
    for col_i, name in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(col_i)].width = widths[name]
    n_rows = len(rows)
    if not n_rows:
        print(f"05 writing sheet {title} 0/0", flush=True)
    for row_i, row in enumerate(rows, 2):
        data_n = row_i - 1
        if n_rows and (data_n == 1 or data_n % 200 == 0 or data_n == n_rows):
            print(f"05 writing sheet {title} {data_n}/{n_rows}", flush=True)
        ws.row_dimensions[row_i].height = 60
        for col_i, name in enumerate(cols, 1):
            cell = ws.cell(row_i, col_i, row.get(name, ""))
            cell.alignment = WRAP
        status = _s(row.get("Status"))
        still = _s(row.get("Still needs a person"))
        if "Result" in cols:
            result = _s(row.get("Result"))
            result_cell = ws.cell(row_i, cols.index("Result") + 1)
            if result == "Needs a person":
                _paint(result_cell, "needs")
            elif result == "Visio updated":
                _paint(result_cell, "updated")
            elif result == "Already matched":
                _paint(result_cell, "ok")
        if "Status" in cols:
            status_cell = ws.cell(row_i, cols.index("Status") + 1)
            if status.startswith("Needs"):
                _paint(status_cell, "needs")
            elif "updated" in status:
                _paint(status_cell, "updated")
            elif status.startswith("Finished"):
                _paint(status_cell, "ok")
        if "Still needs a person" in cols:
            still_cell = ws.cell(row_i, cols.index("Still needs a person") + 1)
            _paint(still_cell, "needs" if still == "Yes" else "ok")
        if "Next step" in cols:
            nstep_kind = _next_step_paint_kind(row.get("Next step"))
            if nstep_kind:
                _paint_fill(ws.cell(row_i, cols.index("Next step") + 1), nstep_kind)
        if "Read this first" in cols and still == "Yes":
            _paint(ws.cell(row_i, 1), "needs")
    last = max(1, len(rows) + 1)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddHeader.left.text = title
    ws.oddFooter.right.text = "Page &P of &N"
    ws.print_title_rows = "1:1"
    ws.page_setup.horizontalCentered = True
    ws.sheet_view.zoomScale = 110


def _names_of(row: dict, cols: tuple[str, ...]) -> set[str]:
    found = set()
    for col in cols:
        text = _s(row.get(col)).casefold()
        if text:
            found.add(text)
    return found


def _on_modified(row: dict, modified_names: set[str]) -> bool:
    return bool(_names_of(row, ("Catalog AP name", "Visio name before", "Visio name after")) & modified_names)


def _paint_fill(cell, kind: str) -> None:
    fill = FILL_KEY.get(kind)
    if fill is not None:
        cell.fill = fill


def _write_potential_wrong(wb: Workbook, rows: list[dict], *, index: int) -> None:
    """Sheet: APs whose Visio name↔port↔IP link may be wrong even when values
    match DNAC/LLDP/NCE. Banner explains the two check types; Check type cells
    are color-coded (gold = Detection, purple = Classification, orange = both).
    """
    ws = wb.create_sheet("Potential wrong pairing", index)
    ws.sheet_properties.tabColor = "C65911"
    ncols = len(POTENTIAL_WRONG_COLS)
    last_col = get_column_letter(ncols)
    ws["A1"] = (
        "Potential wrong pairing — check these APs by hand if you need a "
        "100% correct Visio"
    )
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells(f"A1:{last_col}1")
    ws["A2"] = (
        "Every value on these rows may still match DNAC/LLDP/NCE, but the link "
        "between AP name ↔ interface port ↔ IP on the drawing may point at the "
        "wrong shape. Check type: Detection = the link on the drawing may be "
        "wrong. Classification = the Status / Next step bucket may be wrong "
        "because of it. Open the Visio page in the last two columns and confirm "
        "each row before accepting it."
    )
    ws["A2"].alignment = WRAP
    ws["A2"].font = Font(size=11)
    ws.merge_cells(f"A2:{last_col}2")
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 60
    bold_header = Font(bold=True, color="FFFFFF")
    for col_i, name in enumerate(POTENTIAL_WRONG_COLS, 1):
        cell = ws.cell(3, col_i, name)
        cell.fill = s05.HEADER_FILL
        cell.font = bold_header
        cell.alignment = WRAP_MID
    ws.row_dimensions[3].height = 32
    widths = _widths(POTENTIAL_WRONG_COLS)
    widths["Check type"] = _scale_col_width(22)
    widths["What to check"] = _scale_col_width(46)
    widths["Why it may be wrong"] = _scale_col_width(18)
    for col_i, name in enumerate(POTENTIAL_WRONG_COLS, 1):
        ws.column_dimensions[get_column_letter(col_i)].width = widths[name]
    if not rows:
        cell = ws.cell(4, 1, "No potential wrong pairing found in this run.")
        cell.alignment = WRAP
        _paint_fill(cell, "green")
    for row_i, row in enumerate(rows, 4):
        ws.row_dimensions[row_i].height = 60
        for col_i, name in enumerate(POTENTIAL_WRONG_COLS, 1):
            cell = ws.cell(row_i, col_i, row.get(name, ""))
            cell.alignment = WRAP
        check_type = _s(row.get("Check type"))
        type_cell = ws.cell(row_i, 1)
        if check_type == "Detection":
            _paint_fill(type_cell, "gold")
        elif check_type == "Classification":
            _paint_fill(type_cell, "purple")
        else:
            _paint_fill(type_cell, "orange")
        status = _s(row.get("Status"))
        status_cell = ws.cell(row_i, POTENTIAL_WRONG_COLS.index("Status") + 1)
        if status.startswith("Needs"):
            _paint(status_cell, "needs")
        elif "updated" in status:
            _paint(status_cell, "updated")
        elif status.startswith("Finished"):
            _paint(status_cell, "ok")
        nstep_kind = _next_step_paint_kind(row.get("Next step"))
        if nstep_kind:
            _paint_fill(
                ws.cell(row_i, POTENTIAL_WRONG_COLS.index("Next step") + 1),
                nstep_kind,
            )
    last = max(3, len(rows) + 3)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{last_col}{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddHeader.left.text = "Potential wrong pairing"
    ws.oddFooter.right.text = "Page &P of &N"
    ws.print_title_rows = "3:3"
    ws.page_setup.horizontalCentered = True
    ws.sheet_view.zoomScale = 110


def _followup_guide_rows() -> list[dict]:
    """One row per follow-up code: meaning and what a person should do."""
    return [
        {
            "Follow-up code": CODE_FINISHED_MATCH,
            "Kind": "Finished",
            "What it means": (
                "The Visio AP name and the trusted interface already match the catalog "
                "(DNAC / NCE / LLDP). The script did not need to change the drawing."
            ),
            "What you should do": (
                "Nothing for this AP while Controller status conflict is blank. "
                "If that column is filled, the row should already be Needs a person — "
                "reconcile the controllers before treating the AP as closed."
            ),
            "Typical cause": "Names and ports already aligned, or a high-potential Visio name that exactly matches the catalog.",
        },
        {
            "Follow-up code": CODE_FINISHED_UPDATED,
            "Kind": "Finished",
            "What it means": (
                "04 wrote the AP name and/or interface on Visio, the text stayed on the file, "
                "and there is a trusted neighbor port to check against."
            ),
            "What you should do": (
                "Nothing further for the name/port. Open Modified if you need before/after proof. "
                "Visio name before is the old drawing text."
            ),
            "Typical cause": "Safe rename or port update applied and verified.",
        },
        {
            "Follow-up code": CODE_PRIOR_CONTRADICTION,
            "Kind": "Needs a person",
            "What it means": (
                "This row was Finished, but fingerprints vs the previous day's 05 snapshot "
                "contradict (status, IP, port, or needs flipped)."
            ),
            "What you should do": (
                "Read Diff vs previous detail and Source snapshot. Confirm which run is correct "
                "before closing the AP on Visio or deleting in a controller."
            ),
            "Typical cause": "Re-run after partial edits, twin swap, or mixed-age controller exports.",
        },
        {
            "Follow-up code": CODE_PRIOR_SUBSTANTIVE,
            "Kind": "Needs a person",
            "What it means": (
                "This row was Finished, but IP/port/status/needs or similar changed "
                "substantively vs the previous day's snapshot (not a cosmetic tweak)."
            ),
            "What you should do": (
                "Read Diff vs previous detail. Confirm Visio and controllers still match "
                "the story you want before marking the AP closed."
            ),
            "Typical cause": "New DNAC/NCE export, manual edit, or mixed-age LLDP after re-run.",
        },
        {
            "Follow-up code": CODE_MIXED_EXPORT_VERIFY,
            "Kind": "Needs a person",
            "What it means": (
                "DNAC/NCE and LLDP exports come from different calendar days. "
                "A Finished row may still look aligned while neighbors or reachability are stale."
            ),
            "What you should do": (
                "1) Read Controller snapshot date on the row. "
                "2) Confirm neighbor port on site or re-export LLDP for the same day as DNAC/NCE. "
                "3) Do not delete in DNAC/NCE solely from old LLDP text."
            ),
            "Typical cause": "No LLDP folder for the newest DNAC/NCE by_date day (LLDP fallback).",
        },
        {
            "Follow-up code": CODE_ADD,
            "Kind": "Needs a person",
            "What it means": (
                "The AP is in the catalog (DNAC and/or NCE and/or LLDP) and there is no Visio shape "
                "for that hostname. The script never draws a new shape by itself."
            ),
            "What you should do": (
                "1) Find the correct page and closet on the site drawing. "
                "2) Add an AP name plate using the Catalog AP name. "
                "3) If DNAC port is filled, put that interface on the box (or the LLDP port when the note says so). "
                "4) Do not invent a second shape if a same-place / Cisco-to-Huawei row already explains a rename."
            ),
            "Typical cause": "New live AP, or Visio never updated after install.",
        },
        {
            "Follow-up code": CODE_NO_AP_IN_NAME,
            "Kind": "Needs a person",
            "What it means": (
                "The hostname looks like an AP path (site/floor/closet) but has no APn token (AP1, AP2, …). "
                "This stays Needs a person even when Visio already equals the catalog name — "
                "a matching no-APn catalog hostname is not a finished name. "
                "Low potential plates are not on this report."
            ),
            "What you should do": (
                "1) Open the Visio page and shape listed on the row. "
                "2) Confirm it is a real AP (icon, IP, port). "
                "3) Rename the label so it includes the AP number. "
                "4) If the catalog name also has no APn, fix that controller hostname too. "
                "5) If it is a switch, firewall, or temp device, remove or reclassify the label — do not leave it as an AP."
            ),
            "Typical cause": "Missing APn, e.g. Corridor-Goods lift_1 (even when NCE stores the same string).",
        },
        {
            "Follow-up code": CODE_DELETE_OLD_DNAC,
            "Kind": "Needs a person",
            "What it means": (
                "Same closet, same room text, same IP, two AP numbers: the down side is Cisco-only in DNAC, "
                "the up side is Huawei-only in NCE, and the Visio port slot matches the Huawei/LLDP port. "
                "Evidence supports a Cisco → Huawei replacement."
            ),
            "What you should do": (
                "1) Delete the old Cisco AP hostname in DNAC (the down name on this row). "
                "2) Do not add a second Visio shape. "
                "3) Confirm the Visio shape already shows the Huawei (up) name after 04. "
                "4) Leave the Huawei catalog row; it should be Finished once the rename stayed."
            ),
            "Typical cause": "SSP/1F Admin Office style migration: AP2 down in DNAC, AP1 up in NCE, same IP and port slot.",
        },
        {
            "Follow-up code": CODE_SAME_IP_REPLACE,
            "Kind": "Needs a person",
            "What it means": (
                "Two different catalog names share one IP. One side is up and the other is down. "
                "Closet or room text does not match, so this is not the strict same-place / delete-old-Cisco case."
            ),
            "What you should do": (
                "1) Do not add a second Visio shape until you check both names. "
                "2) If the up AP replaced the down AP, delete or retire the down controller record "
                "and keep the up hostname on Visio. "
                "3) If they are two different APs that only reused an IP, leave the down AP as unreachable "
                "and do not delete it."
            ),
            "Typical cause": "Cisco down and Huawei up on the same IP after a closet rename, such as IDF-R3 to DC-R2509.",
        },
        {
            "Follow-up code": CODE_SAME_PLACE,
            "Kind": "Needs a person",
            "What it means": (
                "Two catalog names share closet + room text + IP, with different AP numbers, one up and one down. "
                "Only the down name was on Visio. This is not a second AP at a new place."
            ),
            "What you should do": (
                "1) Do not add a second shape. "
                "2) If the up AP replaced the down AP, rename the existing Visio shape to the up hostname "
                "(04 may already have done this when SAME_PLACE_VISIO_RENAME is on). "
                "3) If this is also Cisco→Huawei with matching ports, prefer the delete-old-DNAC wording on the down row."
            ),
            "Typical cause": "AP number changed at the same physical place; Visio still had the old number.",
        },
        {
            "Follow-up code": CODE_REACH_SPLIT,
            "Kind": "Needs a person",
            "What it means": (
                "This catalog row is in two or more of DNAC / NCE / LLDP, and at least one "
                "source says the AP is up while another says down. Controller status conflict "
                "repeats the mismatch. Visio may already follow the live up side, but the row "
                "stays open until inventories agree."
            ),
            "What you should do": (
                "1) Read Controller status and Controller status conflict. "
                "2) Trust the up source(s) for live drawing values when this run already applied them. "
                "3) Fix or retire the down record in DNAC/NCE. Do not copy down-side CDP onto Visio."
            ),
            "Typical cause": (
                "Unreachable (DNAC) with Up (LLDP), or Offline (NCE) with Up (LLDP), on the same hostname."
            ),
        },
        {
            "Follow-up code": CODE_SAME_SOURCE_DUP,
            "Kind": "Needs a person",
            "What it means": (
                "Two catalog rows share the same hostname inside one source (usually two DNAC "
                "records) but IP/MAC differ. One is often Decom/unreachable; the other is the "
                "live AP also seen in LLDP. They are repeated inventory, not one AP."
            ),
            "What you should do": (
                "1) Keep Visio on the live / LLDP-backed twin. "
                "2) When Potential delete in shows Yes (DNAC) or Yes (NCE), retire that "
                "duplicate record in that controller (Decom / Under Maintenance tags stay in Detail)."
            ),
            "Typical cause": "AP hardware was replaced but DNAC kept the old hostname as a second record.",
        },
        {
            "Follow-up code": CODE_IDENTITY_SPLIT,
            "Kind": "Needs a person",
            "What it means": (
                "The catalog kept two rows with the same AP hostname but different IP and/or MAC "
                "(often a Cisco DNAC leftover beside a Huawei NCE+LLDP live record). They are not "
                "one AP. Visio already belongs to the live twin — do not add a second shape and "
                "do not treat this as a missing CDP/LLDP neighbor."
            ),
            "What you should do": (
                "1) Read Related / Detail for the sibling hostname+sources. "
                "2) Keep the Visio shape on the live (usually NCE+LLDP) row. "
                "3) When Potential delete in shows Yes (DNAC) or Yes (NCE), retire that stale record there."
            ),
            "Typical cause": "Cisco→Huawei cutover reused the hostname while IP and MAC changed.",
        },
        {
            "Follow-up code": CODE_MAC_CONFLICT,
            "Kind": "Needs a person",
            "What it means": (
                "The MAC the AP broadcasts on the wire (LLDP) matches neither the DNAC nor the "
                "NCE record kept under this name. A different physical AP is on this port, so "
                "nothing about this AP is trusted and Visio is left untouched."
            ),
            "What you should do": (
                "1) Read Detail for the wire MAC and both controller MACs. "
                "2) Check on-site which AP is really on this port (swap, replacement, or rogue). "
                "3) Fix the controller record, then re-run."
            ),
            "Typical cause": "AP hardware was swapped but the controllers kept the old record under the same name.",
        },
        {
            "Follow-up code": CODE_MAC_VERIFIED,
            "Kind": "Informational",
            "What it means": (
                "Both controllers have a record for this name, and the MAC on the wire matches "
                "exactly one of them. That controller owns the live AP; its IP, name, and vendor "
                "are trusted, and the other controller's record is old hardware."
            ),
            "What you should do": (
                "Nothing for Visio. When convenient, retire the stale record on the other "
                "controller so the catalog stays clean."
            ),
            "Typical cause": "Cisco-to-Huawei migration: the DNAC record is stale while NCE and LLDP describe the live AP.",
        },
        {
            "Follow-up code": CODE_STATUS_SPLIT,
            "Kind": "Needs a person",
            "What it means": (
                "The same AP name is in both DNAC and NCE, and one side is up (Reachable/Normal/…) "
                "while the other is down (Unreachable/Non-registered/…). Controller status lists both."
            ),
            "What you should do": (
                "1) Read Controller status: value (DNAC), value (NCE). "
                "2) Trust the up side for live work. Interface follows the up side "
                "(DNAC CDP when DNAC is up; LLDP when NCE is up, because NCE has no switch port). "
                "3) Clean or retire the down controller record after you confirm which is real."
            ),
            "Typical cause": "Dual-homed inventory during migration, or a stale down record left on one controller.",
        },
        {
            "Follow-up code": CODE_PORT_RANGE,
            "Kind": "Needs a person",
            "What it means": (
                "The Visio interface is a shared range such as GE1/0/44-46 covering several AP names on one label. "
                "04 will not rewrite that shared range."
            ),
            "What you should do": (
                "1) Keep the APs paired for review. "
                "2) Split the range into one port per AP on the drawing (or one shape per AP). "
                "3) Match each port to the catalog neighbor. "
                "4) Re-run 04/05 after the drawing is corrected."
            ),
            "Typical cause": "Old multi-AP annotation on one port text, e.g. PHS-CSC AP4–AP6.",
        },
        {
            "Follow-up code": CODE_NO_NEIGHBOR,
            "Kind": "Needs a person",
            "What it means": (
                "The Visio name was updated (or was ready to update), but DNAC/LLDP has no trusted neighbor port, "
                "so the interface could not be checked or finished."
            ),
            "What you should do": (
                "1) Accept the name change if Modified shows it stayed. "
                "2) Enable CDP/LLDP on the access switch and wait for DNAC/LLDP to show the neighbor. "
                "3) Then put that port on Visio, or re-run 04 once the neighbor exists."
            ),
            "Typical cause": "Name fixed first; wire/neighbor data still missing.",
        },
        {
            "Follow-up code": CODE_LLDP,
            "Kind": "Needs a person",
            "What it means": "The AP is up in the catalog, but there is no DNAC/LLDP neighbor port to copy onto Visio.",
            "What you should do": (
                "Enable CDP/LLDP on the access switch. After DNAC or LLDP shows the neighbor, "
                "write that interface on the Visio box (or re-run the pipeline)."
            ),
            "Typical cause": "Neighbor discovery off or not collected yet.",
        },
        {
            "Follow-up code": CODE_UNREACHABLE,
            "Kind": "Needs a person",
            "What it means": (
                "The catalog AP is unreachable / down, and the worklist says do not add it to Visio as a new live AP."
            ),
            "What you should do": (
                "1) Confirm whether the AP is really dead or only missing from the controller. "
                "2) Do not add a new Visio shape for a dead AP. "
                "3) If a shape already exists, decide whether to keep a down mark or remove the shape."
            ),
            "Typical cause": "Down inventory; avoid painting dead APs onto the map.",
        },
        {
            "Follow-up code": CODE_REVIEW,
            "Kind": "Needs a person",
            "What it means": (
                "The AP is already on Visio and in the catalog, often with matching names, but the controller "
                "reports unreachable and there is no neighbor to verify the port."
            ),
            "What you should do": (
                "Open the Visio shape. If the name already matches, leave or remove the shape based on whether "
                "you still want a down mark on the map. Do not expect 04 to invent a port."
            ),
            "Typical cause": "Shape kept for a down AP; no CDP/LLDP neighbor.",
        },
        {
            "Follow-up code": CODE_VISIO_ONLY,
            "Kind": "Needs a person",
            "What it means": (
                "The hostname is on Visio only. It is not in DNAC, NCE, or LLDP under that name "
                "(and it is not a high-potential missing-APn plate)."
            ),
            "What you should do": (
                "1) Confirm the hostname on the drawing. "
                "2) Rename it to the matching catalog AP if you find one. "
                "3) Remove the shape if it is not a real AP."
            ),
            "Typical cause": "Typos, old names, or labels that are not inventory APs.",
        },
        {
            "Follow-up code": CODE_MANUAL_PORT,
            "Kind": "Needs a person",
            "What it means": "The AP is on Visio without an interface port, and the catalog also has no port to copy.",
            "What you should do": (
                "Type the correct interface on the Visio text box after you confirm it on the switch. "
                "Enable CDP/LLDP first if you expect DNAC/LLDP to learn it later."
            ),
            "Typical cause": "Name plate only; no neighbor in any source.",
        },
        {
            "Follow-up code": CODE_PORT_DIFF,
            "Kind": "Needs a person",
            "What it means": (
                "Visio still shows a different interface from the trusted DNAC/LLDP port after the run."
            ),
            "What you should do": (
                "1) Compare Interface port before/after with DNAC port. "
                "2) Correct the Visio port by hand if 04 did not change it "
                "(shared range, refused edit, or vendor gate). "
                "3) Re-run 04 only after the drawing allows a single-port edit."
            ),
            "Typical cause": "Port edit blocked or not applied; drawing still has the old port.",
        },
        {
            "Follow-up code": CODE_WEAK_LINK,
            "Kind": "Needs a person",
            "What it means": (
                "Visio name↔port geometry is weak (nearest / order). "
                "Even if the port text matches DNAC, ownership may be invented."
            ),
            "What you should do": (
                "On the drawing, confirm which port label belongs to this AP. "
                "Fix the link or type the correct port; do not trust auto Finished."
            ),
            "Typical cause": "Multi-AP box leftover or last-resort nearest pairing.",
        },
        {
            "Follow-up code": CODE_REVIEW_AUTO_PORT,
            "Kind": "Needs a person",
            "What it means": (
                "Visio port was auto-updated to match DNAC/LLDP, but the name↔port "
                "link was uncertain (weak geometry or mutual swap)."
            ),
            "What you should do": (
                "Open the page and confirm the AP still points at the correct interface. "
                "Keep the new port if the link is right; undo if the wrong AP was updated."
            ),
            "Typical cause": "Modify-first port write with review tag.",
        },
        {
            "Follow-up code": CODE_REVIEW_AUTO_SOFT,
            "Kind": "Needs a person",
            "What it means": (
                "Soft Path A near-miss was written to Visio because 04 was run "
                "with --soft. Soft pairs are never marked Finished."
            ),
            "What you should do": (
                "Confirm the Visio shape is the right AP for this catalog name/port. "
                "Keep the edit if correct; undo if the soft near-miss was wrong."
            ),
            "Typical cause": "Optional --soft apply of soft Path A recommend.",
        },
        {
            "Follow-up code": CODE_IP_ALIGNED,
            "Kind": "Finished / info",
            "What it means": (
                "Column \"IP vs trusted source\" = Aligned with trusted source. "
                "Visio IP already matches the trusted DNAC/NCE/LLDP address."
            ),
            "What you should do": "Nothing for IP.",
            "Typical cause": "Drawing and source already agree.",
        },
        {
            "Follow-up code": CODE_IP_UPDATED,
            "Kind": "Finished / info",
            "What it means": (
                "Column \"IP vs trusted source\" = Updated to trusted source. "
                "04 wrote the trusted IP onto Visio."
            ),
            "What you should do": "Optional: open the page and confirm the new IP.",
            "Typical cause": "Visio IP differed; auto-update succeeded.",
        },
        {
            "Follow-up code": CODE_IP_SOURCES_DIFFER,
            "Kind": "Needs a person",
            "What it means": (
                "Two or more of DNAC, NCE, and LLDP are up and they report different IP addresses. "
                "04 may already have written the trusted address onto Visio. "
                "That write does not close the row."
            ),
            "What you should do": (
                "1) Read DNAC IP, NCE IP, and LLDP IP. Only the up sources count. "
                "2) Keep the Visio address if it is the right one. "
                "3) Correct the other source so the catalog agrees."
            ),
            "Typical cause": "NCE and LLDP both up on one MAC, with two different addresses.",
        },
        {
            "Follow-up code": CODE_IP_NO_TRUSTED,
            "Kind": "Needs a person",
            "What it means": (
                "Column \"IP vs trusted source\" = No trusted IP. "
                "DNAC and/or NCE and/or LLDP have the AP but do not give one agreed address "
                "for this vendor pair (example: both DNAC and NCE present with different IPs)."
            ),
            "What you should do": (
                "Compare DNAC IP, NCE IP, LLDP IP. Fix controller data or enable LLDP, "
                "then update Visio by hand if needed."
            ),
            "Typical cause": "Unknown topology or disagreeing source IPs.",
        },
        {
            "Follow-up code": CODE_IP_VISIO_ONLY,
            "Kind": "Needs a person",
            "What it means": "AP IP exists on Visio only — not in DNAC, NCE, or LLDP.",
            "What you should do": "Add the AP to a controller if it should be managed, or leave Visio as documentation.",
            "Typical cause": "Drawing-only AP.",
        },
        {
            "Follow-up code": CODE_IP_MISSING_ON_SHAPE,
            "Kind": "Needs a person",
            "What it means": "Visio has the AP name, but no IP on that AP.",
            "What you should do": "Type the trusted IP on the AP if the drawing should show it.",
            "Typical cause": "Name/port drawn without an IP label.",
        },
        {
            "Follow-up code": CODE_IP_NO_AP_IN_VISIO,
            "Kind": "Needs a person",
            "What it means": (
                "Catalog has the AP, but Visio does not. "
                "Do not read this as \"Visio AP has no IP\" — the AP itself is missing."
            ),
            "What you should do": "Add the AP to Visio if it belongs on the drawing.",
            "Typical cause": "Missing shape / ADD_TO_VISIO style gap.",
        },
        {
            "Follow-up code": CODE_IP_DIFF,
            "Kind": "Needs a person",
            "What it means": (
                "Visio IP differs from the trusted source IP, and this run did not update Visio. "
                "See \"IP vs trusted source\" = Not updated — needs a person."
            ),
            "What you should do": (
                "Compare Visio IP before with Trusted IP. Re-run 04 or type the trusted IP on the shape."
            ),
            "Typical cause": "Edit not queued, blocked, or skipped.",
        },
        {
            "Follow-up code": CODE_FAIL_IP,
            "Kind": "Needs a person",
            "What it means": "04 tried to replace the AP IP, but the saved Visio file did not keep it.",
            "What you should do": "Open the shape and set Trusted IP by hand.",
            "Typical cause": "Write/verify failure.",
        },
        {
            "Follow-up code": CODE_FAIL_NAME,
            "Kind": "Needs a person",
            "What it means": "04 tried to change the AP name, but the new text did not stay on the saved Visio file.",
            "What you should do": (
                "Open the page and shape. Apply the Catalog AP name manually (keep the site hinge layout). "
                "Check file locks, Aspose save errors, and the 04 log for verify_failed_after_save."
            ),
            "Typical cause": "Write/verify failure; drawing rolled back or unchanged.",
        },
        {
            "Follow-up code": CODE_FAIL_PORT,
            "Kind": "Needs a person",
            "What it means": "04 tried to change the interface port, but the new port did not stay on the file.",
            "What you should do": (
                "Type the DNAC/LLDP port onto the Visio interface text manually. "
                "Confirm the shape is not a shared multi-AP range."
            ),
            "Typical cause": "Port write/verify failure.",
        },
        {
            "Follow-up code": CODE_FAIL,
            "Kind": "Needs a person",
            "What it means": "The planned Visio edit was refused (cross-vendor gate, empty write guard, or similar).",
            "What you should do": (
                "Read Why / the 04 actions note. Fix the underlying conflict "
                "(wrong vendor assumption, bad recommend, protected shape), then re-run or edit by hand."
            ),
            "Typical cause": "Safety gate blocked the automatic write.",
        },
        {
            "Follow-up code": CODE_NOT_APPLIED,
            "Kind": "Needs a person",
            "What it means": (
                "The alignment said the AP was ready to edit, but 04 did not write it "
                "(not on Modified/Good)."
            ),
            "What you should do": (
                "Check 04_Visio_Update_Actions.xlsx Not modified / All. "
                "Apply the recommend by hand or re-run 04 after fixing the block (file missing, gate, range)."
            ),
            "Typical cause": "Ready in 03, skipped or blocked in 04.",
        },
        {
            "Follow-up code": CODE_MISS_CATALOG,
            "Kind": "Needs a person",
            "What it means": "A catalog AP was missing from the alignment/actions coverage list used to build this report.",
            "What you should do": (
                "Confirm the AP in 01_AP_Source_Catalog.xlsx. Re-run 03 and 05. "
                "Add it to Visio if it is live and truly absent from the drawing."
            ),
            "Typical cause": "Stale alignment workbook or coverage gap.",
        },
        {
            "Follow-up code": CODE_MISS_VISIO,
            "Kind": "Needs a person",
            "What it means": "A Visio AP from the inventory was missing from the alignment/actions coverage list.",
            "What you should do": (
                "Confirm the label on the drawing. Match it to a catalog name or remove it. Re-run 03/05."
            ),
            "Typical cause": "Coverage gap for a Visio-only or oddly keyed name.",
        },
    ]


def _write_followup_guide(ws) -> None:
    """Detailed page: every Detail reason phrase and what a person should do."""
    ws.sheet_properties.tabColor = "C65911"
    ws["A1"] = "Detail reasons guide — what each reason means"
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = s05.HEADER_FILL
    for col in range(1, 6):
        ws.cell(1, col).fill = s05.HEADER_FILL
    ws.merge_cells("A1:E1")
    ws["A2"] = (
        "Match phrases in the Detail reasons column on All APs / Human follow-up. "
        "Status already says Finished or Needs a person — reasons here omit those words. "
        "One AP can list several reasons; do every action that still applies. "
        "For day-to-day work, start with the Next step guide sheet."
    )
    ws["A2"].alignment = WRAP
    ws.merge_cells("A2:E2")
    ws.row_dimensions[2].height = 48

    cols = [
        "Detail reason",
        "Kind",
        "What it means",
        "What you should do",
        "Typical cause",
    ]
    headers = Font(bold=True, color="FFFFFF")
    for col_i, name in enumerate(cols, 1):
        cell = ws.cell(3, col_i, name)
        cell.fill = s05.HEADER_FILL
        cell.font = headers
        cell.alignment = WRAP_MID
    ws.row_dimensions[3].height = 28

    guide_rows = _followup_guide_rows()
    for row_i, row in enumerate(guide_rows, 4):
        display = {
            "Detail reason": _detail_reason_phrase(row.get("Follow-up code") or ""),
            "Kind": row.get("Kind", ""),
            "What it means": row.get("What it means", ""),
            "What you should do": row.get("What you should do", ""),
            "Typical cause": row.get("Typical cause", ""),
        }
        for col_i, name in enumerate(cols, 1):
            cell = ws.cell(row_i, col_i, display.get(name, ""))
            cell.alignment = WRAP
        kind = _s(row.get("Kind"))
        kind_cell = ws.cell(row_i, 2)
        code_cell = ws.cell(row_i, 1)
        if kind == "Finished":
            _paint(kind_cell, "ok")
            _paint(code_cell, "ok")
        else:
            _paint(kind_cell, "needs")
            _paint(code_cell, "needs")
        ws.row_dimensions[row_i].height = 78

    ws.column_dimensions["A"].width = _scale_col_width(48)
    ws.column_dimensions["B"].width = _scale_col_width(16)
    ws.column_dimensions["C"].width = _scale_col_width(56)
    ws.column_dimensions["D"].width = _scale_col_width(72)
    ws.column_dimensions["E"].width = _scale_col_width(48)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:E{3 + len(guide_rows)}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.right.text = "Page &P of &N"
    ws.sheet_view.zoomScale = 110
    ws.print_title_rows = "1:3"


def _next_step_guide_rows() -> list[dict]:
    """Short guide keyed by Next step (what people act on first)."""
    return [
        {
            "Next step": "Add this AP on Visio",
            "Meaning": "Catalog has this AP; Visio has no shape for it.",
            "What you should do": "Draw the AP on the correct page when it should appear on the map.",
        },
        {
            "Next step": reader_clarity.NS_ADD_MIXED_EXPORT,
            "Meaning": (
                "Catalog has this AP and Visio has no shape yet. This run also used "
                "DNAC/NCE and LLDP from different export days — the neighbor port on "
                "this row may come from an older LLDP day."
            ),
            "What you should do": (
                "Add the AP on the correct Visio page (name, IP, port from this row). "
                "Before you treat the port as final, read Controller snapshot date and "
                "confirm the uplink neighbor on site or re-export LLDP for the same day "
                "as DNAC/NCE."
            ),
        },
        {
            "Next step": "AP not up — check controller before adding",
            "Meaning": "Catalog has this AP and Visio has no shape for it, and every controller source reports it down.",
            "What you should do": "Check why it is not up (power, cabling, replacement, decommission). Draw it only after it is up or confirmed real on-site.",
        },
        {
            "Next step": "Sources disagree on uplink — keep Visio, check on-site",
            "Meaning": "DNAC / LLDP / NCE are up but show different switch ports for this AP; Visio was NOT changed.",
            "What you should do": "Keep the original Visio name/port. Find the real uplink in the controllers, fix the wrong source, re-run; edit Visio only after sources agree.",
        },
        {
            "Next step": "Wire MAC differs — check AP on-site",
            "Meaning": "The MAC on the wire matches neither the DNAC nor the NCE record for this name; a different physical AP is on this port. Visio was NOT changed.",
            "What you should do": "Check on-site which AP is on this port (swap, replacement, or rogue), fix the controller record, then re-run. Detail lists the wire MAC and both controller MACs.",
        },
        {
            "Next step": "Same name, different IP — DNAC/LLDP/NCE repeated record",
            "Meaning": "Same hostname, two records in one source; IP differs (MAC may match). One is often Decom/unreachable — see Controller tags.",
            "What you should do": "Keep Visio on the live twin. Delete the stale DNAC/NCE row when Potential delete in shows Yes.",
        },
        {
            "Next step": "Same name, different MAC — DNAC/LLDP/NCE repeated record",
            "Meaning": "Same hostname, two records; MAC differs. Typical after hardware swap. Controller tags often show decom on the stale line.",
            "What you should do": "Keep Visio on the live / LLDP-backed twin. Retire the duplicate controller record.",
        },
        {
            "Next step": "Same name, different MAC — keep Visio on this row; retire duplicate in controller",
            "Meaning": "Visio owner row for a same-hostname DNAC duplicate. The sibling row is stale / Potential delete.",
            "What you should do": "Fix the drawing if needed; retire the unreachable duplicate in DNAC/NCE — no second shape.",
        },
        {
            "Next step": "Same name, different IP — keep Visio on this row; retire duplicate in controller",
            "Meaning": "Same as above when only IP differs between twins.",
            "What you should do": "Keep this row as the map; clean up the sibling controller record.",
        },
        {
            "Next step": NS_SHARED_IP_LIVE,
            "Meaning": "Two catalog names share one IP — this row is the likely live AP.",
            "What you should do": "Keep Visio on this name; retire the sibling catalog row on Shared IP with.",
        },
        {
            "Next step": NS_SHARED_IP_OBSOLETE,
            "Meaning": "Two catalog names share one IP — this row is likely the old/replaced inventory line.",
            "What you should do": "Confirm the live AP, then delete or decom this record (Potential delete in).",
        },
        {
            "Next step": "Same name, different IP and MAC — DNAC/LLDP/NCE repeated record",
            "Meaning": "Same hostname with both IP and MAC different between repeated inventory rows.",
            "What you should do": "Keep Visio on the live twin; delete or fix the stale record in the controller noted in Potential delete in.",
        },
        {
            "Next step": "Same name, different IP — review both records",
            "Meaning": "Two catalog rows, same hostname, IP differs (Cisco leftover vs Huawei live). Visio is on the live twin.",
            "What you should do": "Do not add a second shape. Retire the stale controller row when Potential delete in shows Yes.",
        },
        {
            "Next step": "Same name, different MAC — review both records",
            "Meaning": "Same hostname, MAC differs between DNAC/NCE/LLDP catalog identities.",
            "What you should do": "Trust the row with Visio + LLDP. Fix or delete the sibling MAC.",
        },
        {
            "Next step": "Same name, different IP and MAC — review both records",
            "Meaning": "Same hostname; both IP and MAC differ (common Cisco→Huawei cutover).",
            "What you should do": "Keep Visio on the live twin; clean up the stale record in DNAC or NCE.",
        },
        {
            "Next step": "Same name, different IP — review which source to trust",
            "Meaning": "Not on Visio yet; same hostname but IP differs across sources.",
            "What you should do": "Pick the trusted source before drawing the AP.",
        },
        {
            "Next step": "Same name, different MAC — review which source to trust",
            "Meaning": "Not on Visio; MAC differs (e.g. DNAC vs LLDP).",
            "What you should do": "Resolve MAC trust before adding a Visio shape.",
        },
        {
            "Next step": "Same name, different IP and MAC — review which source to trust",
            "Meaning": "Not on Visio; both IP and MAC disagree between catalog rows.",
            "What you should do": "Decide live identity first — do not add to Visio from one source alone.",
        },
        {
            "Next step": "AP status contradicts between controllers",
            "Meaning": "At least one source reports the AP up and another down on this row. Visio may already match the live up side; controllers must still be reconciled.",
            "What you should do": "Read Controller status conflict. Keep trusted Visio values from the up side. Retire or fix the down record before closing the row.",
        },
        {
            "Next step": NS_MIXED_EXPORT,
            "Meaning": (
                "This run used DNAC/NCE and LLDP exports from different calendar days "
                "(see Controller snapshot date). The AP may already look aligned; "
                "LLDP neighbor text may be older than DNAC/NCE."
            ),
            "What you should do": (
                "Read Controller snapshot date. Confirm the uplink neighbor on site or "
                "re-export LLDP for the same day as DNAC/NCE, then re-run. This is a "
                "confidence check — not proof that Visio is wrong. Close the row after "
                "neighbors look correct."
            ),
        },
        {
            "Next step": NS_PRIOR_CONTRADICTION,
            "Meaning": "This row contradicts the prior day's 05 snapshot (status, IP, port, or needs flipped).",
            "What you should do": (
                "Read Diff vs previous detail and Source snapshot. Confirm which run "
                "is correct before closing the AP on Visio or deleting in a controller."
            ),
        },
        {
            "Next step": NS_PRIOR_SUBSTANTIVE,
            "Meaning": (
                "IP/port/status/needs changed substantively vs the prior day's snapshot "
                "(not a cosmetic tweak)."
            ),
            "What you should do": (
                "Read Diff vs previous detail. Confirm Visio and controllers still match "
                "before marking the AP closed."
            ),
        },
        {
            "Next step": "Check CDP/LLDP neighbor",
            "Meaning": "No trusted neighbor port from DNAC/LLDP to copy onto Visio.",
            "What you should do": "Enable CDP/LLDP, wait for neighbor learning, then type the port on Visio.",
        },
        {
            "Next step": "Review auto-updated",
            "Meaning": "Visio was auto-edited (port and/or soft pair) but the link is not 100% firm.",
            "What you should do": "Open the page and confirm the name↔port (or soft rename) is correct.",
        },
        {
            "Next step": "Soft rules pairing",
            "Meaning": "Soft Path A suggested a rename; it was not written (run without --soft).",
            "What you should do": "Confirm the near-miss pair, then rename by hand or re-run 04 with --soft.",
        },
        {
            "Next step": "DNAC/LLDP/NCE contradiction",
            "Meaning": "Trusted IP cannot be chosen cleanly from the three sources.",
            "What you should do": "Compare DNAC / NCE / LLDP IP columns and pick the correct address.",
        },
        {
            "Next step": "DNAC/NCE/LLDP IP differ",
            "Meaning": "Two or more sources are up and their IP addresses differ. Visio may already show the trusted one.",
            "What you should do": "Confirm which up source is right. Keep that Visio address and correct the other source.",
        },
        {
            "Next step": "DNAC NCE status differ",
            "Meaning": "Legacy label — same as AP status contradicts between controllers when DNAC and NCE are the only disagreeing sources.",
            "What you should do": "Use the AP status contradicts row instead. Confirmed by MAC in Detail reasons means retire the stale controller without re-opening Visio.",
        },
        {
            "Next step": "Unreachable AP, check again if Visio marked unreachable",
            "Meaning": "Controller reports the AP down / unreachable.",
            "What you should do": "Recheck live status; do not treat the Visio drawing as the source of truth for reachability.",
        },
        {
            "Next step": "Visio-only AP",
            "Meaning": "Hostname is on Visio but not in DNAC/NCE/LLDP under that name.",
            "What you should do": "Rename to the catalog name, or remove the shape if it is not a real AP.",
        },
        {
            "Next step": "Visio AP no number",
            "Meaning": "Hostname looks like a site path but has no APn token.",
            "What you should do": "Add the correct AP number on the Visio name.",
        },
        {
            "Next step": "Cisco→Huawei migration, numbering issue",
            "Meaning": "Same place / AP number change, often Cisco down and Huawei up.",
            "What you should do": "Confirm migration; delete or ignore the old Cisco entry when appropriate.",
        },
        {
            "Next step": "1 text box more than 1 AP",
            "Meaning": "One Visio text box holds a port range or several AP names.",
            "What you should do": "Split into one port (and one name) per AP shape.",
        },
        {
            "Next step": "Verify Visio name↔port link",
            "Meaning": "Name↔port geometry is weak (nearest/order); ownership may be wrong.",
            "What you should do": "On the drawing, confirm which interface belongs to this AP.",
        },
        {
            "Next step": "Fix Visio port to match DNAC",
            "Meaning": "Visio port still differs from the trusted neighbor port.",
            "What you should do": "Type the neighbor port onto the Visio interface.",
        },
        {
            "Next step": "None — already matched",
            "Meaning": "Visio already matched the catalog; nothing written.",
            "What you should do": "No action.",
        },
        {
            "Next step": "None — Visio updated",
            "Meaning": "Visio text was written and no open follow-up remains.",
            "What you should do": "Optional spot-check on Modified.",
        },
    ]


def _write_next_step_guide(ws) -> None:
    """Primary action guide — keyed by Next step."""
    ws.sheet_properties.tabColor = "2F5496"
    ws["A1"] = "Next step guide — start here"
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = s05.HEADER_FILL
    for col in range(1, 4):
        ws.cell(1, col).fill = s05.HEADER_FILL
    ws.merge_cells("A1:C1")
    ws["A2"] = (
        "Read Next step on Human follow-up first. "
        "Use this sheet to know what that short label means. "
        "Open Detail reasons guide only when you need the longer reason list."
    )
    ws["A2"].alignment = WRAP
    ws.merge_cells("A2:C2")
    ws.row_dimensions[2].height = 40

    cols = ["Next step", "Meaning", "What you should do"]
    headers = Font(bold=True, color="FFFFFF")
    for col_i, name in enumerate(cols, 1):
        cell = ws.cell(3, col_i, name)
        cell.fill = s05.HEADER_FILL
        cell.font = headers
        cell.alignment = WRAP_MID

    rows = _next_step_guide_rows()
    for row_i, row in enumerate(rows, 4):
        for col_i, name in enumerate(cols, 1):
            cell = ws.cell(row_i, col_i, row.get(name, ""))
            cell.alignment = WRAP
        ws.row_dimensions[row_i].height = 48

    ws.column_dimensions["A"].width = _scale_col_width(52)
    ws.column_dimensions["B"].width = _scale_col_width(56)
    ws.column_dimensions["C"].width = _scale_col_width(64)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:C{3 + len(rows)}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_view.zoomScale = 110
    ws.print_title_rows = "1:3"


def _write_how_to_read(ws) -> None:
    """Explain the whole pipeline and how to use this workbook with people."""
    ws.sheet_properties.tabColor = "1F4E79"
    sections = [
        ("title", "How to read this result — whole-pipeline logic"),
        (
            "body",
            "This workbook is the human-facing record of one DNAC / NCE / LLDP vs Visio run. "
            "It shows what already matched, what 04 wrote on the drawing, and what a person must still do. "
            "Start with Next step on Human follow-up. Use Next step guide for short meanings; "
            "Detail reasons guide for the longer reason list.",
        ),
        ("head", "The logic in one paragraph"),
        (
            "body",
            "Build one AP catalog from the three controllers. Read every AP name and interface from Visio. "
            "Pair the same AP when the hostname matches. Automatically rewrite only safe name and port differences "
            "onto a CDN copy of the drawings. Then publish this report: "
            "Good (already matched) and finished Visio updates need no field work; "
            "Needs a person rows are the work list. Informational IP tags (aligned / updated) alone do not force follow-up. "
            "The script never invents a new Visio shape and never deletes "
            "a DNAC/NCE record by itself — those actions stay with people (see delete-old-Cisco and add-to-Visio codes).",
        ),
        ("head", "How to produce this file"),
        (
            "body",
            "Put Visio drawings in drawings\\. Put the latest DNAC csv in data\\DNAC\\, NCE in data\\NCE\\, LLDP in data\\LLDP\\.",
        ),
        (
            "body",
            "From the Fast folder:  python run_full_pipeline.py --skip-05",
        ),
        (
            "body",
            "Also apply soft Path A near-miss edits (tagged Review auto-updated):  "
            "python run_full_pipeline.py --skip-05 --soft",
        ),
        (
            "body",
            "That runs 01 → 02a → 02b → 03 → 04 → 05 (skips 05_spacing). "
            "02a writes Results\\02a_Visio_Inventory.xlsx from drawings\\ and later steps do not overwrite it. "
            "05 reads the edited work\\CDN\\Vn and also writes Results\\02a_Visio_Inventory_from_Vn.xlsx.",
        ),
        (
            "body",
            "Rebuild only this report:  python scripts\\05_visio_followup_report.py --skip-extract",
        ),
        (
            "body",
            "Outputs: Results\\05_Visio_Followup_Report.xlsx (this file) and "
            "Results\\05_Visio_Followup_Problems.json (open APs only, for people or scripts).",
        ),
        ("head", "What each step does (tell this to others)"),
        (
            "body",
            "01 — Merge DNAC, NCE, and LLDP into 01_AP_Source_Catalog.xlsx. Join by name, MAC, or IP+MAC (never IP alone). "
            "Reachability is status-first when DNAC and NCE disagree. Uplink port: up side first; NCE has no switch port, "
            "so an up NCE uses LLDP. When both controllers keep the same name, the wire MAC (LLDP chassis) proves which "
            "record is live (mac_verdict = NCE or DNAC) and the other record's IP/CDP are excluded; a wire MAC that "
            "matches neither controller blocks all trust (MISMATCH). Catalog keeps per-source IP/MAC and mac_verdict when rebuilt.",
        ),
        (
            "body",
            "02a — Extract shapes from drawings\\ into 02a_Visio_Inventory.xlsx (Links = confirmed AP↔port). "
            "Potential APs = path looks like an AP but hostname has no APn. High → Potential APs / Potential Links. "
            "Low → Potential APs (low) only; low does not enter this 05 report. 02b classifies Visio vendor.",
        ),
        (
            "body",
            "03 — Compare catalog to 02a_Visio_Inventory.xlsx (not the from_Vn file). Pair, soft-hint, and bucket: "
            "aligned, auto-edit ready, add to Visio, unreachable, Visio-only, review, and so on.",
        ),
        (
            "body",
            "04 — Apply safe AP name, interface, and AP IP edits into work\\CDN\\Vn. Keeps original text size/style markers. "
            "An AP IP is replaced only when the shape has one address that belongs to that AP and it differs from the trusted address. "
            "A missing IP is not added. A shared label is not edited. "
            "Bare APx stays on one line; description names hinge after the closet path. "
            "Does not rewrite shared port ranges. Same-place rename (flag) can point the down Visio shape at the up hostname. "
            "Does not add shapes. Writes 04_Visio_Update_Actions.xlsx and the edit log.",
        ),
        (
            "body",
            "05 — This report. Does not edit Visio. Joins catalog + Visio + 03 + 04. "
            "Path hostnames with no APn stay Needs a person (no AP number), even when Visio equals the catalog.",
        ),
        ("head", "Sheets in this file"),
        ("body", "How to read — this page. The whole-pipeline story for briefing people."),
        (
            "body",
            "Next step guide — short meanings for each Next step. Start here for the work list.",
        ),
        (
            "body",
            "Detail reasons guide — longer reason phrases (without Finished/Needs/IP prefixes) "
            "and detailed field actions.",
        ),
        (
            "body",
            "Summary — counts with color, plus a Next step count table for Human follow-up.",
        ),
        (
            "body",
            "All APs — every catalog and Visio AP once. Status is Finished (matched / updated) or Needs a person. "
            "Detail reasons lists the short reasons for that row.",
        ),
        (
            "body",
            "Human follow-up — the work list only. Read Next step, then What to do. "
            "Rows are grouped by Next step (work top to bottom, one kind of task at a time). "
            "Next step cell color: gold = check/fix on the Visio drawing, blue = add an AP to Visio, "
            "orange = check a source / controller. Slim columns; full IP detail stays on All APs.",
        ),
        (
            "body",
            "Potential wrong pairing — APs whose Visio name↔port↔IP link may be wrong even when every "
            "value matches DNAC/LLDP/NCE. Check type: Detection = the link on the drawing may point at "
            "the wrong shape; Classification = the Status / Next step bucket may be wrong because of it. "
            "Check every row here on the real Visio page if you need a 100% correct drawing.",
        ),
        (
            "body",
            "Modified — Visio writes with before/after. Unreachable APs are filtered out of this sheet "
            "(they remain on All APs / Human follow-up). "
            "Read this first = Not finished → also on Human follow-up.",
        ),
        (
            "body",
            "Good — already matched and reachable (name/port/IP needed no write). "
            "Unreachable APs are filtered out of Good and Modified.",
        ),
        ("body", "Coverage — Missing must be 0."),
        ("body", "Port spacing / Incomplete labels — flags only; they do not remove APs from All APs."),
        ("head", "How the counts fit together"),
        ("body", "All APs = already matched + Visio text updated + needs a person (includes unreachable)."),
        ("body", "Human follow-up = needs a person only (includes unreachable)."),
        (
            "body",
            "Potential wrong pairing = the subset of All APs with a weak or ambiguous "
            "name↔port↔IP link (weak geometry, possible swap, or soft-rule pairing). "
            "It overlaps Human follow-up and can also contain Finished rows.",
        ),
        (
            "body",
            "Accuracy rule: a weak Visio name↔port link (nearest / order) closes as "
            "Finished only when BOTH the Visio port matches DNAC/LLDP/NCE AND the Visio "
            "IP matches the trusted IP. Port-only agreement now goes to Human follow-up "
            "as Verify Visio name↔port link.",
        ),
        (
            "body",
            "Good sheet = already matched and reachable. "
            "Modified sheet = Visio writes for reachable APs only. "
            "Unreachable rows are kept on All APs / Human follow-up, not on Good or Modified.",
        ),
        ("head", "Special rules you should explain"),
        (
            "body",
            "Controller status — when the AP is in two or more of DNAC / NCE / LLDP, every source's raw word is listed "
            "(e.g. Unreachable (DNAC), Offline (NCE)), whether they agree or not. Status from names those sources. "
            "Controller status conflict — same mismatch in one filterable cell; when filled, Status is Needs a person "
            "and Next step is AP status contradicts between controllers (Visio may already match the up side).",
        ),
        (
            "body",
            "Automation outcome — what the pipeline did on Visio: No change needed, Auto-updated Visio, Blocked — person "
            "required, Cannot add on Visio automatically, or Person required. Why automation stopped explains edits "
            "refused, uplink/MAC blocks, twins, weak geometry, or that the script cannot place a new shape or delete "
            "in DNAC/NCE/LLDP. Deletes are always person actions in the controller.",
        ),
        (
            "body",
            "Where this AP is — uses this catalog row's sources_present / in_DNAC / in_NCE / in_LLDP only "
            "(not the paired sibling's sources). Visio is added when a shape exists.",
        ),
        (
            "body",
            "Potential delete in — blank unless this row is a stale/decom duplicate candidate; then "
            "Yes (DNAC) or Yes (NCE) names the controller to retire. Identity-split live twins stay blank.",
        ),
        (
            "body",
            "Shared IP with — when two or more catalog AP names share one IP on this report, every row "
            "lists the other name(s). Status stays Needs a person until the unreachable duplicate is "
            "retired or the IP conflict is resolved — even if Visio was already updated on the live row.",
        ),
        (
            "body",
            "Same name elsewhere — when the same catalog hostname appears on two or more IPs (e.g. "
            "stale DNAC on one IP and NCE+LLDP+Visio on another), every row lists the other identity. "
            "Obsolete on a duplicate-IP pair does not mean the AP is dead everywhere — check this column.",
        ),
        (
            "body",
            "Paired record — All APs row — after Twin conflict, lists the other duplicate or twin "
            "catalog row on this file's All APs sheet (other AP name, or same name with MAC / IP / "
            "Where). Row numbers are for this workbook only — go to that line on All APs (row 1 = header).",
        ),
        (
            "body",
            "IP / MAC — agree → one value. DNAC vs NCE disagree and one side up → up value only. "
            "Otherwise both with sources. LLDP is extra only when it differs or is the only source. "
            "Wire MAC arbitration: when both controllers have a MAC and the LLDP chassis matches exactly one, "
            "that controller owns the live AP (Detail reasons shows Confirmed by MAC) and the other IP cannot "
            "create an IP-differ flag. When the wire MAC matches neither, Next step is Wire MAC differs — check AP on-site "
            "and Visio is left untouched.",
        ),
        (
            "body",
            "Neighbor port — filled only when the catalog trusted the uplink. "
            "DNAC/LLDP neighbor from: is DNAC, LLDP, or NCE(LLDP). "
            "NCE has no switch port of its own, so a trusted NCE interface is marked NCE(LLDP). "
            "An LLDP port string that was not trusted is left blank, and the follow-up can still say there is no neighbor. "
            "AP vendor and Switch vendor sit between Catalog AP name and IP. "
            "Switch vendor is filled only when the switch hostname already contains a known model token.",
        ),
        (
            "body",
            "Port range (GE1/0/44-46) — person splits; 04 does not rewrite the shared range.",
        ),
        (
            "body",
            "Same place / same IP — delete old Cisco only when closet, room, and port slot match. "
            "Otherwise a same-IP up/down pair is tagged possible replacement, same IP. Check before delete.",
        ),
        (
            "body",
            "High potential (no APn on Visio) — on this report. Low potential — not on this report.",
        ),
        (
            "body",
            "JSON — Human follow-up + spacing + incomplete only. Finished APs are omitted. Each item includes IP and MAC.",
        ),
    ]
    for i, (kind, text) in enumerate(sections, 1):
        label = {"title": "", "head": text, "body": ""}.get(kind, "")
        if kind in {"head", "title"}:
            ws.cell(i, 1, text)
            ws.cell(i, 2, "")
        else:
            ws.cell(i, 1, "")
            ws.cell(i, 2, text)
        left = ws.cell(i, 1)
        right = ws.cell(i, 2)
        left.alignment = WRAP
        right.alignment = WRAP
        if kind == "title":
            left.font = Font(bold=True, size=16, color="FFFFFF")
            left.fill = s05.HEADER_FILL
            right.fill = s05.HEADER_FILL
            ws.row_dimensions[i].height = 28
        elif kind == "head":
            left.font = Font(bold=True, size=12, color="1F4E79")
            ws.row_dimensions[i].height = 22
        else:
            ws.row_dimensions[i].height = 36
    ws.column_dimensions["A"].width = _scale_col_width(36)
    ws.column_dimensions["B"].width = _scale_col_width(128)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = True
    ws.oddFooter.right.text = "Page &P of &N"
    ws.sheet_view.zoomScale = 110
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    ws.page_setup.fitToHeight = 0


def _summary_line(ws, row_i: int, label: str, count, fills: tuple[str, str], note: str) -> None:
    left = ws.cell(row_i, 1, label)
    mid = ws.cell(row_i, 2, count)
    right = ws.cell(row_i, 3, note)
    left.alignment = WRAP
    mid.alignment = Alignment(vertical="center", horizontal="center")
    right.alignment = WRAP
    if fills[0]:
        _paint_fill(left, fills[0])
    if fills[1]:
        _paint_fill(mid, fills[1])
    ws.row_dimensions[row_i].height = 32


def _write_summary(ws, *, meta: dict, report: dict, spacing, incomplete, ok: bool) -> None:
    all_aps = report["all_aps"]
    followups = report["followups"]
    modified = report["modified"]
    good = report["good"]
    n_match = sum(1 for r in all_aps if r.get("Status") == CODE_FINISHED_MATCH)
    n_updated = sum(1 for r in all_aps if r.get("Status") == CODE_FINISHED_UPDATED)
    n_needs = sum(1 for r in all_aps if r.get("_needs"))
    modified_names = set()
    for row in modified:
        modified_names |= _names_of(row, ("Catalog AP name", "Visio name before", "Visio name after"))
    on_mod = [r for r in followups if _on_modified(r, modified_names)]
    next_counts = Counter(_s(r.get("Next step")) or "?" for r in followups)
    n_mod_open = len(on_mod)
    n_good_unreachable = sum(
        1
        for r in all_aps
        if not r.get("_needs")
        and r.get("Status") == CODE_FINISHED_MATCH
        and _row_is_unreachable(r)
    )
    n_updated_reachable = sum(
        1
        for r in all_aps
        if r.get("Status") == CODE_FINISHED_UPDATED and not _row_is_unreachable(r)
    )
    # Modified/Good sheets must never list unreachable APs.
    mod_ok = all(not _row_is_unreachable(r) for r in modified)
    good_ok = all(not _row_is_unreachable(r) for r in good) and len(good) == (
        n_match - n_good_unreachable
    )
    status_ok = (n_match + n_updated + n_needs) == len(all_aps)
    hf_ok = len(followups) == n_needs and sum(next_counts.values()) == len(followups)

    ws.sheet_properties.tabColor = "548235" if ok else "C00000"
    ws["A1"] = "05 AP coverage"
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = s05.HEADER_FILL
    ws["B1"].fill = s05.HEADER_FILL
    ws["C1"].fill = s05.HEADER_FILL
    ws.merge_cells("A1:C1")
    ws["A2"] = (
        f"CDN {meta.get('cdn_version')}  ·  {meta.get('stamp')}  ·  "
        + ("Coverage is complete." if ok else "Coverage is not complete.")
    )
    ws["A2"].fill = FILL_GREEN if ok else FILL_RED
    ws.merge_cells("A2:C2")
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 22

    ws["A4"] = "Color key — the same color is the same group of APs"
    ws["A4"].font = Font(bold=True, size=12)
    legend = [
        (
            "blue",
            "Blue",
            "Already matched. Good sheet = this set minus unreachable APs.",
        ),
        (
            "gold",
            "Gold",
            "A Visio write. Modified sheet = reachable writes only (unreachable filtered out).",
        ),
        ("purple", "Purple", "Needs a person. Human follow-up is this same set."),
        ("orange", "Orange", "The Visio edit did not stay on the file. These APs are also purple."),
        ("green", "Green", "The addition check passed."),
        ("flag", "Tan", "A flag only (spacing or an incomplete label). Not an extra AP."),
    ]
    for i, (kind, name, meaning) in enumerate(legend, 5):
        swatch = ws.cell(i, 1, name)
        _paint_fill(swatch, kind)
        swatch.alignment = Alignment(vertical="center")
        ws.cell(i, 2, meaning)
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
        ws.row_dimensions[i].height = 20
    ws.row_dimensions[11].height = 18
    note = ws.cell(
        11,
        1,
        "A row with a gold name and a purple count was written on Visio and still needs a person. Do not close it from the name change.",
    )
    note.alignment = WRAP
    ws.merge_cells("A11:C11")
    ws.row_dimensions[11].height = 32

    header_row = 13
    for col, text in ((1, "Item"), (2, "Count"), (3, "What the color is saying")):
        cell = ws.cell(header_row, col, text)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = s05.HEADER_FILL
    ws.row_dimensions[header_row].height = 22
    ws.freeze_panes = "A14"
    ws.print_title_rows = "13:13"

    rows: list[tuple[str, object, tuple[str, str], str]] = [
        ("All APs", len(all_aps), ("", ""), "Every AP once. The next three rows add up to this."),
        (
            "Finished — Visio already matched",
            n_match,
            ("blue", "blue"),
            f"On All APs. Good sheet shows {len(good)} (unreachable filtered out).",
        ),
        (
            "Finished — Visio text updated",
            n_updated,
            ("gold", "gold"),
            "On All APs. Modified sheet shows reachable writes only.",
        ),
        (
            "Needs a person",
            n_needs,
            ("purple", "purple"),
            "Same APs as Human follow-up.",
        ),
        (
            "Good sheet rows",
            len(good),
            ("blue", "blue") if good_ok else ("red", "red"),
            "Already matched and reachable."
            if good_ok
            else "Good sheet count does not match reachable matched APs.",
        ),
        (
            "Modified sheet rows",
            len(modified),
            ("gold", "gold") if mod_ok else ("red", "red"),
            "Reachable Visio writes (finished + still open)."
            if mod_ok
            else "Modified sheet count does not match reachable writes.",
        ),
        (
            "Check: already matched + text updated + needs a person",
            n_match + n_updated + n_needs,
            ("green", "green") if status_ok else ("red", "red"),
            "Equals All APs." if status_ok else "Does not equal All APs.",
        ),
        ("Catalog APs (DNAC, NCE, LLDP)", report["catalog_count"], ("", ""), "Source catalog. Not a status."),
        ("Visio drawing APs", report["visio_count"], ("", ""), "AP names read from the drawings."),
        ("Alignment rows", report["alignment_count"], ("", ""), "One row per AP from the compare step."),
    ]
    fc = report.get("fixup_counts") or {}
    if fc.get("flagged_03"):
        rows.extend(
            [
                (
                    "03 visio_fix_ready (step 04 candidates)",
                    fc.get("flagged_03", 0),
                    ("", ""),
                    "From 03 All APs — see sheet 03 vs 04 fix.",
                ),
                (
                    "Fix resolved on CDN Visio",
                    fc.get("all_resolved", 0),
                    ("green", "green"),
                    "All flagged problem types match post-04 Visio or 04 log.",
                ),
                (
                    "Fix still open",
                    fc.get("still_open", 0),
                    ("purple", "purple"),
                    "04 did not keep the edit or Visio still differs.",
                ),
                (
                    "Fix not attempted",
                    fc.get("not_attempted", 0),
                    ("orange", "orange"),
                    "03 flagged but 04 did not apply (no CLI category or blocked).",
                ),
                (
                    "Fix partial",
                    fc.get("partial", 0),
                    ("gold", "gold"),
                    "Some types fixed, others still open.",
                ),
            ]
        )
    rows.extend(
        [
            (
                "Report run at",
                _s(meta.get("report_run_at") or meta.get("stamp")),
                ("", ""),
                "Same value on every All APs row.",
            ),
            (
                "Compared to prior snapshot",
                _s(meta.get("status_baseline_compared")),
                ("", ""),
                "Baseline = previous calendar day’s latest status_snapshots JSON.",
            ),
            (
                "Stale source warning",
                _s(meta.get("stale_source_warning")) or "—",
                ("orange", "orange") if meta.get("stale_source_warning") else ("green", "green"),
                "Mixed-age DNAC/NCE/LLDP exports (see source_manifest.json).",
            ),
            (
                "Human follow-up",
                len(followups),
                ("purple", "purple"),
                "Same purple as Needs a person.",
            ),
            (
                "Potential wrong pairing",
                len(report.get("potential_wrong") or []),
                ("orange", "orange"),
                "Subset to check by hand for a 100% correct Visio — the name↔port↔IP "
                "link may be wrong even when values match DNAC/LLDP/NCE. Overlaps "
                "Human follow-up and can include Finished rows.",
            ),
            (
                "Check: Modified has no unreachable APs",
                len(modified),
                ("green", "green") if mod_ok else ("red", "red"),
                "OK — unreachable filtered out."
                if mod_ok
                else "FAIL — unreachable AP still on Modified.",
            ),
            (
                "Reachable finished updates (All APs)",
                n_updated_reachable,
                ("gold", "gold"),
                f"Open writes also on Modified: {n_mod_open}.",
            ),
        ]
    )
    diff_counts = meta.get("report_diff_counts") or {}
    if diff_counts:
        rows.append(
            (
                "Diff vs previous (All APs rows)",
                sum(diff_counts.values()),
                ("", ""),
                "Counts by class on Diff vs previous column.",
            )
        )
        for label in ("No change", "Changed", "New row", "Contradiction", "Substantive", "Informational"):
            if label in diff_counts:
                rows.append(
                    (f"  · {label}", diff_counts[label], ("", ""), "")
                )

    verdict_counts = meta.get("work_verdict_counts") or {}
    if verdict_counts:
        rows.append(
            (
                "Work verdict summary",
                sum(verdict_counts.values()),
                ("", ""),
                "Filter All APs or Human follow-up by Work verdict.",
            )
        )
        for label in sorted(verdict_counts.keys()):
            rows.append((f"  · {label}", verdict_counts[label], ("", ""), ""))

    sm = meta.get("source_manifest") or {}
    if sm:
        for src in ("DNAC", "NCE", "LLDP"):
            block = sm.get(src) or {}
            if not block:
                continue
            d = source_manifest.effective_export_date_block(block)
            folder = _s(block.get("by_date_folder"))
            fname = Path(_s(block.get("path"))).name if block.get("path") else ""
            stamp = d or folder or "?"
            extra = _s(block.get("exported_at")) if src == "LLDP" else ""
            note = f"{src} {stamp}"
            if fname:
                note += f" · {fname}"
            if folder and d and folder != d:
                note += f" · folder {folder}"
            if extra:
                note += f" · JSON {extra}"
            rows.append((f"{src} source stamp", stamp, ("", ""), note))

    missing_n = len(report["missing"])
    rows.extend(
        [
            (
                "Missing APs (must be 0)",
                missing_n,
                ("green", "green") if missing_n == 0 else ("red", "red"),
                "Every catalog AP and every Visio AP is on All APs." if missing_n == 0 else "Some APs are absent from All APs.",
            ),
            (
                "APs added because they were absent from the match list",
                len(report["added"]),
                ("green", "green") if not report["added"] else ("red", "red"),
                "Should be 0 when the match list is complete.",
            ),
            (
                "Port spacing flags",
                len(spacing),
                ("flag", "flag"),
                "Flag only. The AP is already on All APs.",
            ),
            (
                "Incomplete-label flags",
                len(incomplete),
                ("flag", "flag"),
                "Flag only. The AP is already on All APs.",
            ),
        ]
    )

    row_i = header_row + 1
    for label, count, fills, note in rows:
        _summary_line(ws, row_i, label, count, fills, note)
        row_i += 1

    row_i += 1
    ws.cell(row_i, 1, "Human follow-up by Next step").font = Font(bold=True, size=12)
    ws.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=3)
    row_i += 1
    for col, text in ((1, "Next step"), (2, "Count"), (3, "Note")):
        cell = ws.cell(row_i, col, text)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = s05.HEADER_FILL
    row_i += 1
    code_total = 0
    for step, count in next_counts.most_common():
        code_total += count
        on_modified_n = sum(
            1
            for r in on_mod
            if _s(r.get("Next step")) == step
        )
        if on_modified_n and on_modified_n == count:
            fills = ("gold", "purple")
            where = "All of these are also on the Modified sheet."
        elif on_modified_n:
            fills = ("purple", "purple")
            where = (
                f"{on_modified_n} of {count} are also on Modified. "
                "The rest were not written on Visio."
            )
        else:
            fills = ("purple", "purple")
            where = "On Human follow-up only. Visio was not changed for these APs."
        _summary_line(ws, row_i, step, count, fills, where)
        row_i += 1
    codes_ok = code_total == len(followups) and hf_ok
    _summary_line(
        ws,
        row_i,
        "Check: Next step counts add up to Needs a person",
        code_total,
        ("green", "green") if codes_ok else ("red", "red"),
        "Equals Human follow-up." if codes_ok else "Does not equal Human follow-up.",
    )

    ws.column_dimensions["A"].width = _scale_col_width(78)
    ws.column_dimensions["B"].width = _scale_col_width(14)
    ws.column_dimensions["C"].width = _scale_col_width(78)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.right.text = "Page &P of &N"
    ws.page_setup.horizontalCentered = True
    ws.sheet_view.zoomScale = 110


def _json_obj(row: dict, cols: list[str]) -> dict:
    return {col: _s(row.get(col)) for col in cols}


def _identity_by_name(report: dict) -> dict[str, tuple[str, str]]:
    found: dict[str, tuple[str, str]] = {}
    for row in report.get("all_aps") or []:
        pair = (_s(row.get("IP")), _s(row.get("MAC")))
        if not pair[0] and not pair[1]:
            continue
        for key in ("Catalog AP name", "Visio name before", "Visio name after"):
            name = _s(row.get(key)).casefold()
            if name:
                found.setdefault(name, pair)
    return found


def _attach_identity(item: dict, found: dict[str, tuple[str, str]]) -> None:
    if _s(item.get("IP")) or _s(item.get("MAC")):
        return
    for key in ("Catalog AP name", "visio_ap_name", "dnac_ap_name"):
        pair = found.get(_s(item.get(key)).casefold())
        if pair:
            item["IP"], item["MAC"] = pair
            return


def write_problems_json(path: Path, *, meta: dict, excel_path: Path, report: dict, spacing, incomplete) -> Path:
    """APs a person or a later script still has to handle. Finished APs are omitted."""
    followups = report["followups"]
    modified = report["modified"]
    found = _identity_by_name(report)
    modified_names = set()
    for row in modified:
        modified_names |= _names_of(row, ("Catalog AP name", "Visio name before", "Visio name after"))

    human = []
    for row in followups:
        item = _json_obj(row, HF_COLS)
        _attach_identity(item, found)
        item["problem_kind"] = "human_follow_up"
        item["also_on_modified_sheet"] = _on_modified(row, modified_names)
        item["still_needs_a_person"] = True
        human.append(item)

    spacing_rows = []
    for row in spacing:
        item = _json_obj(row, list(s05.SPACING_COLS))
        _attach_identity(item, found)
        item["problem_kind"] = "port_spacing"
        item["still_needs_a_person"] = True
        spacing_rows.append(item)

    incomplete_rows = []
    for row in incomplete:
        item = _json_obj(row, list(s05.INCOMPLETE_COLS))
        _attach_identity(item, found)
        item["problem_kind"] = "incomplete_label"
        item["still_needs_a_person"] = True
        incomplete_rows.append(item)

    payload = {
        "schema": "05_1_followup_problems.v1",
        "generated_at": meta.get("stamp") or "",
        "cdn_version": meta.get("cdn_version") or "",
        "cdn_folder": meta.get("cdn_folder") or "",
        "excel": str(excel_path),
        "purpose": (
            "APs that still need a person or a further correction after the Visio update. "
            "Human follow-up is the action list. Port spacing and incomplete labels are extra flags "
            "on text that is already on a drawing. Finished APs are not included."
        ),
        "not_in_this_file": [
            "APs whose Visio text already matched.",
            "APs whose Visio text was updated, the write stayed, and DNAC has a neighbor port.",
            "Switch wording that was left as drawn. That difference is on the Modified sheet and is not, by itself, a follow-up.",
        ],
        "counts": {
            "human_follow_up": len(human),
            "of_which_also_on_modified": sum(1 for row in human if row["also_on_modified_sheet"]),
            "port_spacing": len(spacing_rows),
            "incomplete_labels": len(incomplete_rows),
        },
        "accuracy_summary": accuracy_layer.summarize(report.get("all_aps") or []),
        "human_follow_up": human,
        "port_spacing": spacing_rows,
        "incomplete_labels": incomplete_rows,
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def _write_start_here(ws, *, meta: dict, report: dict) -> None:
    ws["A1"] = "Start here — 05 Visio follow-up"
    ws["A1"].font = Font(bold=True, size=18)
    ws.merge_cells("A1:D1")
    n_open = sum(1 for r in report["all_aps"] if r.get("_needs"))
    n_verify = sum(
        1
        for r in report["all_aps"]
        if _s(r.get("Work verdict", "")).startswith("Verify only")
    )
    ws["A3"] = "If you are new to this file"
    ws["A3"].font = Font(bold=True, size=12)
    steps = [
        (
            "1",
            "Human follow-up",
            f"{n_open} rows need a person. Use the Human follow-up sheet first "
            "(Work verdict → Read this first → Focus action → What to do). "
            "Filter or sort by Next step first; use Status on Next step guide when the "
            "label needs the full phrase.",
        ),
        (
            "2",
            "Follow-up code vs Status",
            "Follow-up code is usually blank — use Status or Next step on Next step guide. "
            "Mixed export rows: Next step = Confirm neighbors — DNAC/NCE and LLDP from "
            "different days (export-age check, not automatic Visio error).",
        ),
        (
            "3",
            "Work verdict",
            "Closed — no action / Closed — after Visio edit = done when Confidence is High. "
            "Verify only = check before signing off. Open / Do not trust = work required.",
        ),
        (
            "4",
            "Good & Modified",
            "Good = already matched on Visio. Modified = before/after of Visio writes "
            "(unreachable APs stay on Human follow-up only).",
        ),
        (
            "5",
            "Controller dates",
            "Controller snapshot date is filled only when this AP appears in DNAC, NCE, "
            "or LLDP (see Status from). Visio-only rows leave it blank — run-wide export "
            "ages are in Summary / stale source warning. Mixed export sources = Yes means "
            "this row used sources from different export days.",
        ),
        (
            "6",
            "Potential wrong pairing",
            "Finished is not enough for 100% drawing accuracy — check weak name↔port links here.",
        ),
    ]
    row_i = 4
    for step, title, body in steps:
        ws.cell(row_i, 1, step).font = Font(bold=True)
        ws.cell(row_i, 2, title).font = Font(bold=True)
        cell = ws.cell(row_i, 3, body)
        cell.alignment = WRAP
        ws.merge_cells(start_row=row_i, start_column=3, end_row=row_i, end_column=5)
        ws.row_dimensions[row_i].height = 52
        row_i += 1
    row_i += 1
    ws.cell(row_i, 1, "Run").font = Font(bold=True)
    ws.cell(row_i, 2, _s(meta.get("report_run_at")))
    row_i += 1
    ws.cell(row_i, 1, "05 run day").font = Font(bold=True)
    ws.cell(row_i, 2, _s(meta.get("run_day")))
    row_i += 1
    ws.cell(row_i, 1, "Verify-only rows").font = Font(bold=True)
    ws.cell(row_i, 2, n_verify)
    row_i += 1
    sw = _s(meta.get("stale_source_warning"))
    if sw:
        ws.cell(row_i, 1, "Stale sources").font = Font(bold=True)
        c = ws.cell(row_i, 2, sw)
        c.alignment = WRAP
        ws.merge_cells(start_row=row_i, start_column=2, end_row=row_i, end_column=5)
        ws.row_dimensions[row_i].height = 40
    ws.column_dimensions["A"].width = _scale_col_width(6)
    ws.column_dimensions["B"].width = _scale_col_width(22)
    ws.column_dimensions["C"].width = _scale_col_width(90)
    ws.sheet_properties.tabColor = "7030A0"


def _write_failed(row: dict) -> bool:
    if _s(row.get("Name change")) == "Did not stay":
        return True
    if _s(row.get("Port change")) == "Did not stay":
        return True
    ip_change = _s(row.get("IP vs trusted source"))
    if "did not stay" in ip_change.casefold() or ip_change == IP_DID_NOT_STAY:
        return True
    failed = {
        CODE_FAIL,
        CODE_FAIL_NAME,
        CODE_FAIL_PORT,
        CODE_FAIL_IP,
        CODE_NOT_APPLIED,
    }
    return bool(_row_codes(row) & failed)


def _write_succeeded(row: dict) -> bool:
    if _write_failed(row):
        return False
    changed = _what_was_modified(row)
    return changed not in {"", "Nothing was written", "See before and after"}


def _operator_sheet(row: dict) -> str:
    """One sheet per AP, using the 03 bucket and whether step 04 kept the write."""
    story = _story_bucket(row)
    folded = story.casefold()
    if story.startswith("Enable LLDP"):
        return "needs"
    if story == "Aligned with Visio" or story.startswith("Aligned with Visio"):
        return "matched"
    soft = "soft name" in folded or "soft port" in folded
    if story.startswith("Pending to modify") or soft:
        return "updated" if _write_succeeded(row) else "needs"
    return "needs"


def _apply_operator_sheets(report: dict) -> None:
    """Replace the three work lists so each AP is on exactly one sheet."""
    matched: list[dict] = []
    updated: list[dict] = []
    needs: list[dict] = []
    for row in report["all_aps"]:
        sheet = _operator_sheet(row)
        row["_short_sheet"] = sheet
        if sheet == "needs":
            needs.append(row)
            continue
        row["Still needs a person"] = "No"
        if sheet == "updated":
            updated.append(row)
        else:
            matched.append(row)

    def _name(row: dict) -> str:
        return _s(row.get("Catalog AP name") or row.get("Visio name before")).casefold()

    matched.sort(key=_name)
    updated.sort(key=_name)
    needs.sort(key=lambda row: (_person_action(row).casefold(), _name(row)))
    report["good"] = matched
    report["modified"] = updated
    report["followups"] = needs


def _export_note(row: dict) -> str:
    if _is_mixed_export(row):
        return "Export days differ"
    return ""


def _short_result(row: dict) -> str:
    sheet = _s(row.get("_short_sheet"))
    if sheet == "needs":
        return "Needs a person"
    if sheet == "updated":
        return "Visio updated"
    if sheet == "matched":
        return "Already matched"
    if row.get("_needs"):
        return "Needs a person"
    status = _s(row.get("Status"))
    if status == CODE_FINISHED_UPDATED or "updated" in status.casefold():
        return "Visio updated"
    return "Already matched"


def _row_codes(row: dict) -> set[str]:
    return {_s(code) for code in (row.get("_issue_codes") or []) if _s(code)}


def _on_visio(row: dict) -> bool:
    return bool(_s(row.get("Visio name after")) or _s(row.get("Visio name before")))


def _reach_state(row: dict) -> str:
    state = classify_reach_state(_s(row.get("Controller status")))
    if state != "unknown":
        return state
    if _s(row.get("Controller status conflict")):
        return "split"
    return "unknown"


def _has_decom_or_test(row: dict) -> bool:
    blob = " ".join(
        [
            _s(row.get("Controller tags")),
            _s(row.get("Catalog AP name")),
            _s(row.get("Visio name after")),
            _s(row.get("Visio name before")),
        ]
    )
    return bool(
        re.search(r"(?i)\bdecom(?:mission(?:ed)?)?\b|\btest(?:ing)?\b", blob)
    )


def _story_bucket(row: dict) -> str:
    return _s(row.get("_story_bucket"))


def _is_mixed_export(row: dict) -> bool:
    step = _s(row.get("Next step"))
    return (
        _s(row.get("Mixed export sources")) == "Yes"
        or step == NS_MIXED_EXPORT
        or CODE_MIXED_EXPORT_VERIFY in _row_codes(row)
    )


def _what_was_modified(row: dict) -> str:
    parts: list[str] = []
    name_before = _s(row.get("Visio name before"))
    name_after = _s(row.get("Visio name after"))
    if name_before and name_after and name_before != name_after:
        parts.append("AP name")
    port_before = _s(row.get("Interface port before"))
    port_after = _s(row.get("Interface port after"))
    if port_before and port_after and port_before != port_after:
        parts.append("AP port")
    ip_before = normalize_ip(_s(row.get("Visio IP before")))
    ip_after = normalize_ip(_s(row.get("Visio IP after")))
    if ip_before and ip_after and ip_before != ip_after:
        parts.append("AP IP")
    elif "ip" in _s(row.get("What changed")).casefold() and "changed" in _s(
        row.get("What changed")
    ).casefold():
        parts.append("AP IP")
    if parts:
        return ", ".join(parts)
    text = _s(row.get("What changed"))
    folded = text.casefold()
    if folded.startswith("nothing"):
        return "Nothing was written"
    if (
        name_before == name_after
        and port_before == port_after
        and _s(row.get("Visio IP before")) == _s(row.get("Visio IP after"))
    ):
        return "Nothing was written"
    return "See before and after"


def _weak_auto_write_skipped(row: dict) -> bool:
    """Pending row whose Visio name write was blocked by a weak port link."""
    if not _story_bucket(row).startswith("Pending to modify"):
        return False
    if _write_succeeded(row):
        return False
    skip = _s(row.get("_skip_reason") or row.get("skip_reason")).casefold()
    method = _s(row.get("_pair_method")).casefold()
    if "port link weak" in skip or "weak — step 04 will not write" in skip:
        return True
    if "_order" in method or "nearest" in method:
        return _s(row.get("Name change")) != "Changed"
    return False


def _person_action(row: dict) -> str:
    """Short after-modification job. Same kind of finding as step 03."""
    codes = _row_codes(row)
    step = _s(row.get("Next step"))
    story = _story_bucket(row)
    on_visio = _on_visio(row)
    reach = _reach_state(row)
    down = reach == "down"
    up = reach == "up"
    decom_test = _has_decom_or_test(row)
    neighbor = bool(_s(row.get("Neighbor port")))
    step_l = step.casefold()
    story_l = story.casefold()

    if "missing ap icon" in story_l and story.startswith("Enable LLDP"):
        return "Enable LLDP, redraw the AP icon"
    if "missing ap icon" in story_l:
        return "Redraw the AP icon"
    if story.startswith("Enable LLDP"):
        return "Enable LLDP"
    if story.startswith("Dead AP") or story.startswith("Migration (both sources offline)"):
        return "Check if down for now, or stays down"
    if story.startswith("Unreachable on Visio"):
        return "Check decom or unreachable tag"
    if story == "Visio only":
        return "Visio only, check if retired"
    if story.startswith("Active AP, add"):
        return "Reachable, add this AP in Visio manually"
    if story.startswith("Migration (old") or story.startswith("Potential migration (old"):
        return "Check if the old AP stays down"
    if story.startswith("Migration (new") or story.startswith("Potential migration (new"):
        return "Keep this AP, confirm the old record"
    if story.startswith("Review [DNAC/NCE/LLDP identity differs"):
        return "Check DNAC, NCE, and LLDP MAC, IP, and name"
    if story.startswith("Review [same IP — Visio name differs"):
        return "Same IP, check the Visio name. Do not add a second AP"
    if story.startswith("Review [status split"):
        return "Check AP status again"
    if story.startswith("Review [both up"):
        return "Same place, check which AP is live"
    if story.startswith("Review [shared IP"):
        return "Same IP, confirm which AP is live"
    if story.startswith("Review [verify Visio IP"):
        return "Check Visio IP on the drawing"
    if "soft name" in story_l or "soft port" in story_l:
        return "Check Visio name pair"
    if story.startswith("Pending to modify"):
        if _write_failed(row):
            return "Retry Visio edit"
        if _weak_auto_write_skipped(row):
            return "Change the Visio name by hand"
        return "Check Visio name and port"
    if story.startswith("Review"):
        return "Check Visio name and port"

    if (
        CODE_REACH_SPLIT in codes
        or CODE_STATUS_SPLIT in codes
        or "status contradicts" in step_l
        or story.startswith("Review [status split")
        or reach == "split"
    ):
        return "Unreachable, check AP status again" if down else "Check AP status again"

    if (
        CODE_PRIOR_CONTRADICTION in codes
        or CODE_PRIOR_SUBSTANTIVE in codes
        or step.startswith("Review prior")
    ):
        return "Check change since last 05 run"

    if CODE_SOURCE_CONFLICT in codes or "sources disagree" in step_l:
        return "Check uplink on site"
    if CODE_MAC_CONFLICT in codes or "wire mac" in step_l:
        return "Check AP on site, MAC differs"

    migration_old = (
        story.startswith("Migration (old")
        or story.startswith("Potential migration (old")
        or CODE_DELETE_OLD_DNAC in codes
        or step == NS_SHARED_IP_OBSOLETE
        or "potential delete" in step_l
        or _s(row.get("Potential delete in")).casefold().startswith("yes")
    )
    migration_new = (
        story.startswith("Migration (new")
        or story.startswith("Potential migration (new")
        or step in {NS_SHARED_IP_LIVE, NS_SAME_HOSTNAME_KEEP}
    )
    if migration_old:
        if down and decom_test:
            return "Unreachable, delete this AP record in DNAC/LLDP/NCE"
        if down:
            return "Unreachable, delete this AP record after confirm"
        return "Delete this AP record after confirm live AP"
    if step == NS_SHARED_IP_CONFIRM:
        return "Same IP, confirm which AP is live"
    if migration_new:
        return "Keep this AP on Visio"

    if (
        CODE_SAME_SOURCE_DUP in codes
        or CODE_IDENTITY_SPLIT in codes
        or "same name, different" in step_l
    ):
        if down and decom_test:
            return "Unreachable, delete this AP record in DNAC/LLDP/NCE"
        return "Same name repeated, check which record to keep"

    if (
        CODE_SAME_PLACE in codes
        or "cisco" in step_l and "huawei" in step_l
    ):
        return "Cisco to Huawei migration, check AP number"

    unreachable = (
        down
        or story.startswith("Dead AP")
        or story.startswith("Unreachable on Visio")
        or story.startswith("Migration (both sources offline)")
        or CODE_AP_DOWN in codes
        or (CODE_UNREACHABLE in codes and down)
        or (CODE_REVIEW in codes and down)
    )
    if unreachable:
        if down and decom_test:
            return "Unreachable, delete this AP record in DNAC/LLDP/NCE"
        if on_visio or story.startswith("Unreachable on Visio"):
            return "Unreachable, check Visio decom/unreachable tag"
        if reach == "unknown":
            return "Unreachable, check AP status again"
        return "Unreachable, do not add in Visio"

    enable_lldp = (
        story.startswith("Enable LLDP")
        or CODE_LLDP in codes
        or CODE_NO_NEIGHBOR in codes
        or "enable cdp/lldp" in step_l
        or "check cdp/lldp" in step_l
        or step.startswith("Enable LLDP")
    )
    if enable_lldp and (not neighbor or story.startswith("Enable LLDP") or not on_visio):
        return "Enable LLDP"

    if (
        CODE_ADD in codes
        or CODE_MISS_CATALOG in codes
        or CODE_IP_NO_AP_IN_VISIO in codes
        or step.startswith("Add this AP")
        or story.startswith("Active AP, add")
    ):
        return "Reachable, add this AP in Visio manually"

    if (
        CODE_VISIO_ONLY in codes
        or CODE_IP_VISIO_ONLY in codes
        or CODE_MISS_VISIO in codes
        or step.startswith("Visio-only")
        or story == "Visio only"
    ):
        return "Visio only, check if retired"

    if CODE_NO_AP_IN_NAME in codes or step == "Visio AP no number":
        return "Check Visio AP name, no AP number"

    if "soft name" in story_l or "soft port" in story_l:
        return "Check Visio name pair"
    if CODE_WEAK_LINK in codes or step == "Verify Visio name↔port link":
        return "Check Visio name and port"

    if CODE_PORT_RANGE in codes or "1 text box" in step:
        return "Check Visio text box, more than 1 AP"
    if CODE_MANUAL_PORT in codes or step == "Type interface port on Visio":
        return "Type interface port on Visio"
    if CODE_PORT_DIFF in codes or "fix visio port" in step_l:
        return "Fix Visio port"
    if CODE_IP_DIFF in codes or step == "Fix Visio IP to trusted":
        return "Fix Visio IP"
    if CODE_IP_MISSING_ON_SHAPE in codes or step == "Add IP on Visio AP":
        return "Add IP on Visio"
    if (
        CODE_IP_NO_TRUSTED in codes
        or CODE_IP_SOURCES_DIFFER in codes
        or "ip differ" in step_l
        or "contradiction" in step_l
    ):
        return "Check AP IP in DNAC/LLDP/NCE"

    if CODE_FAIL_NAME in codes:
        return "Fix Visio name, edit did not stay"
    if CODE_FAIL_PORT in codes:
        return "Fix Visio port, edit did not stay"
    if CODE_FAIL_IP in codes:
        return "Fix Visio IP, edit did not stay"
    if CODE_FAIL in codes or CODE_NOT_APPLIED in codes:
        return "Retry Visio edit"

    if (
        CODE_REVIEW_AUTO_PORT in codes
        or CODE_REVIEW_AUTO_SOFT in codes
        or step == "Review auto-updated"
        or "review auto-updated" in step_l
    ):
        return "Check updated Visio text"

    if up and not on_visio:
        return "Reachable, add this AP in Visio manually"
    if step:
        return step.split(" — ")[0].split(". ")[0]
    return "Check this AP"


def _write_kept_note(row: dict) -> str:
    if not _write_succeeded(row):
        return ""
    changed = _what_was_modified(row)
    if not changed or changed in {"Nothing was written", "See before and after"}:
        return "Step 04 updated the Visio text."
    return f"Step 04 updated the Visio text ({changed})."


def _catalog_ip_text(row: dict) -> str:
    return _s(
        row.get("AP IP")
        or row.get("_cat_ip")
        or row.get("Trusted IP")
        or row.get("IP")
    )


def _catalog_port_text(row: dict) -> str:
    return _s(
        row.get("AP interface port")
        or row.get("_cat_port")
        or row.get("Neighbor port")
    )


def _leftover_visio_bits(row: dict) -> list[str]:
    bits: list[str] = []
    catalog_name = _s(row.get("Catalog AP name"))
    visio_name = _s(row.get("Visio name after") or row.get("Visio name before"))
    if catalog_name and visio_name and catalog_name != visio_name:
        bits.append(f"Visio name is {visio_name}. Catalog name is {catalog_name}.")
    catalog_ip = normalize_ip(_catalog_ip_text(row))
    visio_ip = normalize_ip(_s(row.get("Visio IP after") or row.get("Visio IP before")))
    if catalog_ip and visio_ip and catalog_ip != visio_ip:
        bits.append(f"Visio IP is {visio_ip}. Catalog IP is {catalog_ip}.")
    elif catalog_ip and not visio_ip and _on_visio(row):
        bits.append(f"Visio IP is blank. Catalog IP is {catalog_ip}.")
    catalog_port = _catalog_port_text(row)
    visio_port = _s(row.get("Interface port after") or row.get("Interface port before"))
    port_ml = None
    try:
        import modify_logic as port_ml
    except Exception:
        port_ml = None
    if (
        catalog_port
        and visio_port
        and _port_key(port_ml, catalog_port) != _port_key(port_ml, visio_port)
    ):
        bits.append(
            f"Visio port is {visio_port}. Catalog port is {catalog_port}."
        )
    other = _s(row.get("_same_ip_visio_name"))
    if other:
        bits.append(f"This Visio IP is also on {other}.")
    return bits


def _why_reason(row: dict) -> str:
    """Why the person should act. The 03 bucket is the reason."""
    story = _story_bucket(row)
    if story.startswith("Enable LLDP"):
        why = "Controller is up. Poll LLDP on the access switch."
        if not _on_visio(row):
            why = (
                f"{why} This AP is not on Visio. "
                "Do not add it until the port is known."
            )
        leftover = _leftover_visio_bits(row)
        if leftover:
            why = f"{why} {' '.join(leftover)} Step 04 did not finish every Visio text difference."
        if "missing ap icon" in story.casefold():
            why += (
                " This Visio name has no AP icon. "
                "Redraw the stack: AP name, IP, then the AP icon."
            )
        return why
    if story.startswith("Dead AP"):
        return "Unreachable and not on Visio. Confirm it is only down for now, or it will not come back."
    if story.startswith("Migration (both sources offline)"):
        return "DNAC and NCE are both down. Confirm it is temporary, or it will not come back."
    if story.startswith("Unreachable on Visio"):
        return "This AP is still drawn and the controller says unreachable."
    if story == "Visio only":
        why = "The drawing has this AP. DNAC, NCE, and LLDP do not."
        other = _s(row.get("_same_ip_visio_name"))
        if other:
            why += f" This Visio IP is also on {other}."
        return why
    if story.startswith("Active AP, add"):
        return "Reachable in the catalog and not drawn on Visio."
    if story.startswith("Migration (old") or story.startswith("Potential migration (old"):
        return "Old record in a migration. Confirm it will not come back before you remove it."
    if story.startswith("Migration (new") or story.startswith("Potential migration (new"):
        return "New record in a migration. Confirm this is the live AP."
    if story.startswith("Review [DNAC/NCE/LLDP identity differs"):
        catalog_name = _s(row.get("Catalog AP name")) or "(blank)"
        nce_name = _s(row.get("_nce_name")) or "(blank)"
        lldp_name = _s(row.get("_lldp_name")) or "(blank)"
        visio_name = _s(row.get("Visio name before") or row.get("_visio_ap_name")) or "(blank)"
        return (
            "DNAC, NCE, and LLDP do not all agree on MAC, IP, and name. "
            f"Catalog name shown is {catalog_name}. NCE name is {nce_name}. "
            f"LLDP name is {lldp_name}. Visio name is {visio_name}. "
            "Pairing used the LLDP name when that name matches Visio. "
            "Visio was not modified."
        )
    if story.startswith("Review [same IP — Visio name differs"):
        other = _s(row.get("_same_ip_visio_name"))
        catalog_name = _s(row.get("Catalog AP name"))
        visio_name = _s(row.get("Visio name before"))
        if catalog_name and other:
            pair = f"Catalog {catalog_name} and Visio {other} share one IP."
        elif visio_name and other:
            pair = f"Visio {visio_name} and catalog {other} share one IP."
        else:
            pair = "The catalog IP is already on Visio under a different name."
        return (
            f"{pair} Pairing uses the AP name. "
            "Same IP does not join the rows or rewrite the IP. Do not add a second AP."
        )
    if story.startswith("Review [status split"):
        return "DNAC, NCE, and LLDP disagree on up or down."
    if story.startswith("Review [both up"):
        return "Two records are up for the same place or IP."
    if story.startswith("Review [shared IP"):
        return "This IP is also on a migration row. Confirm which AP is live."
    if story.startswith("Review [verify Visio IP"):
        return "02a withheld this IP. Check the IP on the drawing by hand."
    if "soft name" in story.casefold() or "soft port" in story.casefold():
        if _write_succeeded(row):
            changed = _what_was_modified(row)
            return f"Visio text now matches the catalog ({changed})."
        return (
            "Soft name pair. Step 04 did not keep a Visio write. "
            "Confirm the pair, then change the Visio name by hand."
        )
    if story.startswith("Pending to modify"):
        if _write_failed(row):
            return "Step 04 did not keep the Visio text."
        if _weak_auto_write_skipped(row):
            return (
                "Step 04 skipped the automatic write because the Visio "
                "port link is weak."
            )
        return "Step 04 did not write this Visio text."
    if story.startswith("Review"):
        return "The catalog and the drawing still need a person to confirm."
    return _person_action(row)


def _why_text(row: dict) -> str:
    result = _short_result(row)
    note = _export_note(row)
    if result == "Already matched":
        other = _s(row.get("_same_ip_visio_name"))
        if other:
            shared = f"This Visio IP is also on {other}."
            return f"{shared} {note}".strip()
        return note
    if result == "Visio updated":
        changed = _what_was_modified(row)
        if changed and changed != "Nothing was written":
            base = f"Visio text now matches the catalog ({changed})."
        else:
            base = "Visio text now matches the catalog."
        return f"{base} {note}".strip()
    reason = _why_reason(row)
    kept = _write_kept_note(row)
    if kept and kept not in reason:
        reason = f"{kept} {reason}".strip()
    leftover = [bit for bit in _leftover_visio_bits(row) if bit not in reason]
    if leftover:
        reason = f"{reason} {' '.join(leftover)}".strip()
        if _story_bucket(row).startswith("Enable LLDP") and "did not finish every Visio text difference" not in reason:
            reason = f"{reason} Step 04 did not finish every Visio text difference."
    if "missing ap icon" in _story_bucket(row).casefold() and "no AP icon" not in reason:
        reason = (
            f"{reason} This Visio name has no AP icon. "
            "Redraw the stack: AP name, IP, then the AP icon."
        ).strip()
    if note and "export day" not in reason.casefold():
        return f"{reason} {note}".strip()
    return reason


CATALOG_DRAW_COLS = [
    "AP name",
    "AP IP",
    "AP interface port",
    "AP vendor",
    "AP connected switch",
    "Information from",
]


def _controller_source(value) -> str:
    """Keep a source label only when it names DNAC, NCE, or LLDP."""
    text = _s(value)
    folded = text.casefold()
    if "nce" in folded and "lldp" in folded:
        return "NCE(LLDP)"
    if "dnac" in folded:
        return "DNAC"
    if "nce" in folded:
        return "NCE"
    if "lldp" in folded:
        return "LLDP"
    return ""


def _catalog_switch_name(catalog: dict | None) -> str:
    return _s((catalog or {}).get("trusted_switch"))


def _catalog_switch_source(catalog: dict | None) -> str:
    cat = catalog or {}
    source = _controller_source(cat.get("uplink_source"))
    if source:
        return source
    switch = _catalog_switch_name(cat)
    if not switch:
        return ""
    if switch == _s(cat.get("DNAC_switch")):
        return "DNAC"
    if switch == _s(cat.get("LLDP_switch")):
        return "LLDP"
    if switch == _s(cat.get("NCE_switch")):
        return "NCE"
    return ""


def _catalog_draw_block(row: dict) -> dict:
    """Name, IP, port, vendor, and switch from DNAC, NCE, or LLDP only."""
    pairs = (
        ("AP name", "_cat_name", "_cat_name_from"),
        ("AP IP", "_cat_ip", "_cat_ip_from"),
        ("AP interface port", "_cat_port", "_cat_port_from"),
        ("AP vendor", "_cat_vendor", "_cat_vendor_from"),
        ("AP connected switch", "_cat_switch", "_cat_switch_from"),
    )
    out: dict[str, str] = {}
    bits: list[str] = []
    for label, value_key, from_key in pairs:
        value = _s(row.get(value_key))
        source = _controller_source(row.get(from_key))
        out[label] = value
        if value and source:
            bits.append(f"{label}: {source}")
    out["Information from"] = "; ".join(bits)
    return out


def _ap_status_cells(row: dict) -> dict:
    """Controller status and its DNAC, NCE, or LLDP source. Blank when unknown."""
    status = _s(row.get("Controller status"))
    source = _s(row.get("Status from"))
    folded = status.casefold()
    if (
        not status
        or folded in {"no such information", "n/a", "na", "none", "--"}
        or folded == "cdp/lldp neighbor missing"
    ):
        return {"AP status": "", "Status from": ""}
    if not any(token in source.upper() for token in ("DNAC", "NCE", "LLDP")):
        source = ""
    return {"AP status": status, "Status from": source}


def _short_fact_row(row: dict) -> dict:
    item = {
        "Catalog AP name": _s(row.get("Catalog AP name")),
        "Visio name before": _s(row.get("Visio name before")),
        "Visio name after": _s(row.get("Visio name after")),
        "Port before": _s(row.get("Interface port before")),
        "Port after": _s(row.get("Interface port after")),
        "IP before": _s(row.get("Visio IP before")),
        "IP after": _s(row.get("Visio IP after")),
        "Why": _why_text(row),
        "Visio page": _s(row.get("Visio page")),
        "Visio file": _s(row.get("Visio file")),
    }
    item.update(_catalog_draw_block(row))
    item.update(_ap_status_cells(row))
    return item


def _count_split_from_report(report: dict, meta: dict | None) -> dict[str, int]:
    """03/04/05 modify counts for the 05 Summary."""
    align_rows = list(report.get("align_rows") or [])
    pending = ready = ready_not_pending = pending_not_ready = 0
    for row in align_rows:
        bucket = _s(row.get("bucket") or row.get("story_bucket"))
        is_ready = _s(row.get("visio_fix_ready")).casefold() in {"yes", "y", "true", "1"}
        is_pending = bucket == "Pending to modify in Visio"
        if is_pending:
            pending += 1
            if not is_ready:
                pending_not_ready += 1
        if is_ready:
            ready += 1
            if not is_pending:
                ready_not_pending += 1
    return {
        "pending": pending,
        "ready": ready,
        "ready_not_pending": ready_not_pending,
        "pending_not_ready": pending_not_ready,
        "modified_04": int(report.get("modified_source_count") or 0),
    }


def _write_short_summary(ws, *, report: dict, missing: list, meta: dict | None = None) -> None:
    all_aps = report["all_aps"]
    n_match = len(report["good"])
    n_updated = len(report["modified"])
    n_needs = len(report["followups"])
    ws["A1"] = "05 Visio follow-up"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A3"] = (
        "05 compares the catalog with Visio after step 04. "
        "Open Needs a person first. Already matched and Visio updated are done."
    )
    rows = [
        ("Already matched", n_match, "Catalog and Visio text agree. Note marks export days that differ."),
        ("Visio updated", n_updated, "Step 04 kept the write, and the Visio before and after text differ."),
        (
            "Needs a person",
            n_needs,
            "A person still has to act. See Person action. The last columns are the DNAC, LLDP, and NCE values to type on the drawing.",
        ),
        ("All APs", len(all_aps), "Every catalog AP and every Visio AP, once. 04 All APs is the catalog list only."),
        ("Missing", len(missing), "Must be 0."),
    ]
    split = _count_split_from_report(report, meta)
    ws["A5"] = "Sheet"
    ws["B5"] = "Count"
    ws["C5"] = "Meaning"
    for col in range(1, 4):
        ws.cell(5, col).font = s05.BOLD
    for i, (label, count, meaning) in enumerate(rows, 6):
        ws.cell(i, 1, label)
        cell = ws.cell(i, 2, count)
        ws.cell(i, 3, meaning)
        if label == "Needs a person":
            _paint(cell, "needs" if count else "ok")
        elif label == "Missing":
            _paint(cell, "ok" if count == 0 else "bad")
        elif label == "Visio updated":
            _paint(cell, "updated")
        elif label == "Already matched":
            _paint(cell, "ok")
    recon = [
        ("03 Pending to modify in Visio", split.get("pending", 0), "03 bucket: Visio text should change."),
        ("03 visio_fix_ready", split.get("ready", 0), "03 rows step 04 may write."),
        (
            "03 visio_fix_ready, bucket is not Pending",
            split.get("ready_not_pending", 0),
            "Ready rows that keep Migration, Unreachable, or another bucket.",
        ),
        (
            "03 Pending, step 04 will not write",
            split.get("pending_not_ready", 0),
            "Pending rows whose automatic write is blocked, often a weak port link.",
        ),
        ("04 Modified in Visio", split.get("modified_04", 0), "Step 04 writes that stayed, including ready rows that are not Pending."),
        ("05 Visio updated", n_updated, "Pending or soft-name writes that step 04 kept. A planned write that did not stay stays on Needs a person."),
    ]
    start = 12
    for i, (label, count, meaning) in enumerate(recon):
        ws.cell(start + i, 1, label)
        ws.cell(start + i, 2, count)
        ws.cell(start + i, 3, meaning)
    ws.column_dimensions["A"].width = _scale_col_width(22)
    ws.column_dimensions["B"].width = _scale_col_width(12)
    ws.column_dimensions["C"].width = _scale_col_width(62)
    next_row = start + len(recon) + 1
    stale = _s((meta or {}).get("stale_source_warning"))
    n_mixed = sum(
        1
        for row in list(report["good"]) + list(report["modified"])
        if _export_note(row)
    )
    if stale or n_mixed:
        ws.cell(next_row, 1, "Export days").font = s05.BOLD
        note = stale or "DNAC, NCE, and LLDP are from different days."
        cell = ws.cell(next_row, 2, note)
        cell.alignment = WRAP
        ws.merge_cells(start_row=next_row, start_column=2, end_row=next_row, end_column=3)
        ws.row_dimensions[next_row].height = 36
        next_row += 1
        ws.cell(
            next_row,
            1,
            "Same-day exports",
        ).font = s05.BOLD
        advice = (
            "Collect DNAC, NCE, and LLDP on the same day when you can. "
            f"{n_mixed} Already matched or Visio updated rows stay good. Their export days differ."
        )
        cell = ws.cell(next_row, 2, advice)
        cell.alignment = WRAP
        ws.merge_cells(start_row=next_row, start_column=2, end_row=next_row, end_column=3)
        ws.row_dimensions[next_row].height = 36
        next_row += 1
        ws.cell(next_row, 1, "Drawings").font = s05.BOLD
        cell = ws.cell(
            next_row,
            2,
            "Keep one current drawing in each site folder. Mark or remove older copies before you zip.",
        )
        cell.alignment = WRAP
        ws.merge_cells(start_row=next_row, start_column=2, end_row=next_row, end_column=3)
        next_row += 2
    if missing:
        ws.cell(next_row, 1, "Missing names").font = s05.BOLD
        for i, name in enumerate(missing, next_row + 1):
            ws.cell(i, 1, name)


def write_report(path: Path, *, meta: dict, report: dict, spacing, incomplete) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    all_aps = report["all_aps"]
    followups = report["followups"]
    modified = report["modified"]
    good = report["good"]
    missing = report["missing"]

    summary = wb.active
    summary.title = "Summary"
    _write_short_summary(summary, report=report, missing=missing, meta=meta)

    needs_rows = []
    for row in followups:
        item = _short_fact_row(row)
        item["Person action"] = _person_action(row)
        needs_rows.append(item)
    updated_rows = []
    for row in modified:
        item = _short_fact_row(row)
        item["What was modified"] = _what_was_modified(row)
        item["Note"] = _export_note(row)
        updated_rows.append(item)
    matched_rows = []
    for row in good:
        matched_rows.append(
            {
                "Catalog AP name": _s(row.get("Catalog AP name")),
                "Visio name": _s(row.get("Visio name after"))
                or _s(row.get("Visio name before")),
                "Visio page": _s(row.get("Visio page")),
                "Visio file": _s(row.get("Visio file")),
                "Note": _export_note(row),
                **_catalog_draw_block(row),
                **_ap_status_cells(row),
            }
        )
    all_rows = []
    for row in all_aps:
        item = _short_fact_row(row)
        result = _short_result(row)
        item["Result"] = result
        if result == "Needs a person":
            item["What to do"] = _person_action(row)
        elif result == "Visio updated":
            item["What to do"] = _what_was_modified(row)
        else:
            item["What to do"] = ""
        all_rows.append(item)

    _write_table(
        wb,
        "Needs a person",
        needs_rows,
        [
            "Catalog AP name",
            "Person action",
            "Visio name before",
            "Visio name after",
            "Port before",
            "Port after",
            "IP before",
            "IP after",
            "Why",
            "Visio page",
            "Visio file",
            *CATALOG_DRAW_COLS,
            "AP status",
            "Status from",
        ],
    )
    _write_table(
        wb,
        "Visio updated",
        updated_rows,
        [
            "Catalog AP name",
            "What was modified",
            "Visio name before",
            "Visio name after",
            "Port before",
            "Port after",
            "IP before",
            "IP after",
            "Visio page",
            "Visio file",
            "Note",
            *CATALOG_DRAW_COLS,
            "AP status",
            "Status from",
        ],
    )
    _write_table(
        wb,
        "Already matched",
        matched_rows,
        [
            "Catalog AP name",
            "Visio name",
            "Visio page",
            "Visio file",
            "Note",
            *CATALOG_DRAW_COLS,
            "AP status",
            "Status from",
        ],
    )
    _write_table(
        wb,
        "All APs",
        all_rows,
        [
            "Result",
            "What to do",
            "Catalog AP name",
            "Visio name before",
            "Visio name after",
            "Port before",
            "Port after",
            "IP before",
            "IP after",
            "Why",
            "Visio page",
            "Visio file",
            *CATALOG_DRAW_COLS,
            "AP status",
            "Status from",
        ],
    )
    return _save_workbook(wb, path)


def _save_workbook(wb: Workbook, path: Path) -> Path:
    """Save the report and print every 20s until Excel returns."""
    print(f"05 saving Excel: {path.name}", flush=True)
    stop = threading.Event()

    def _beat() -> None:
        started = time.time()
        while not stop.wait(20):
            print(f"05 still saving Excel ({int(time.time() - started)}s)", flush=True)

    threading.Thread(target=_beat, daemon=True).start()
    try:
        try:
            wb.save(path)
            return path
        except PermissionError:
            alt = path.with_name(
                f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}"
            )
            print(f"05 saving Excel: {alt.name}", flush=True)
            wb.save(alt)
            return alt
    finally:
        stop.set()


def _load_all_alignment(path: Path) -> list[dict]:
    if not path.is_file():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet = None
    for name in ("All APs", "All alignment", "All Alignment"):
        if name in wb.sheetnames:
            sheet = wb[name]
            break
    if sheet is None:
        wb.close()
        return []
    rows = s05._sheet_to_dicts(sheet)
    wb.close()
    for row in rows:
        if not _s(row.get("alignment_bucket")) and _s(row.get("bucket")):
            row["alignment_bucket"] = row.get("bucket")
    return rows


def _yes_flag(value) -> bool:
    if isinstance(value, bool):
        return value
    return str(value or "").strip().lower() in {"yes", "y", "1", "true"}


def _pair_probe(row: dict) -> dict:
    """Copy a 03 row so paired / soft flags are real booleans.

    Excel stores those as yes/no text. ``bool("no")`` is true, which would
    mark an unpaired row as paired.
    """
    probe = dict(row)
    for key in ("paired", "soft_hint", "soft_port_hint"):
        probe[key] = _yes_flag(row.get(key))
    return probe


def _overlay_persisted_edits(rows: list[dict], edits: dict[str, dict]) -> list[dict]:
    """Copy 02a rows and apply the 04 writes the edit log says stayed on disk.

    Step 05 uses this instead of reading every drawing again. The 02a file
    stays the before-state. ``visio_ip_read=exact`` keeps a later IP pass
    from putting the old label address back.
    """
    out: list[dict] = []
    for row in rows:
        copied = dict(row)
        edit: dict = {}
        for name in (
            str(copied.get("visio_ap_name") or ""),
            str(copied.get("ap_name") or ""),
        ):
            hit = edits.get(name.casefold()) if name else None
            if hit:
                edit = hit
                break
        if edit.get("name_persisted") is True and edit.get("name_attempted"):
            copied["ap_name"] = edit["name_attempted"]
            copied["visio_ap_name"] = edit["name_attempted"]
        if edit.get("port_persisted") is True and edit.get("port_attempted"):
            copied["port"] = edit["port_attempted"]
            copied["visio_port"] = edit["port_attempted"]
        if edit.get("ip_persisted") is True and edit.get("ip_attempted"):
            copied["visio_ip"] = edit["ip_attempted"]
            copied["visio_ip_read"] = "exact"
        out.append(copied)
    return out


def main(argv=None) -> int:
    args = s05.parse_args(argv)
    if args.list_versions:
        return s05.main(["--list-versions"])

    results_dir = Path(args.results_dir)
    if not results_dir.is_absolute():
        results_dir = (HERE / results_dir).resolve()
    results_dir.mkdir(parents=True, exist_ok=True)

    catalog = results_dir / "01_AP_Source_Catalog.xlsx"
    if not catalog.is_file():
        catalog = ROOT / "output" / "01_AP_Source_Catalog.xlsx"
    if not catalog.is_file():
        raise SystemExit(f"Missing catalog:\n  {catalog}")

    if args.folder:
        cdn_folder = Path(args.folder)
        if not cdn_folder.is_absolute():
            cdn_folder = (HERE / cdn_folder).resolve()
        ver_label = cdn_folder.name
    else:
        cdn_root = s05.cdn_root_for_results(results_dir)
        ver = s05._clean(args.version) or s05.latest_cdn_version(cdn_root)
        cdn_folder = s05.resolve_cdn_folder(ver, cdn_root)
        ver_label = cdn_folder.name

    actions_xlsx = Path(args.actions_xlsx) if args.actions_xlsx else None
    if actions_xlsx is not None and not actions_xlsx.is_absolute():
        actions_xlsx = (HERE / actions_xlsx).resolve()
    if actions_xlsx is None:
        from apply_visio_04_core import resolve_visio_update_actions_xlsx

        actions_xlsx = resolve_visio_update_actions_xlsx(results_dir) or (
            results_dir / "04_Visio_Update_Actions.xlsx"
        )

    alignment_xlsx = (
        Path(args.alignment_xlsx)
        if args.alignment_xlsx
        else results_dir / "03_Catalog_vs_Visio_Compare.xlsx"
    )
    if args.alignment_xlsx and not alignment_xlsx.is_absolute():
        alignment_xlsx = (HERE / alignment_xlsx).resolve()
    if not alignment_xlsx.is_file():
        legacy = results_dir / "03_Alignment_Worklist.xlsx"
        if legacy.is_file():
            alignment_xlsx = legacy
    if not actions_xlsx.is_file():
        raise SystemExit(f"Missing 04 actions workbook:\n  {actions_xlsx}")
    if not alignment_xlsx.is_file():
        raise SystemExit(f"Missing 03 alignment workbook:\n  {alignment_xlsx}")

    pre_edit_xlsx = results_dir / "02a_Visio_Inventory.xlsx"
    visio_xlsx = results_dir / f"02a_Visio_Inventory_from_{ver_label}.xlsx"
    # ``--visio-drawings`` is the source bundle for the drawing date only.
    # The AP text comes from the 02a inventory plus the 04 edit log.
    visio_bundle_folder = cdn_folder
    if s05._clean(getattr(args, "visio_drawings", "")):
        visio_bundle_folder = Path(args.visio_drawings)
        if not visio_bundle_folder.is_absolute():
            visio_bundle_folder = (ROOT / visio_bundle_folder).resolve()
    else:
        bundle = status_timeline.default_drawings_root(ROOT)
        if bundle.is_dir():
            visio_bundle_folder = bundle
    use_pre_edit = pre_edit_xlsx.is_file()
    if use_pre_edit:
        visio_xlsx = pre_edit_xlsx
        print("05 using the 02a inventory and the 04 edit log. Drawings are not read again.")
    elif args.skip_extract and visio_xlsx.is_file():
        print(f"  Reusing inventory: {visio_xlsx}")
    else:
        print(f"  Visio extract:  {cdn_folder} (no 02a inventory on disk)")
        if visio_bundle_folder != cdn_folder:
            print(f"  Visio bundle:   {visio_bundle_folder} (date / metadata only)")
        s05.refresh_visio_inventory(cdn_folder, visio_xlsx)

    run_manifest = source_manifest.load_source_manifest(results_dir)
    default_export_day = source_manifest.default_controller_export_day(run_manifest)
    export_day = status_timeline.parse_date_arg(
        s05._clean(getattr(args, "controller_date", ""))
    ) or default_export_day or datetime.now().strftime("%Y-%m-%d")
    run_day = status_timeline.parse_date_arg(
        s05._clean(getattr(args, "run_date", ""))
    ) or datetime.now().strftime("%Y-%m-%d")
    visio_date = status_timeline.parse_date_arg(
        s05._clean(getattr(args, "visio_date", ""))
    ) or status_timeline.parse_visio_date_from_folder(visio_bundle_folder)
    if not visio_date:
        visio_date = export_day

    print("05 report — full AP coverage, before/after, human follow-up")
    print(f"  CDN:      {cdn_folder} ({ver_label})")
    print(f"  Catalog:  {catalog}")
    print(f"  Visio:    {visio_xlsx}")
    print(f"  Actions:  {actions_xlsx}")
    print(f"  Alignment:{alignment_xlsx}")
    soft_report = bool(getattr(args, "soft_report", False))
    if soft_report:
        print("  Soft report: on (Path A rows show Visio before/after)")

    compare_core = s05._load("compare_core", s05.LIB / "compare_core.py")
    ml = s05._load("modify_logic", s05.LIB / "modify_logic.py")
    # Confirmed APs only for spacing / live compare. High potential joins the report.
    edits = load_edit_log(results_dir)
    visio_aps = compare_core.B.load_visio_rows(visio_xlsx, progress="05")
    visio_aps_report = compare_core.B.load_visio_rows(
        visio_xlsx, include_potential_high=True, progress="05"
    )
    if use_pre_edit:
        visio_aps = _overlay_persisted_edits(visio_aps, edits)
        visio_aps_report = _overlay_persisted_edits(visio_aps_report, edits)

    align_rows = _load_all_alignment(alignment_xlsx)
    if align_rows:
        print("05 using the 03 workbook. Pairing is not run again.")
        spacing_source = [_pair_probe(row) for row in align_rows]
    else:
        print("05 pairing catalog against the Visio inventory (03 rows did not load).")
        final_by_sheet = compare_core.load_monitor_rows(catalog)
        result = compare_core.compare_all_with_soft_ports(visio_aps, final_by_sheet)
        try:
            from align_worklist import enrich_compare_result

            enrich_compare_result(result)
        except Exception as exc:
            print(f"  (align enrich skipped: {exc})")
        spacing_source = list(result.get("all_results") or [])
        align_rows = list(spacing_source)
        for ap in result.get("unpaired_visio") or []:
            align_rows.append(
                {
                    "alignment_bucket": "VISIO_ONLY_REVIEW",
                    "visio_ap_name": ap.get("visio_ap_name") or ap.get("ap_name"),
                    "dnac_ap_name": "",
                    "visio_port": ap.get("visio_port") or ap.get("port"),
                    "visio_page": ap.get("page"),
                    "visio_source_file": ap.get("source_file"),
                }
            )

    spacing = []
    incomplete = []
    n_space = len(spacing_source)
    print(f"05 spacing and incomplete check ({n_space} rows)", flush=True)
    for i_space, row in enumerate(spacing_source, 1):
        if n_space and (i_space == 1 or i_space % 200 == 0 or i_space == n_space):
            space_name = _s(
                row.get("dnac_ap_name")
                or row.get("visio_ap_name")
                or row.get("ap_name")
            )
            print(f"05 spacing {i_space}/{n_space} {space_name}".rstrip(), flush=True)
        hit_s = s05.classify_spacing(row, ml)
        if hit_s:
            spacing.append(hit_s)
        hit_i = s05.classify_incomplete(row, ml)
        if hit_i:
            incomplete.append(hit_i)

    _all, good, modified, not_modified = s05.load_04_buckets(actions_xlsx)
    catalog_rows = _load_table(catalog, "Catalog")
    report = build_report(
        align_rows,
        good,
        modified,
        not_modified,
        catalog_rows,
        visio_aps_report,
        edits,
        ml,
        soft_report=soft_report,
    )
    print("05 03 versus 04 fixup audit", flush=True)
    try:
        lib_fix = ROOT / "lib"
        if str(lib_fix) not in sys.path:
            sys.path.insert(0, str(lib_fix))
        from fixup_audit_05 import build_03_04_fixup_audit

        fixup_rows, fixup_counts = build_03_04_fixup_audit(
            align_rows,
            edits,
            modified,
            not_modified,
            visio_aps_report,
        )
    except Exception as exc:
        print(f"  (03 vs 04 fixup audit skipped: {exc})")
        fixup_rows, fixup_counts = [], {}
    report["fixup_audit"] = fixup_rows
    report["fixup_counts"] = fixup_counts

    all_aps = report["all_aps"]
    stale_warning = source_manifest.stale_source_warnings(run_manifest, export_day)

    print("05 comparing this run with the prior report", flush=True)
    prior_catalog, prior_report, prior_meta = (
        status_timeline.load_latest_prior_snapshot(results_dir)
    )
    n_status_changed = status_timeline.apply_timeline_to_rows(
        all_aps,
        catalog_rows,
        prior_catalog,
        prior_meta,
        visio_date=visio_date,
    )
    source_manifest.apply_export_day_columns(
        all_aps, run_manifest, snapshot_run_day=run_day
    )
    focus_action.apply_focus_action(all_aps)
    print(f"05 accuracy ({len(all_aps)} rows)", flush=True)
    with heartbeat("05", "05 accuracy enrichment", 20):
        accuracy_layer.enrich_all_rows(
            all_aps, link_auto_ok=visio_link_auto_edit_ok
        )

        report_run_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        diff_counts = status_timeline.apply_report_diff_to_rows(
            all_aps,
            prior_report,
            prior_meta,
            report_run_at=report_run_at,
            stale_warning=stale_warning,
        )
        prior_change_counts = status_timeline.apply_change_vs_prior_05_1(
            all_aps, prior_report, prior_meta
        )
        catalog_vs_prior_counts = status_timeline.apply_catalog_vs_prior_05_1(
            all_aps, catalog_rows, prior_catalog, prior_meta
        )
        n_diff_downgrade = status_timeline.refine_substantive_diff_after_catalog(
            all_aps, prior_report
        )
        if n_diff_downgrade:
            diff_counts["Informational"] = diff_counts.get("Informational", 0) + n_diff_downgrade
            diff_counts["Substantive"] = max(
                0, diff_counts.get("Substantive", 0) - n_diff_downgrade
            )
        accuracy_layer.enrich_all_rows(
            all_aps, link_auto_ok=visio_link_auto_edit_ok
        )
        focus_action.apply_focus_action(all_aps)
    print("05 neighbor context", flush=True)
    with heartbeat("05", "05 neighbor context", 20):
        neighbor_context.apply_neighbor_discovery_context(all_aps, catalog_rows)
    catalog_names = [_s(c.get("ap_name")) for c in catalog_rows if _s(c.get("ap_name"))]
    _apply_post_diff_accuracy_pass(
        all_aps, catalog_names, prior_report=prior_report
    )
    print("05 reader clarity", flush=True)
    with heartbeat("05", "05 reader clarity", 20):
        reader_clarity.enrich_all_rows(all_aps)
    _apply_automation_outcomes(all_aps, catalog_names)
    focus_action.apply_focus_action(all_aps)
    with heartbeat("05", "05 pairing rows to pointers", 20):
        _enrich_paired_all_aps_row_pointers(all_aps)
    _progress_emit("05", "row pointers paired", done=3, total=5)
    _sync_modified_sheet_from_all_aps(report["modified"], all_aps)
    with heartbeat("05", "05 rebuilding the report sheets", 20):
        report.update(_rebuild_report_slices(all_aps, report["modified"]))
        _apply_operator_sheets(report)
    _progress_emit("05", "report slices rebuilt", done=4, total=5)
    meta_work = reader_clarity.summarize_verdicts(all_aps)
    n_match = sum(1 for r in all_aps if r.get("Status") == CODE_FINISHED_MATCH)
    n_updated = sum(1 for r in all_aps if r.get("Status") == CODE_FINISHED_UPDATED)
    n_needs = sum(1 for r in all_aps if r.get("_needs"))
    keys = [r.get("_key") for r in all_aps if r.get("_key")]
    unique = len(set(keys))

    print("05 saving the status snapshot", flush=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    with heartbeat("05", "05 saving the status snapshot", 20):
        snap_path = status_timeline.save_snapshot(
            results_dir,
            run_date=run_day,
            controller_date=export_day,
            visio_date=visio_date,
            cdn_version=ver_label,
            run_stamp=stamp,
            catalog_rows=catalog_rows,
            report_rows=all_aps,
            meta={
                "cdn_folder": str(cdn_folder),
                "visio_drawings": str(visio_bundle_folder),
                "visio_extract_cdn": str(cdn_folder),
                "source_manifest": str(results_dir / "source_manifest.json"),
                "stale_source_warning": stale_warning,
                "run_day": run_day,
                "primary_export_day": export_day,
            },
        )
    _progress_emit("05", "status snapshot saved", done=5, total=5)
    meta = {
        "stamp": stamp,
        "report_run_at": report_run_at,
        "cdn_version": ver_label,
        "cdn_folder": str(cdn_folder),
        "actions_xlsx": str(actions_xlsx),
        "run_day": run_day,
        "controller_date": export_day,
        "visio_drawing_date": visio_date,
        "status_snapshot": str(snap_path),
        "status_baseline_date": status_timeline.snapshot_run_day(prior_meta),
        "status_baseline_compared": status_timeline.format_compared_to_snapshot(
            prior_meta
        ),
        "status_changed_rows": n_status_changed,
        "report_diff_counts": diff_counts,
        "prior_05_1_run": status_timeline.prior_05_1_run_display(prior_meta)
        if prior_meta
        else "",
        "prior_05_1_change_counts": prior_change_counts,
        "catalog_vs_prior_counts": catalog_vs_prior_counts,
        "stale_source_warning": stale_warning,
        "source_manifest": run_manifest,
        "work_verdict_counts": meta_work,
    }
    out_xlsx = results_dir / "05_Visio_Followup_Report.xlsx"
    written = write_report(
        out_xlsx,
        meta=meta,
        report=report,
        spacing=spacing,
        incomplete=incomplete,
    )
    print("05 writing the problems JSON", flush=True)
    out_json = results_dir / "05_Visio_Followup_Problems.json"
    written_json = write_problems_json(
        out_json,
        meta=meta,
        excel_path=written,
        report=report,
        spacing=spacing,
        incomplete=incomplete,
    )

    print(f"  Catalog:    {report['catalog_count']}")
    print(f"  Visio:      {report['visio_count']}")
    print(f"  Alignment:  {report['alignment_count']}")
    print(f"  All APs:    {len(all_aps)} unique={unique}  ({n_match}+{n_updated}+{n_needs})")
    print(f"  Missing:    {len(report['missing'])}")
    print(f"  Added:      {len(report['added'])}")
    print(f"  Good sheet: {len(report['good'])}")
    print(f"  Mod sheet:  {len(report['modified'])} (source rows {report['modified_source_count']})")
    print(f"  Follow-up:  {len(report['followups'])}")
    print(f"  Pot. wrong: {len(report.get('potential_wrong') or [])}")
    fc = report.get("fixup_counts") or {}
    if fc.get("flagged_03"):
        print(
            f"  03→04 fix: flagged={fc.get('flagged_03')} "
            f"resolved={fc.get('all_resolved')} open={fc.get('still_open')} "
            f"not_run={fc.get('not_attempted')}"
        )
    acc = accuracy_layer.summarize(all_aps)
    low = sum(v for k, v in acc.get("by_confidence", {}).items() if k.startswith("Low"))
    med = sum(v for k, v in acc.get("by_confidence", {}).items() if k.startswith("Medium"))
    hi = sum(v for k, v in acc.get("by_confidence", {}).items() if k.startswith("High"))
    print(f"  Confidence: High={hi} Medium={med} Low={low} strict_marked={acc.get('strict_reopen_marked', 0)}")
    print(
        f"  Snapshot:   run={run_day} export={export_day} Visio={visio_date} "
        f"saved {snap_path.name}"
    )
    print(f"  Status Δ:   {n_status_changed} row(s) vs baseline {meta.get('status_baseline_date') or '(none)'}")
    print(f"  Report diff:{diff_counts}")
    if prior_meta:
        print(
            f"  vs prior 05: {status_timeline.prior_05_1_run_display(prior_meta)} "
            f"changes={prior_change_counts}"
        )
    if stale_warning:
        print(f"  Stale src:  {stale_warning}")
    print(f"  Spacing:    {len(spacing)}")
    print(f"  Incomplete: {len(incomplete)}")
    neighbor = [
        r.get("Catalog AP name")
        for r in report["followups"]
        if _row_has_code(r, CODE_NO_NEIGHBOR)
    ]
    print(f"  No DNAC/LLDP neighbor after a Visio write: {len(neighbor)}")
    failed = [
        r.get("Catalog AP name") or r.get("Visio name before")
        for r in report["followups"]
        if any(
            _row_has_code(r, token)
            for token in (CODE_FAIL_NAME, CODE_FAIL_PORT, CODE_FAIL)
        )
    ]
    print(f"  Edit did not stay / refused: {len(failed)}")
    for name in failed:
        print(f"    - {name}")
    print(f"  Excel:      {written}")
    print(f"  JSON:       {written_json}")

    try:
        snap_xlsx = status_timeline.attach_snapshot_report(
            results_dir, snap_path, written
        )
        print(f"  Snapshot+:  {snap_xlsx} (paired with {snap_path.name})")
    except OSError as exc:
        print(f"  (snapshot Excel copy skipped: {exc})")

    hf_names = set()
    for r in report["followups"]:
        for col in ("Catalog AP name", "Visio name before", "Visio name after"):
            if _s(r.get(col)):
                hf_names.add(_s(r.get(col)).casefold())
    leaked = []
    for r in report["modified"]:
        if r.get("Still needs a person") != "Yes":
            continue
        names = [
            _s(r.get("Catalog AP name")).casefold(),
            _s(r.get("Visio name before")).casefold(),
            _s(r.get("Visio name after")).casefold(),
        ]
        if not any(n and n in hf_names for n in names):
            leaked.append(r.get("Catalog AP name") or r.get("Visio name before"))

    bad = bool(report["missing"]) or unique != len(all_aps) or (n_match + n_updated + n_needs) != len(all_aps) or bool(leaked)
    if leaked:
        print(f"  LEAK modified-but-not-on-follow-up: {len(leaked)}")
        for name in leaked[:20]:
            print(f"    - {name}")
    if bad:
        print("  COVERAGE FAIL")
        if report["missing"]:
            for name in report["missing"][:30]:
                print(f"    missing {name}")
        return 1
    print("  COVERAGE OK")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
