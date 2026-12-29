# -*- coding: utf-8 -*-
"""Step 03 story: migration, new/dead AP, LLDP contradictions, Visio inventory delta.

Universal rules (not site-specific). Closet and rack are one place slot.
Five slots: site, floor, closet/rack, AP index, description. Nearly-same = 4 of 5.
Cisco→Huawei with a shared IP: site + floor + AP index is enough.

No shared IP: firm migration only when site (exact or alias), floor, closet,
AP index, and description all match exactly and one side is up, the other down.
A description near-typo (similarity >= 0.94) is potential only when LLDP is also
present. Weaker place matches without a shared IP are left out of migration,
Potential, and Review so those buckets stay small.

Replacement migration is 1:1: one down old → one migration new; another live AP
in the same place becomes **Active AP, add in Visio** (or **Review** if paired), not a second migration new.

Migration / potential migration require one side up and one down (except
``Migration (both sources offline)``).

Firm **Migration** only when catalog AP name is 100% the same (``_migration_ap_names_match_100``;
allows migration-only ``_`` before trailing room digits, e.g. Gym_Rm_1 = Gym_Rm1)
and controller IPs overlap on both rows. Everything else that still qualifies is
**Potential migration**: same name but no shared IP; or shared IP with different names
when site and floor match and room description is exact/prefix/near-typo (>= 0.94), or
same site/floor/AP index with closet label differences (e.g. DC-R2509 vs IDF-R3) on a
Cisco/Huawei pair.

Revert reference: ``lib/story_03_backup_20261126_144538.py`` (100931-style workbook).
"""

from __future__ import annotations

import json
import re
import shutil
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import (  # noqa: E402
    classify_reach_state,
    normalize_ip,
    normalize_mac,
    normalize_name,
)
from controller_tags import enrich_controller_tag_fields  # noqa: E402

_LIB = Path(__file__).resolve().parent
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))

SNAPSHOT_NAME = "visio_name_snapshot.json"
RECORD_DIR_NAME = "Record"
RECORD_FILES = (
    "01_AP_Source_Catalog.xlsx",
    "source_manifest.json",
    "02a_Visio_Inventory.xlsx",
    "02b_Visio_AP_Vendor.xlsx",
    "03_Catalog_vs_Visio_Compare.xlsx",
)

STORY_MIGRATION_OLD = "Migration (old AP)"
STORY_MIGRATION_NEW = "Migration (new AP)"
STORY_MIGRATION_OLD_POTENTIAL = "Potential migration (old AP)"
STORY_MIGRATION_NEW_POTENTIAL = "Potential migration (new AP)"
STORY_MIGRATION_SAME_ROW = "Migration (DNAC old, NCE new)"
STORY_MIGRATION_BOTH_OFFLINE = "Migration (both sources offline)"

MIGRATION_OLD_BUCKETS = frozenset({STORY_MIGRATION_OLD, STORY_MIGRATION_OLD_POTENTIAL})
MIGRATION_NEW_BUCKETS = frozenset({STORY_MIGRATION_NEW, STORY_MIGRATION_NEW_POTENTIAL})
MIGRATION_FIRM_BUCKETS = frozenset(
    {
        STORY_MIGRATION_OLD,
        STORY_MIGRATION_NEW,
        STORY_MIGRATION_SAME_ROW,
        STORY_MIGRATION_BOTH_OFFLINE,
    }
)
MIGRATION_ANY_BUCKETS = MIGRATION_OLD_BUCKETS | MIGRATION_NEW_BUCKETS | {
    STORY_MIGRATION_SAME_ROW,
    STORY_MIGRATION_BOTH_OFFLINE,
}
STORY_DEAD = "Dead AP, do not add in Visio"
STORY_ACTIVE = "Active AP, add in Visio"
STORY_CHECK_TAG = "Unreachable on Visio — check decom/unreachable tag"
STORY_ENABLE_LLDP = "Enable LLDP"
STORY_VISIO_ONLY = "Visio only"
STORY_BOTH_UP = "Review [both up — same place or IP, not migration]"
# Narrow: up row, different name than migration twin(s) on the same IP (SSP Cisco→Huawei rename).
STORY_SHARED_IP_MIGRATION_LIVE = (
    "Review [shared IP — migration on another row; confirm live AP]"
)
STORY_ALIGNED = "Aligned with Visio"
STORY_REVIEW = "Review"
STORY_REVIEW_WEAK_GLUE = "Review [weak link — AP name, port, IP on drawing]"
STORY_REVIEW_SOURCE_CONFLICT = "Review [source uplink conflict]"
STORY_REVIEW_MAC_CONFLICT = "Review [MAC mismatch]"
STORY_REVIEW_MANUAL_PORT = "Review [add port on drawing]"
STORY_REVIEW_IDENTITY_SPLIT = "Review [same name — IP/MAC split]"
STORY_REVIEW_SAME_SOURCE_DUP = "Review [same-source duplicate name]"
STORY_REVIEW_SAME_IP_CROSS = "Review [same IP — another catalog name]"
STORY_REVIEW_SAME_IP_VISIO_NAME = "Review [same IP — Visio name differs]"
STORY_REVIEW_STATUS_SPLIT = "Review [status split — up/down contradicts]"
STORY_REVIEW_SOURCE_IDENTITY = "Review [DNAC/NCE/LLDP identity differs]"
STORY_REVIEW_LAYOUT = (
    "Review [missing AP icon — redraw the stack: AP name, IP, then the AP icon]"
)
STORY_PENDING_VISIO = "Pending to modify in Visio"
STORY_SOFT_NAME_PAIR = "Review [soft name pair]"
STORY_SOFT_VISIO_PORT = "Review [soft port link]"
STORY_VISIO_IP_VERIFY = "Review [verify Visio IP on drawing]"
STORY_SOFT_NAME_AND_PORT = "Review [soft name pair][soft port link]"

REVIEW_STORY_BUCKETS = frozenset(
    {
        STORY_BOTH_UP,
        STORY_SHARED_IP_MIGRATION_LIVE,
        STORY_REVIEW_WEAK_GLUE,
        STORY_REVIEW_SOURCE_CONFLICT,
        STORY_REVIEW_MAC_CONFLICT,
        STORY_REVIEW_MANUAL_PORT,
        STORY_REVIEW_IDENTITY_SPLIT,
        STORY_REVIEW_SAME_SOURCE_DUP,
        STORY_REVIEW_SAME_IP_CROSS,
        STORY_REVIEW_SAME_IP_VISIO_NAME,
        STORY_REVIEW_STATUS_SPLIT,
        STORY_REVIEW_SOURCE_IDENTITY,
        STORY_REVIEW_LAYOUT,
        STORY_SOFT_NAME_PAIR,
        STORY_SOFT_VISIO_PORT,
        STORY_SOFT_NAME_AND_PORT,
    }
)

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)

CATALOG_DELTA_COLS = (
    "prior_run_at",
    "catalog_delta",
    "delta_status",
    "delta_ap_name",
    "delta_ip",
    "delta_port",
)

STORY_COLS = [
    "story_bucket",
    "controller_tags",
    "compare_flags",
    "DNAC_tags",
    "NCE_tags",
    "LLDP_tags",
    "tags",
    "migration_confidence",
    "story_detail",
    "migration_with",
    "place_match",
    "description_note",
    "lldp_contradiction",
    "source_identity_mismatch",
    "visio_inventory_delta",
    *CATALOG_DELTA_COLS,
    "dnac_export_day",
    "nce_export_day",
    "lldp_export_day",
    "alignment_bucket",
    "human_action",
    "dnac_ap_name",
    "visio_ap_name",
    "in_DNAC",
    "in_NCE",
    "in_LLDP",
    "DNAC_reachability",
    "NCE_reachability",
    "LLDP_reachability",
    "DNAC_ip",
    "NCE_ip",
    "LLDP_ip",
    "trusted_ip",
    "DNAC_uplink",
    "LLDP_uplink",
    "NCE_uplink",
    "dnac_port",
    "visio_port",
    "visio_page",
    "visio_source_file",
]


def _c(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _yes(value: Any) -> bool:
    return _c(value).lower() in {"yes", "y", "1", "true"}


def _row_mixed_export_days_relevant(row: dict) -> bool:
    """Run may have mixed export days; flag only rows that blend LLDP with DNAC/NCE."""
    has_lldp = _yes(row.get("in_LLDP")) or bool(
        _c(row.get("LLDP_ip")) or _c(row.get("LLDP_mac")) or _c(row.get("LLDP_name"))
    )
    has_ctrl = _yes(row.get("in_DNAC")) or _yes(row.get("in_NCE"))
    if has_ctrl and has_lldp:
        return True
    if _c(row.get("lldp_contradiction")) or _c(row.get("reach_split")):
        return True
    if _c(row.get("LLDP_uplink")) and has_ctrl:
        return True
    src = _c(row.get("ap_sources") or row.get("sources_present")).upper()
    if "LLDP" in src and ("DNAC" in src or "NCE" in src):
        return True
    return False


def _build_compare_flags(row: dict) -> str:
    """Pipeline compare flags for 03 (not DNAC/NCE lifecycle labels — see controller_tags)."""
    tags: list[str] = []
    tag_set: set[str] = set()

    def add(tag: str) -> None:
        if tag and tag.lower() not in tag_set:
            tag_set.add(tag.lower())
            tags.append(tag)

    if _c(row.get("dnac_export_day")) and _c(row.get("nce_export_day")) and _c(row.get("lldp_export_day")):
        if len({_c(row["dnac_export_day"]), _c(row["nce_export_day"]), _c(row["lldp_export_day"])}) > 1:
            if _row_mixed_export_days_relevant(row):
                add("mixed export days")

    if _c(row.get("reach_split")):
        add("status split")

    if _c(row.get("lldp_contradiction")):
        add("LLDP contradicts source")
    if _c(row.get("source_identity_mismatch")):
        add("DNAC/NCE/LLDP identity differs")

    ic = _c(row.get("identity_class"))
    if ic == "split_out_name_ip_mac_conflict":
        add("split identity")
    elif ic == "same_source_name_conflict":
        add("same-source duplicate")
    elif ic == "same_ip_related":
        add("shared IP")
    elif ic == "same_name_ap_needs_person":
        add("same name needs person")

    mv = _c(row.get("mac_verdict"))
    if mv == "MISMATCH":
        add("MAC mismatch")
    elif mv in {"DNAC", "NCE"}:
        add(f"MAC verified {mv}")

    if _c(row.get("source_conflict")):
        add("uplink conflict")

    if not row.get("paired") and not _c(row.get("visio_ap_name")):
        add("not on Visio")
    if _c(row.get("visio_soft_port_link")) == "yes":
        add("soft port link")
    if _yes(row.get("soft_hint")):
        add("soft name pair")

    return "; ".join(tags)


def _parts(name: str) -> dict[str, str]:
    from compare_core import parse_parts

    try:
        parts = parse_parts(name or "")
    except Exception:
        parts = {}
    return {
        "site": _c(parts.get("site")),
        "floor": _c(parts.get("floor")),
        "closet": _c(parts.get("closet")),
        "ap_num": _c(parts.get("ap_num")),
        "desc": _c(parts.get("desc")),
    }


def _slot_hit(left: str, right: str, *, kind: str) -> bool | None:
    """True/False, or None when both sides are blank (slot ignored)."""
    if not left and not right:
        return None
    if not left or not right:
        return False
    if kind == "desc":
        from compare_core import desc_related

        ok, _how = desc_related(left, right)
        return bool(ok)
    if kind == "closet":
        from compare_core import closet_family_match

        ok, _how = closet_family_match(left, right)
        return bool(ok)
    if kind == "site":
        from compare_core import site_family_match

        ok, _how = site_family_match(left, right)
        return bool(ok)
    from compare_core import B

    if kind == "ap":
        return bool(B._ap_num_equal(left, right))
    return B._norm_token(left) == B._norm_token(right)


def place_score(name_a: str, name_b: str) -> tuple[int, int, str]:
    """Return (hits, considered, note). Closet and rack are one closet slot."""
    a, b = _parts(name_a), _parts(name_b)
    slots = (
        ("site", a["site"], b["site"], "site"),
        ("floor", a["floor"], b["floor"], "floor"),
        ("closet/rack", a["closet"], b["closet"], "closet"),
        ("AP index", a["ap_num"], b["ap_num"], "ap"),
        ("description", a["desc"], b["desc"], "desc"),
    )
    hits = 0
    considered = 0
    missed: list[str] = []
    for label, left, right, kind in slots:
        hit = _slot_hit(left, right, kind=kind)
        if hit is None:
            continue
        considered += 1
        if hit:
            hits += 1
        else:
            missed.append(label)
    note = f"{hits}/{considered or 5}"
    if missed:
        note += " miss " + ", ".join(missed)
    return hits, considered, note


def nearly_same(name_a: str, name_b: str) -> bool:
    hits, considered, _note = place_score(name_a, name_b)
    if considered < 4:
        return hits >= considered and considered >= 3 and hits >= 3
    return hits >= 4


def _desc_how(name_a: str, name_b: str) -> str:
    from compare_core import desc_related

    a, b = _parts(name_a), _parts(name_b)
    _ok, how = desc_related(a["desc"], b["desc"])
    return how or ""


def description_note(name_a: str, name_b: str) -> str:
    how = _desc_how(name_a, name_b)
    if how in {"", }:
        if _parts(name_a)["desc"] and _parts(name_b)["desc"]:
            return "descriptions differ — may be a typo or a different place; confirm"
        return ""
    if how == "exact":
        return ""
    if how in {"similar", "prefix", "token"}:
        return "descriptions are close — possible typo, or a different place; confirm"
    return ""


# Description similarity required before an IP change becomes Potential.
# 0.94 keeps one-character typos on long room names and rejects short room codes
# (RoomA vs RoomB is about 0.80) so Potential stays small.
_IP_CHANGE_DESC_SIMILAR_MIN = 0.94


def _strict_ip_change_class(left: dict, right: dict) -> str:
    """Classify a pair that does not share an IP.

    Returns ``firm``, ``potential``, or ``""``.
    Firm: every place slot matches exactly (site may be an alias such as ST1/SWS).
    Potential: the same, except the description is a near-typo. Caller must still
    require LLDP before using potential. Fuzzy site, closet-family, and loose
    description matches return ``""`` so they are not migration buckets.
    """
    if _row_ips(left) & _row_ips(right):
        return ""
    name_l = _c(left.get("dnac_ap_name"))
    name_r = _c(right.get("dnac_ap_name"))
    a, b = _parts(name_l), _parts(name_r)
    if not all(a[k] and b[k] for k in ("site", "floor", "closet", "ap_num", "desc")):
        return ""
    from difflib import SequenceMatcher

    from compare_core import B, _desc_core, closet_family_match, desc_related, site_family_match

    site_ok, site_how = site_family_match(a["site"], b["site"])
    if not site_ok or site_how not in {"exact", "alias"}:
        return ""
    if B._norm_token(a["floor"]) != B._norm_token(b["floor"]):
        return ""
    if not B._ap_num_equal(a["ap_num"], b["ap_num"]):
        return ""
    _closet_ok, closet_how = closet_family_match(a["closet"], b["closet"])
    if closet_how != "exact":
        return ""
    _desc_ok, desc_how = desc_related(a["desc"], b["desc"])
    if desc_how == "exact":
        return "firm"
    if desc_how != "similar":
        return ""
    ca, cb = _desc_core(a["desc"]), _desc_core(b["desc"])
    if not ca or not cb:
        return ""
    if SequenceMatcher(None, ca, cb).ratio() >= _IP_CHANGE_DESC_SIMILAR_MIN:
        return "potential"
    return ""


def _install_slot_exact(name_l: str, name_r: str) -> bool:
    """Same physical install point: site (exact/alias), floor, closet/rack, AP index."""
    if not name_l or not name_r:
        return False
    a, b = _parts(name_l), _parts(name_r)
    from compare_core import B, closet_family_match, site_family_match

    site_ok, site_how = site_family_match(a["site"], b["site"])
    if not site_ok or site_how not in {"exact", "alias"}:
        return False
    if _slot_hit(a["floor"], b["floor"], kind="floor") is not True:
        return False
    _closet_ok, closet_how = closet_family_match(a["closet"], b["closet"])
    if closet_how != "exact":
        return False
    return _slot_hit(a["ap_num"], b["ap_num"], kind="ap") is True


def _replacement_mac_evidence(old: dict, new: dict) -> tuple[bool, str]:
    """True when MACs differ on both rows (swap). True with note when MAC unknown."""
    macs: list[str] = []
    for row, order in ((old, ("DNAC", "NCE", "LLDP")), (new, ("NCE", "DNAC", "LLDP"))):
        for src in order:
            if src == "DNAC" and not _yes(row.get("in_DNAC")):
                continue
            if src == "NCE" and not _yes(row.get("in_NCE")):
                continue
            if src == "LLDP" and not _yes(row.get("in_LLDP")):
                continue
            mac = normalize_mac(_c(row.get(f"{src}_mac")))
            if mac:
                macs.append(mac)
                break
    if len(macs) >= 2:
        if macs[0] == macs[1]:
            return False, "both rows share the same MAC"
        return True, "different MAC"
    return True, "MAC not proven on both rows"


def _site_floor_match(name_a: str, name_b: str) -> bool:
    from compare_core import B, site_family_match

    a, b = _parts(name_a), _parts(name_b)
    site_ok, site_how = site_family_match(a["site"], b["site"])
    if not site_ok or site_how not in {"exact", "alias"}:
        return False
    return B._norm_token(a["floor"]) == B._norm_token(b["floor"])


def _migration_potential_pair_ok(old: dict, new: dict) -> tuple[bool, str]:
    """Non-firm migration: potential only when place/description evidence is strong enough."""
    old_name = _c(old.get("dnac_ap_name"))
    new_name = _c(new.get("dnac_ap_name"))
    shared_ip = bool(_row_ips(old) & _row_ips(new))
    if _migration_ap_names_match_100(old, new):
        if shared_ip:
            return False, ""
        return True, "same catalog AP name; controller IPs do not overlap in export"
    if not shared_ip:
        return False, ""
    if not _site_floor_match(old_name, new_name):
        return False, ""
    a, b = _parts(old_name), _parts(new_name)
    ap_index_ok = _slot_hit(a["ap_num"], b["ap_num"], kind="ap") is True
    desc_ok, desc_how = _desc_strongly_related(old_name, new_name)
    if desc_ok:
        return True, f"shared IP; site and floor match; room description {desc_how}"
    if ap_index_ok and cisco_huawei_pair(old, new):
        closet_diff = _slot_hit(a["closet"], b["closet"], kind="closet") is not True
        if closet_diff:
            return (
                True,
                "shared IP; same site, floor, and AP index; closet/rack label differs (e.g. DC vs IDF)",
            )
        hits, _, note = place_score(old_name, new_name)
        if hits >= 4:
            return True, f"shared IP; Cisco/Huawei; {note}"
    return False, ""


def _desc_strongly_related(name_a: str, name_b: str) -> tuple[bool, str]:
    """Room text in AP names: same place intent, not loose token-only matches."""
    from compare_core import _desc_core, desc_related
    from difflib import SequenceMatcher

    a, b = _parts(name_a), _parts(name_b)
    ok, how = desc_related(a["desc"], b["desc"])
    if not ok:
        return False, ""
    if how in {"exact", "prefix"}:
        return True, how
    if how == "similar":
        ca, cb = _desc_core(a["desc"]), _desc_core(b["desc"])
        if ca and cb and SequenceMatcher(None, ca, cb).ratio() >= _IP_CHANGE_DESC_SIMILAR_MIN:
            return True, how
        return False, ""
    return False, ""


def cisco_huawei_pair(left: dict, right: dict) -> bool:
    l_cisco = _yes(left.get("in_DNAC")) and not _yes(left.get("in_NCE"))
    r_cisco = _yes(right.get("in_DNAC")) and not _yes(right.get("in_NCE"))
    l_hw = _yes(left.get("in_NCE")) and not _yes(left.get("in_DNAC"))
    r_hw = _yes(right.get("in_NCE")) and not _yes(right.get("in_DNAC"))
    vendors = {_c(left.get("ap_vendor")), _c(right.get("ap_vendor"))}
    cross_vendor = vendors >= {"Cisco", "Huawei"} or (l_cisco and r_hw) or (r_cisco and l_hw)
    if not cross_vendor:
        return False
    a = _parts(_c(left.get("dnac_ap_name")))
    b = _parts(_c(right.get("dnac_ap_name")))
    if not (
        _slot_hit(a["site"], b["site"], kind="site")
        and _slot_hit(a["floor"], b["floor"], kind="floor")
        and _slot_hit(a["ap_num"], b["ap_num"], kind="ap")
    ):
        return False
    ip_l = _row_ips(left)
    ip_r = _row_ips(right)
    if ip_l & ip_r:
        return True
    return bool(_desc_how(_c(left.get("dnac_ap_name")), _c(right.get("dnac_ap_name"))))


def _ap_names_match_100(left: dict, right: dict) -> bool:
    """Exact catalog AP name (path-separator variants count as the same name)."""
    a, b = _c(left.get("dnac_ap_name")), _c(right.get("dnac_ap_name"))
    if not a or not b:
        return False
    if normalize_name(a) == normalize_name(b):
        return True
    return _names_equiv(a, b)


_RE_MIG_DESC_UNDERSCORE_BEFORE_TRAIL_DIGIT = re.compile(r"_(\d+)$")


def _migration_name_identity_key(name: str) -> str:
    """Migration-only: fold optional ``_`` before trailing digits in room text (e.g. Gym_Rm_1 = Gym_Rm1)."""
    from compare_core import B

    if not name:
        return ""
    parts = _parts(name)
    desc = B._norm_token(parts["desc"]) if parts["desc"] else ""
    if desc:
        desc = _RE_MIG_DESC_UNDERSCORE_BEFORE_TRAIL_DIGIT.sub(r"\1", desc)
    slot = "|".join(
        B._norm_token(parts[k]) for k in ("site", "floor", "closet", "ap_num")
    )
    return f"{slot}|{desc}"


def _migration_ap_names_match_100(left: dict, right: dict) -> bool:
    """Like ``_ap_names_match_100`` plus migration-only room suffix normalization — not used outside migration."""
    a, b = _c(left.get("dnac_ap_name")), _c(right.get("dnac_ap_name"))
    if not a or not b:
        return False
    if _ap_names_match_100(left, right):
        return True
    return _migration_name_identity_key(a) == _migration_name_identity_key(b)


def _cross_vendor_controller_pair(left: dict, right: dict) -> bool:
    """Cisco-side vs Huawei-side records (DNAC vs NCE, or ap_vendor on the row)."""
    if cisco_huawei_pair(left, right):
        return True
    vendors = {v for v in (_c(left.get("ap_vendor")), _c(right.get("ap_vendor"))) if v}
    if vendors >= {"Cisco", "Huawei"}:
        return True
    l_cisco = _yes(left.get("in_DNAC")) and not _yes(left.get("in_NCE"))
    r_cisco = _yes(right.get("in_DNAC")) and not _yes(right.get("in_NCE"))
    l_hw = _yes(left.get("in_NCE")) and not _yes(left.get("in_DNAC"))
    r_hw = _yes(right.get("in_NCE")) and not _yes(right.get("in_DNAC"))
    return (l_cisco and r_hw) or (l_hw and r_cisco)


def _row_dual_stack_unreachable(row: dict) -> bool:
    """One catalog row with DNAC+NCE both down (dual export on same ap_name)."""
    if not (_yes(row.get("in_DNAC")) and _yes(row.get("in_NCE"))):
        return False
    if _side_state(row, "DNAC") != "down" or _side_state(row, "NCE") != "down":
        return False
    if row_up_down(row) != "down":
        return False
    vendors = set()
    if _yes(row.get("in_DNAC")):
        vendors.add("Cisco")
    if _yes(row.get("in_NCE")):
        vendors.add("Huawei")
    vendor_tags = {_c(row.get("ap_vendor"))} - {""}
    if vendor_tags >= {"Cisco", "Huawei"}:
        return True
    return len(vendors) >= 2


def _row_ips(row: dict) -> set[str]:
    out: set[str] = set()
    for key in ("trusted_ip", "ip", "DNAC_ip", "NCE_ip", "LLDP_ip"):
        ip = normalize_ip(_c(row.get(key)))
        if ip:
            out.add(ip)
    return out


def _side_state(row: dict, source: str) -> str:
    if source == "DNAC" and not _yes(row.get("in_DNAC")):
        return ""
    if source == "NCE" and not _yes(row.get("in_NCE")):
        return ""
    if source == "LLDP" and not _yes(row.get("in_LLDP")):
        return ""
    return classify_reach_state(_c(row.get(f"{source}_reachability")))


def row_up_down(row: dict) -> str:
    """up / down / mixed / unknown from the controllers on this row (LLDP assists)."""
    ctrl = []
    for src in ("DNAC", "NCE"):
        state = _side_state(row, src)
        if state in {"up", "down"}:
            ctrl.append(state)
    if "up" in ctrl and "down" in ctrl:
        return "mixed"
    if ctrl == ["up"] or (ctrl and set(ctrl) == {"up"}):
        return "up"
    if ctrl and set(ctrl) == {"down"}:
        lldp = _side_state(row, "LLDP")
        if lldp == "up":
            return "mixed"
        return "down"
    lldp = _side_state(row, "LLDP")
    if lldp == "up":
        return "up"
    if lldp == "down" and ctrl and "up" in ctrl:
        return "mixed"
    if lldp == "down":
        return "down"
    return "unknown"


def _names_exact(left: dict, right: dict) -> bool:
    return normalize_name(_c(left.get("dnac_ap_name"))) == normalize_name(
        _c(right.get("dnac_ap_name"))
    ) and bool(_c(left.get("dnac_ap_name")))


def _same_source_dup(left: dict, right: dict) -> bool:
    if not _names_exact(left, right):
        return False
    if not (_row_ips(left) & _row_ips(right)):
        return False
    for src in ("DNAC", "NCE", "LLDP"):
        if _yes(left.get(f"in_{src}")) and _yes(right.get(f"in_{src}")):
            mac_l = _c(left.get(f"{src}_mac"))
            mac_r = _c(right.get(f"{src}_mac"))
            if mac_l and mac_r and mac_l != mac_r:
                return True
            if _c(left.get("identity_class")) == "same_source_name_conflict":
                return True
    return _c(left.get("identity_class")) == "same_source_name_conflict"


def should_pair(left: dict, right: dict) -> tuple[bool, str, str]:
    name_l = _c(left.get("dnac_ap_name"))
    name_r = _c(right.get("dnac_ap_name"))
    if _ap_names_match_100(left, right) and _cross_vendor_controller_pair(left, right):
        return True, "same AP name; Cisco vs Huawei", ""
    hits, _considered, score_note = place_score(name_l, name_r)
    shared_ip = bool(_row_ips(left) & _row_ips(right))
    if not shared_ip and not nearly_same(name_l, name_r) and not cisco_huawei_pair(left, right):
        return False, score_note, ""
    if shared_ip and (nearly_same(name_l, name_r) or cisco_huawei_pair(left, right) or _names_exact(left, right)):
        return True, score_note, description_note(name_l, name_r)
    if not shared_ip and cisco_huawei_pair(left, right):
        note = description_note(name_l, name_r) or "different IP — description used to keep the pair"
        return True, score_note + " IP conflict", note
    if nearly_same(name_l, name_r) and hits >= 4:
        return True, score_note, description_note(name_l, name_r)
    return False, score_note, ""


def _has_lldp_and_controller(rows: list[dict]) -> bool:
    lldp = any(_yes(r.get("in_LLDP")) or _row_ips(r) and _c(r.get("LLDP_ip")) for r in rows)
    ctrl = any(_yes(r.get("in_DNAC")) or _yes(r.get("in_NCE")) for r in rows)
    return lldp and ctrl


def _display_export_day(iso: str) -> str:
    text = _c(iso)
    if len(text) == 10 and text[4] == "-" and text[7] == "-":
        y, m, d = text.split("-")
        try:
            return f"{int(m)}-{int(d)}-{y}"
        except ValueError:
            return text
    return text


def apply_manifest_export_days(
    rows: list[dict],
    manifest: dict[str, Any] | None,
) -> bool:
    """Set DNAC/NCE/LLDP export-day columns on every 03 row. Returns True if days differ."""
    if not manifest:
        for row in rows:
            row["dnac_export_day"] = ""
            row["nce_export_day"] = ""
            row["lldp_export_day"] = ""
        return False
    from source_manifest import manifest_effective_export_dates

    dates = manifest_effective_export_dates(manifest)
    dnac_d = _display_export_day(dates.get("DNAC") or "")
    nce_d = _display_export_day(dates.get("NCE") or "")
    lldp_d = _display_export_day(dates.get("LLDP") or "")
    eff = [d for d in (dates.get("DNAC"), dates.get("NCE"), dates.get("LLDP")) if _c(d)]
    misaligned = len(set(eff)) > 1
    for row in rows:
        row["dnac_export_day"] = dnac_d
        row["nce_export_day"] = nce_d
        row["lldp_export_day"] = lldp_d
    return misaligned


def export_dates_summary(
    manifest: dict[str, Any] | None,
    *,
    allow_mixed: bool = False,
) -> tuple[str, str]:
    """Summary line for step 03: ``(status, message)``.

    status is ``same`` | ``mixed`` | ``unknown`` (for green / red / amber on Summary).
    """
    if not manifest:
        return (
            "unknown",
            "DNAC / NCE / LLDP export collection day unknown (re-run step 01 or check source_manifest.json).",
        )
    from source_manifest import manifest_effective_export_dates

    dates = manifest_effective_export_dates(manifest)
    dnac_d = _display_export_day(dates.get("DNAC") or "") or "?"
    nce_d = _display_export_day(dates.get("NCE") or "") or "?"
    lldp_d = _display_export_day(dates.get("LLDP") or "") or "?"
    bits = f"DNAC {dnac_d}, NCE {nce_d}, LLDP {lldp_d}"
    eff = [d for d in (dates.get("DNAC"), dates.get("NCE"), dates.get("LLDP")) if _c(d)]
    if not eff:
        return (
            "unknown",
            f"Could not read export dates from manifest ({bits}). Re-run step 01.",
        )
    if len(set(eff)) <= 1:
        day = _display_export_day(eff[0]) or bits
        return (
            "same",
            f"DNAC, NCE, and LLDP are from the same export collection day ({day}; {bits}).",
        )
    if not allow_mixed:
        return (
            "mixed",
            f"DNAC, NCE, and LLDP are NOT from the same export collection day ({bits}). "
            "Use same-day exports or re-run with --allow-mixed-exports.",
        )
    return (
        "mixed",
        f"DNAC, NCE, and LLDP are NOT from the same export collection day ({bits}); "
        "mixed ages allowed (--allow-mixed-exports). Compare export-day columns on each row when sources disagree.",
    )


def lldp_contradiction(row: dict) -> str:
    """Only when LLDP and the other source are both up. MAC changes are not contradictions."""
    if not _yes(row.get("in_LLDP")):
        return ""
    bits: list[str] = []
    lldp_ip = normalize_ip(_c(row.get("LLDP_ip")))
    lldp_up = _c(row.get("LLDP_uplink"))
    for src in ("DNAC", "NCE"):
        if not _yes(row.get(f"in_{src}")):
            continue
        if _side_state(row, src) != "up" or _side_state(row, "LLDP") not in {"up", ""}:
            continue
        if _side_state(row, "LLDP") == "down":
            continue
        other_ip = normalize_ip(_c(row.get(f"{src}_ip")))
        if lldp_ip and other_ip and lldp_ip != other_ip:
            bits.append(f"LLDP contradicts {src} on IP ({lldp_ip} vs {other_ip})")
        other_up = _c(row.get(f"{src}_uplink"))
        if lldp_up and other_up and lldp_up.casefold() != other_up.casefold():
            bits.append(f"LLDP contradicts {src} on uplink ({lldp_up} vs {other_up})")
        lldp_name = _source_ap_name(row, "LLDP")
        cat_name = _source_ap_name(row, src) or _c(row.get("dnac_ap_name"))
        if lldp_name and cat_name and not _source_names_agree(lldp_name, cat_name):
            bits.append(f"LLDP contradicts {src} on AP name ({lldp_name} vs {cat_name})")
    return "; ".join(bits)


def _source_ap_name(row: dict, source: str) -> str:
    """Per-source hostname only. Do not fall back to the merged catalog name."""
    return _c(row.get(f"{source}_name") or row.get(f"{source}_ap_name"))


def _source_names_agree(left: str, right: str) -> bool:
    """True when names match after case and separator normalisation.

    Very likely cosmetic differences stay accepted. A different AP number or
    a different room name is a real disagreement.
    """
    if not left or not right:
        return True
    return normalize_name(left) == normalize_name(right)


def _source_present(row: dict, source: str) -> bool:
    if _yes(row.get(f"in_{source}")):
        return True
    return bool(
        _source_ap_name(row, source)
        or normalize_ip(_c(row.get(f"{source}_ip")))
        or normalize_mac(_c(row.get(f"{source}_mac")))
    )


def source_identity_mismatch(row: dict) -> str:
    """DNAC, NCE, and LLDP on one catalog row must agree on MAC, IP, and name.

    A missing value on one source is not a mismatch. Case and separator
    differences stay accepted. Same IP or the same port does not hide a real
    name, IP, or MAC disagreement.
    """
    present = [src for src in ("DNAC", "NCE", "LLDP") if _source_present(row, src)]
    if len(present) < 2:
        return ""
    bits: list[str] = []
    for i, left in enumerate(present):
        for right in present[i + 1 :]:
            left_name = _source_ap_name(row, left)
            right_name = _source_ap_name(row, right)
            if left_name and right_name and not _source_names_agree(left_name, right_name):
                bits.append(
                    f"{left} and {right} AP names differ ({left_name} vs {right_name})"
                )
            left_ip = normalize_ip(_c(row.get(f"{left}_ip")))
            right_ip = normalize_ip(_c(row.get(f"{right}_ip")))
            if left_ip and right_ip and left_ip != right_ip:
                bits.append(f"{left} and {right} IPs differ ({left_ip} vs {right_ip})")
            left_mac = normalize_mac(_c(row.get(f"{left}_mac")))
            right_mac = normalize_mac(_c(row.get(f"{right}_mac")))
            if left_mac and right_mac and left_mac != right_mac:
                bits.append(f"{left} and {right} MACs differ ({left_mac} vs {right_mac})")
    return "; ".join(bits)


def apply_source_identity_review(rows: list[dict]) -> int:
    """Keep the merged catalog row, but force Review and block Visio writes."""
    changed = 0
    for row in rows or []:
        detail = source_identity_mismatch(row)
        row["source_identity_mismatch"] = detail
        if not detail:
            continue
        row.pop("_story_locked", None)
        shown = _c(row.get("dnac_ap_name")) or "(blank)"
        nce_name = _c(row.get("NCE_name")) or "(blank)"
        lldp_name = _c(row.get("LLDP_name")) or "(blank)"
        visio_name = _c(row.get("visio_ap_name")) or "(blank)"
        _set_story(
            row,
            STORY_REVIEW_SOURCE_IDENTITY,
            (
                f"{detail}. Same catalog row is kept for review. "
                f"Catalog name shown is {shown}. NCE name is {nce_name}. "
                f"LLDP name is {lldp_name}. Visio name is {visio_name}. "
                "Pairing used the LLDP name when that name matches Visio. "
                "Do not modify Visio until DNAC, NCE, and LLDP agree on MAC, IP, and name."
            ),
        )
        row["bucket"] = STORY_REVIEW_SOURCE_IDENTITY
        row["recommend_visio_ap_name"] = ""
        row["recommend_visio_port"] = ""
        row["visio_fix_ready"] = "no"
        changed += 1
    return changed


def _catalog_names_for_visio(row: dict) -> list[str]:
    names: list[str] = []
    for key in ("dnac_ap_name", "DNAC_name", "NCE_name", "LLDP_name"):
        name = _c(row.get(key))
        if name and name not in names:
            names.append(name)
    return names


def _names_agree_any(left_names: list[str], right_names: list[str]) -> bool:
    for left in left_names:
        for right in right_names:
            if left and right and _source_names_agree(left, right):
                return True
    return False


def apply_same_ip_visio_name_review(rows: list[dict], visio_only: list[dict]) -> int:
    """Same IP is not a pair key. If names differ, keep both rows and block writes.

    Pairing still uses the AP name. When an unpaired catalog IP is already on a
    Visio-only shape and the names do not agree after normalisation, 03 marks
    Review and does not add a second AP or rewrite the IP.
    """
    visio_by_ip: dict[str, list[dict]] = defaultdict(list)
    for vis in visio_only or []:
        ip = normalize_ip(_c(vis.get("visio_ip")))
        if ip:
            visio_by_ip[ip].append(vis)
    changed = 0
    for row in rows or []:
        if _yes(row.get("paired")) or _c(row.get("visio_ap_name")):
            continue
        if _c(row.get("source_identity_mismatch")):
            continue
        bucket = _c(row.get("story_bucket") or row.get("bucket"))
        if bucket.startswith("Review [DNAC/NCE/LLDP identity differs"):
            continue
        if bucket.startswith("Migration") or bucket.startswith("Potential migration"):
            continue
        ip = normalize_ip(_c(row.get("trusted_ip") or row.get("ip")))
        if not ip:
            continue
        hits = visio_by_ip.get(ip) or []
        if not hits:
            continue
        vis_names = [_c(vis.get("visio_ap_name")) for vis in hits if _c(vis.get("visio_ap_name"))]
        if not vis_names:
            continue
        if _names_agree_any(_catalog_names_for_visio(row), vis_names):
            continue
        vis_label = "; ".join(vis_names)
        cat_name = _c(row.get("dnac_ap_name")) or "this catalog AP"
        detail = (
            f"Catalog IP {ip} is already on Visio as {vis_label}. "
            f"The catalog name {cat_name} does not match that Visio name. "
            "Pairing uses the AP name. Same IP does not join the rows, "
            "does not rewrite the IP, and does not add a second AP. "
            "Check the drawing name by hand."
        )
        row.pop("_story_locked", None)
        _set_story(row, STORY_REVIEW_SAME_IP_VISIO_NAME, detail)
        row["bucket"] = STORY_REVIEW_SAME_IP_VISIO_NAME
        row["recommend_visio_ap_name"] = ""
        row["recommend_visio_port"] = ""
        row["visio_fix_ready"] = "no"
        row["same_ip_visio_name"] = vis_label
        for vis in hits:
            vis_name = _c(vis.get("visio_ap_name"))
            if vis_name and vis_name not in vis_names:
                continue
            vis.pop("_story_locked", None)
            _set_story(
                vis,
                STORY_REVIEW_SAME_IP_VISIO_NAME,
                (
                    f"Visio IP {ip} is already on catalog {cat_name}. "
                    f"The drawing name {vis_name or vis_label} does not match that catalog name. "
                    "Do not treat this as a retired Visio-only AP, and do not add a second AP."
                ),
            )
            vis["bucket"] = STORY_REVIEW_SAME_IP_VISIO_NAME
            vis["visio_fix_ready"] = "no"
            vis["same_ip_visio_name"] = cat_name
        changed += 1
    return changed


def apply_shared_visio_ip_tag(rows: list[dict], visio_only: list[dict]) -> int:
    """Tag every Visio shape that shares one drawn IP with another AP name.

    Pairing still uses the AP name. A Pending IP write stays ready when 03
    already planned that write. A Visio-only shape whose IP is already on a
    paired catalog AP with a different name becomes same-IP Review.
    """
    pool = list(rows or []) + list(visio_only or [])
    by_ip: dict[str, list[dict]] = defaultdict(list)
    for row in pool:
        ip = normalize_ip(_c(row.get("visio_ip")))
        name = _c(row.get("visio_ap_name"))
        if ip and name:
            by_ip[ip].append(row)
    changed = 0
    for ip, hits in by_ip.items():
        names = []
        for row in hits:
            name = _c(row.get("visio_ap_name"))
            if name and name not in names:
                names.append(name)
        if len(names) < 2:
            continue
        for row in hits:
            mine = _c(row.get("visio_ap_name"))
            others = [name for name in names if name != mine]
            if not others:
                continue
            other_label = "; ".join(others)
            if not _c(row.get("same_ip_visio_name")):
                row["same_ip_visio_name"] = other_label
            note = (
                f"Visio IP {ip} is also on {other_label}. "
                "Pairing uses the AP name. Same IP does not join the rows."
            )
            detail = _c(row.get("story_detail"))
            if note.casefold() not in detail.casefold():
                row["story_detail"] = f"{detail} {note}".strip() if detail else note
            bucket = _c(row.get("story_bucket") or row.get("bucket"))
            catalog_name = _c(row.get("dnac_ap_name"))
            if (
                not catalog_name
                and bucket in {"", STORY_VISIO_ONLY}
                and not _c(row.get("source_identity_mismatch"))
            ):
                row.pop("_story_locked", None)
                _set_story(row, STORY_REVIEW_SAME_IP_VISIO_NAME, note)
                row["bucket"] = STORY_REVIEW_SAME_IP_VISIO_NAME
                row["visio_fix_ready"] = "no"
            changed += 1
    return changed


def _is_migration_old(bucket: str) -> bool:
    return _c(bucket) in MIGRATION_OLD_BUCKETS


def _is_migration_new(bucket: str) -> bool:
    return _c(bucket) in MIGRATION_NEW_BUCKETS


def _migration_confidence_for_bucket(bucket: str) -> str:
    b = _c(bucket)
    if b in MIGRATION_FIRM_BUCKETS:
        return "firm"
    if b in {STORY_MIGRATION_OLD_POTENTIAL, STORY_MIGRATION_NEW_POTENTIAL}:
        return "potential"
    return ""


def _set_story(row: dict, bucket: str, detail: str, *, partner: str = "", place: str = "", desc_note: str = "") -> None:
    locked_buckets = MIGRATION_ANY_BUCKETS | REVIEW_STORY_BUCKETS
    if row.get("_story_locked") and _c(row.get("story_bucket")) in locked_buckets:
        return
    row["story_bucket"] = bucket
    row["story_detail"] = detail
    row["migration_confidence"] = _migration_confidence_for_bucket(bucket)
    if partner:
        row["migration_with"] = partner
    if place:
        row["place_match"] = place
    if desc_note:
        row["description_note"] = desc_note
    if bucket in locked_buckets:
        row["_story_locked"] = True


def _row_name_key(row: dict) -> str:
    return normalize_name(_c(row.get("dnac_ap_name")))


def _names_equiv(a: str, b: str) -> bool:
    """Match AP names when only path separators differ (_ vs -)."""
    na, nb = normalize_name(a), normalize_name(b)
    if not na or not nb:
        return False
    if na == nb:
        return True
    return na.replace("_", "-") == nb.replace("_", "-")


def _note_enable_lldp_with_migration(rows: list[dict]) -> None:
    for row in rows:
        if _c(row.get("alignment_bucket")) != "ENABLE_LLDP":
            continue
        if "migration" not in _c(row.get("story_bucket")).casefold():
            continue
        detail = _c(row.get("story_detail"))
        tag = "Enable LLDP on the access switch (alongside migration review)."
        if tag.casefold() not in detail.casefold():
            row["story_detail"] = f"{detail} {tag}".strip() if detail else tag


def _partner_row(rows: list[dict], row: dict) -> dict | None:
    target = _c(row.get("migration_with"))
    if not target:
        return None
    candidates = [r for r in rows if _names_equiv(_c(r.get("dnac_ap_name")), target)]
    if not candidates:
        return None
    for cand in candidates:
        if _is_migration_new(_c(cand.get("story_bucket"))):
            return cand
    for cand in candidates:
        if _is_migration_old(_c(cand.get("story_bucket"))):
            return cand
    return candidates[0]


def _pair_place_strong(old: dict, new: dict, *, exact_same_ip: bool) -> tuple[bool, str]:
    """Return whether place evidence is firm enough for 1:1 migration."""
    old_name = _c(old.get("dnac_ap_name"))
    new_name = _c(new.get("dnac_ap_name"))
    hits, _considered, note = place_score(old_name, new_name)
    shared_ip = bool(_row_ips(old) & _row_ips(new))
    ap_a, ap_b = _parts(old_name), _parts(new_name)
    ap_index_ok = _slot_hit(ap_a["ap_num"], ap_b["ap_num"], kind="ap") is True
    if exact_same_ip and normalize_name(old_name) == normalize_name(new_name):
        return True, "same catalog AP name and IP; one record down, one up"
    if exact_same_ip:
        return True, "same catalog AP name and IP on both rows"
    if cisco_huawei_pair(old, new) and shared_ip and ap_index_ok:
        return (
            True,
            "Cisco/Huawei cross-vendor; same site, floor, AP index, and IP",
        )
    if hits >= 5:
        return True, f"place match {note}"
    if hits == 4 and ap_index_ok and shared_ip and not description_note(old_name, new_name):
        return True, f"place match {note}; same IP; AP index matches"
    reasons: list[str] = []
    if hits < 5:
        reasons.append(f"place only {note}")
    if not ap_index_ok:
        reasons.append("AP index differs")
    if not shared_ip and not cisco_huawei_pair(old, new):
        reasons.append("no shared IP")
    if description_note(old_name, new_name):
        reasons.append("description may be typo or a different room")
    return False, "; ".join(reasons) or "needs human confirmation"


def _classify_migration_pair(
    old: dict,
    new: dict,
    *,
    place: str,
    desc_note: str,
    exact_same_ip: bool,
    same_src: bool,
) -> tuple[str, str, str, str]:
    """Pick old/new story buckets and details (firm vs potential)."""
    shared_ip = bool(_row_ips(old) & _row_ips(new))
    name_match = _migration_ap_names_match_100(old, new)
    if name_match and shared_ip:
        strong = True
        why = "same catalog AP name and shared IP; one record down, one up"
        if same_src:
            why += " (same-source duplicate — different MAC or identity split)"
    else:
        strong = False
        _pot_ok, pot_why = _migration_potential_pair_ok(old, new)
        if pot_why:
            why = pot_why
        else:
            _strong_place, place_why = _pair_place_strong(old, new, exact_same_ip=exact_same_ip)
            why = place_why if place_why else place
        if desc_note:
            why = f"{why}; {desc_note}".strip("; ")

    partner_new = _c(new.get("dnac_ap_name"))
    partner_old = _c(old.get("dnac_ap_name"))
    if strong:
        return (
            STORY_MIGRATION_OLD,
            STORY_MIGRATION_NEW,
            f"Firm migration (old): controller down. {why}. "
            "Decommission or remove the old record from Visio when the new AP is verified.",
            f"Firm migration (new): controller up. Twin: {partner_old}. {why}. "
            "Use this row for Visio name, IP, and port.",
        )
    return (
        STORY_MIGRATION_OLD_POTENTIAL,
        STORY_MIGRATION_NEW_POTENTIAL,
        f"Potential migration (old): {why}. Confirm the live twin before decom.",
        f"Potential migration (new): twin candidate {partner_old}. {why}. Confirm before Visio edits.",
    )


def _downgrade_migration(row: dict, *, reason: str) -> None:
    bucket = _c(row.get("story_bucket"))
    detail = _c(row.get("story_detail"))
    if bucket == STORY_MIGRATION_OLD:
        row["story_bucket"] = STORY_MIGRATION_OLD_POTENTIAL
    elif bucket == STORY_MIGRATION_NEW:
        row["story_bucket"] = STORY_MIGRATION_NEW_POTENTIAL
    else:
        return
    row["migration_confidence"] = "potential"
    if reason and reason.casefold() not in detail.casefold():
        row["story_detail"] = f"{detail} Not firm: {reason}.".strip()


def _migration_news_for_old(rows: list[dict], old_key: str) -> list[dict]:
    key = normalize_name(old_key)
    if not key:
        return []
    out: list[dict] = []
    for row in rows:
        if not _is_migration_new(_c(row.get("story_bucket"))):
            continue
        if normalize_name(_c(row.get("migration_with"))) == key:
            out.append(row)
    return out


def _migration_pair_rank(old: dict, new: dict) -> tuple:
    """Lower rank = stronger 1:1 replacement twin."""
    shared_ip = bool(_row_ips(old) & _row_ips(new))
    exact_same_ip = _names_exact(old, new) and shared_ip
    strong, _ = _pair_place_strong(old, new, exact_same_ip=exact_same_ip)
    hits, _, _ = place_score(
        _c(old.get("dnac_ap_name")),
        _c(new.get("dnac_ap_name")),
    )
    firm_new = 0 if _c(new.get("story_bucket")) in MIGRATION_FIRM_BUCKETS else 1
    firm_old = 0 if _c(old.get("story_bucket")) in MIGRATION_FIRM_BUCKETS else 1
    return (
        firm_old,
        firm_new,
        0 if strong else 1,
        0 if shared_ip else 1,
        -hits,
    )


def _demote_extra_migration_new(
    row: dict,
    *,
    old: dict | None,
    winner: dict,
) -> None:
    """Second (or later) live AP for the same down old — net-new, not migration new."""
    row.pop("_story_locked", None)
    row["migration_confidence"] = ""
    old_name = _c((old or {}).get("dnac_ap_name")) or _c(winner.get("migration_with"))
    twin = _c(winner.get("dnac_ap_name"))
    detail = (
        f"Extra live AP at the same place as migration twin {twin} "
        f"(replacement for {old_name}). Not a second migration new."
    )
    row["migration_with"] = ""
    row["place_match"] = _c(row.get("place_match"))
    paired = bool(row.get("paired")) or bool(_c(row.get("visio_ap_name")))
    if paired:
        _set_story(
            row,
            STORY_REVIEW,
            f"{detail} Paired on Visio — confirm rename/add, do not treat as migration new.",
        )
    elif row_up_down(row) == "up":
        _set_story(
            row,
            STORY_ACTIVE,
            f"{detail} Reachable and not on Visio (or unpaired). Add this AP.",
        )
    else:
        _set_story(row, STORY_REVIEW, detail)


def _resolve_migration_one_to_one(rows: list[dict]) -> None:
    """One down old → at most one migration new; extras become Active add / Review."""
    old_by_key: dict[str, dict] = {}
    for row in rows:
        if _is_migration_old(_c(row.get("story_bucket"))):
            old_by_key[_row_name_key(row)] = row

    by_old: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        if not _is_migration_new(_c(row.get("story_bucket"))):
            continue
        partner = normalize_name(_c(row.get("migration_with")))
        if partner:
            by_old[partner].append(row)

    for old_key, news in by_old.items():
        if len(news) <= 1:
            old = old_by_key.get(old_key)
            if old and news:
                only = news[0]
                if normalize_name(_c(old.get("migration_with"))) != _row_name_key(only):
                    old["migration_with"] = _c(only.get("dnac_ap_name"))
            continue
        old = old_by_key.get(old_key)
        news.sort(key=lambda n: _migration_pair_rank(old or {}, n))
        keep = news[0]
        if old:
            keep_ob, keep_nb, d_old, d_new = _classify_migration_pair(
                old,
                keep,
                place=_c(old.get("place_match")) or _c(keep.get("place_match")),
                desc_note=_c(old.get("description_note")),
                exact_same_ip=_names_exact(old, keep) and bool(_row_ips(old) & _row_ips(keep)),
                same_src=_same_source_dup(old, keep),
            )
            _set_story(
                old,
                keep_ob,
                d_old,
                partner=_c(keep.get("dnac_ap_name")),
                place=_c(old.get("place_match")),
                desc_note=_c(old.get("description_note")),
            )
            _set_story(
                keep,
                keep_nb,
                d_new,
                partner=_c(old.get("dnac_ap_name")),
                place=_c(keep.get("place_match")),
                desc_note=_c(keep.get("description_note")),
            )
        for extra in news[1:]:
            _demote_extra_migration_new(extra, old=old, winner=keep)


def _finalize_migration_pairs(rows: list[dict]) -> None:
    """Demote firm migration when the pair is not mutual or is ambiguous."""
    for row in rows:
        if _c(row.get("story_bucket")) in MIGRATION_ANY_BUCKETS:
            row.setdefault(
                "migration_confidence",
                _migration_confidence_for_bucket(_c(row.get("story_bucket"))),
            )
        else:
            row.setdefault("migration_confidence", "")

    claims: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        if not _is_migration_old(_c(row.get("story_bucket"))):
            continue
        key = normalize_name(_c(row.get("migration_with")))
        if key:
            claims[key].append(row)

    duplicate_partners = {k for k, lst in claims.items() if len(lst) > 1}

    for row in rows:
        bucket = _c(row.get("story_bucket"))
        if bucket not in MIGRATION_FIRM_BUCKETS and bucket not in {
            STORY_MIGRATION_OLD_POTENTIAL,
            STORY_MIGRATION_NEW_POTENTIAL,
        }:
            continue
        if bucket in {STORY_MIGRATION_SAME_ROW, STORY_MIGRATION_BOTH_OFFLINE}:
            continue
        partner = _partner_row(rows, row)
        me = _row_name_key(row)
        partner_key = normalize_name(_c(row.get("migration_with")))
        if not partner:
            if bucket in MIGRATION_FIRM_BUCKETS:
                _downgrade_migration(row, reason="live twin not found in catalog")
            continue
        back = _c(partner.get("migration_with"))
        if not _names_equiv(back, me):
            if bucket in MIGRATION_FIRM_BUCKETS:
                _downgrade_migration(row, reason="migration_with is not mutual")
            if _c(partner.get("story_bucket")) in MIGRATION_FIRM_BUCKETS:
                _downgrade_migration(partner, reason="migration_with is not mutual")
        if partner_key in duplicate_partners and _is_migration_old(bucket):
            if bucket in MIGRATION_FIRM_BUCKETS:
                _downgrade_migration(
                    row,
                    reason=f"more than one down AP points at {row.get('migration_with')}",
                )


def _place_bucket_key(name: str) -> tuple[str, str, str] | None:
    """Group key: alias-normalized site, normalized floor, AP index without leading zeros.

    Does not fuzzy-merge similar site names, so groups stay one AP index on one floor.
    """
    parts = _parts(name)
    if not (parts["site"] and parts["floor"] and parts["ap_num"]):
        return None
    from compare_core import B

    site = B._site_key(parts["site"])
    floor = B._norm_token(parts["floor"])
    ap = parts["ap_num"].lstrip("0") or "0"
    if not (site and floor and ap):
        return None
    return (site, floor, ap)


def _pair_buckets(rows: list[dict]) -> list[list[dict]]:
    """Candidate groups: same IP, or same site+floor+AP index. Avoid full N×N."""
    by_ip: dict[str, list[dict]] = defaultdict(list)
    by_place: dict[tuple[str, str, str], list[dict]] = defaultdict(list)
    for row in rows:
        for ip in _row_ips(row):
            by_ip[ip].append(row)
        key = _place_bucket_key(_c(row.get("dnac_ap_name")))
        if key:
            by_place[key].append(row)
    groups: list[list[dict]] = []
    seen: set[frozenset[int]] = set()
    for group in list(by_ip.values()) + list(by_place.values()):
        uniq = []
        ids = []
        for row in group:
            if id(row) in ids:
                continue
            ids.append(id(row))
            uniq.append(row)
        if len(uniq) < 2:
            continue
        key = frozenset(ids)
        if key in seen:
            continue
        seen.add(key)
        groups.append(uniq)
    return groups


def _apply_pairs(rows: list[dict]) -> None:
    for group in _pair_buckets(rows):
        n = len(group)
        for i in range(n):
            for j in range(i + 1, n):
                left, right = group[i], group[j]
                lu, ru = row_up_down(left), row_up_down(right)
                if (
                    lu == "down"
                    and ru == "down"
                    and _migration_ap_names_match_100(left, right)
                    and _cross_vendor_controller_pair(left, right)
                ):
                    if _c(left.get("story_bucket")) in MIGRATION_ANY_BUCKETS or _c(
                        right.get("story_bucket")
                    ) in MIGRATION_ANY_BUCKETS:
                        continue
                    ip_note = ""
                    if not (_row_ips(left) & _row_ips(right)):
                        ip_note = " Controller IPs differ in export."
                    detail = (
                        "Same AP name on Cisco (DNAC) and Huawei (NCE); both unreachable."
                        f"{ip_note} Cross-vendor migration (both sources offline) — "
                        "confirm on-site before Visio decom or rename."
                    )
                    lname = _c(left.get("dnac_ap_name"))
                    rname = _c(right.get("dnac_ap_name"))
                    place = "same AP name; both sources down"
                    _set_story(
                        left,
                        STORY_MIGRATION_BOTH_OFFLINE,
                        detail,
                        partner=rname,
                        place=place,
                    )
                    _set_story(
                        right,
                        STORY_MIGRATION_BOTH_OFFLINE,
                        detail,
                        partner=lname,
                        place=place,
                    )
                    continue
                ok, place, desc_note = should_pair(left, right)
                shared_ip = bool(_row_ips(left) & _row_ips(right))
                # Strict place identity when the IP changed. Computed only when
                # there is no shared IP, and only inside an already-small group.
                ip_class = "" if shared_ip else _strict_ip_change_class(left, right)
                if shared_ip:
                    if not ok:
                        continue
                elif _migration_ap_names_match_100(left, right) and ok:
                    pass
                elif ip_class == "firm":
                    pass
                elif ip_class == "potential":
                    if not _has_lldp_and_controller([left, right]):
                        continue
                else:
                    continue
                if (
                    not shared_ip
                    and not _migration_ap_names_match_100(left, right)
                    and ip_class != "firm"
                    and not _has_lldp_and_controller([left, right])
                ):
                    continue
                lname = _c(left.get("dnac_ap_name"))
                rname = _c(right.get("dnac_ap_name"))
                exact_same_ip = _names_exact(left, right) and shared_ip
                same_src = _same_source_dup(left, right)
                if {lu, ru} == {"up", "down"}:
                    old = left if lu == "down" else right
                    new = right if old is left else left
                    mac_ok, _ = _replacement_mac_evidence(old, new)
                    if not mac_ok:
                        continue
                    shared_ip_ud = bool(_row_ips(old) & _row_ips(new))
                    firm_pair = _migration_ap_names_match_100(old, new) and shared_ip_ud
                    if not firm_pair:
                        pot_ok, _ = _migration_potential_pair_ok(old, new)
                        if not pot_ok:
                            continue
                    old_key = _row_name_key(old)
                    new_key = _row_name_key(new)
                    existing = _migration_news_for_old(rows, old_key)
                    if existing:
                        taken = {_row_name_key(r) for r in existing}
                        if new_key not in taken:
                            continue
                    if _is_migration_old(_c(old.get("story_bucket"))):
                        locked_new = normalize_name(_c(old.get("migration_with")))
                        if locked_new and locked_new != new_key:
                            continue
                    ob, nb, detail_old, detail_new = _classify_migration_pair(
                        old,
                        new,
                        place=place,
                        desc_note=desc_note,
                        exact_same_ip=exact_same_ip,
                        same_src=same_src,
                    )
                    if ip_class == "firm" and not shared_ip:
                        extra = " IP changed; every place slot matches exactly."
                        detail_old = f"{detail_old}{extra}"
                        detail_new = f"{detail_new}{extra}"
                    _set_story(
                        old,
                        ob,
                        detail_old,
                        partner=_c(new.get("dnac_ap_name")),
                        place=place,
                        desc_note=desc_note,
                    )
                    if not new.get("story_bucket") or _c(new.get("story_bucket")) not in MIGRATION_ANY_BUCKETS:
                        _set_story(
                            new,
                            nb,
                            detail_new,
                            partner=_c(old.get("dnac_ap_name")),
                            place=place,
                            desc_note=desc_note,
                        )
                elif lu == "up" and ru == "up":
                    # A description near-typo with no shared IP is not "both up conflict".
                    if ip_class == "potential":
                        continue
                    detail = (
                        "Both records are up with the same IP or the same place. "
                        "Not a migration. Needs a person."
                    )
                    if "IP conflict" in place or not (_row_ips(left) & _row_ips(right)):
                        detail = (
                            "Possible migration but both sides are up, or the IP differs "
                            "while the place is close. Not auto-classified as old/new."
                        )
                    _set_story(left, STORY_BOTH_UP, detail, partner=rname, place=place, desc_note=desc_note)
                    _set_story(right, STORY_BOTH_UP, detail, partner=lname, place=place, desc_note=desc_note)


def _apply_both_offline_same_row(row: dict) -> None:
    if row.get("_story_locked") or row.get("story_bucket"):
        return
    if not _row_dual_stack_unreachable(row):
        return
    name = _c(row.get("dnac_ap_name"))
    detail = (
        f"Same AP name {name!r}: DNAC and NCE both unreachable on one catalog row. "
        "Cross-vendor migration (both sources offline) — confirm live hardware before Visio."
    )
    _set_story(row, STORY_MIGRATION_BOTH_OFFLINE, detail)


def _apply_same_row_migration(row: dict) -> None:
    if row.get("_story_locked"):
        return
    dnac_down = _side_state(row, "DNAC") == "down"
    nce_up = _side_state(row, "NCE") == "up"
    lldp_up = _side_state(row, "LLDP") in {"up", ""}
    if _yes(row.get("in_DNAC")) and _yes(row.get("in_NCE")) and dnac_down and nce_up and (
        _yes(row.get("in_LLDP")) or lldp_up
    ):
        _set_story(
            row,
            STORY_MIGRATION_SAME_ROW,
            "Firm migration: one catalog row — DNAC down, NCE up, LLDP present. "
            "DNAC is the old side; NCE is the new side for Visio.",
        )


def _no_similar_peer(row: dict, rows: list[dict]) -> bool:
    me = id(row)
    name = _c(row.get("dnac_ap_name"))
    ips = _row_ips(row)
    for other in rows:
        if id(other) == me:
            continue
        if ips and ips & _row_ips(other):
            return False
        if name and nearly_same(name, _c(other.get("dnac_ap_name"))):
            return False
        if cisco_huawei_pair(row, other):
            return False
    return True


def _append_missing_icon_review(row: dict) -> None:
    """Keep the real action (Enable LLDP, Aligned, …) and add a layout note.

    Only when this drawing row has no AP image under the name. The row still
    lands on the original sheet because story_bucket is unchanged.
    """
    from align_worklist import _missing_ap_icon

    if not _missing_ap_icon(row):
        return
    primary = _c(row.get("story_bucket")) or _c(row.get("bucket")) or STORY_REVIEW
    if primary.startswith(STORY_REVIEW_LAYOUT) or f"; {STORY_REVIEW_LAYOUT}" in primary:
        row["bucket"] = primary
        return
    # Drop a previous suffix so a later pass does not stack it twice.
    if "; " in primary and STORY_REVIEW_LAYOUT in primary:
        primary = primary.split("; ", 1)[0]
    row["story_bucket"] = primary
    row["bucket"] = f"{primary}; {STORY_REVIEW_LAYOUT}"
    note = (
        "That action still applies. This Visio name also has no AP icon "
        "(no clickable image under the name). Redraw the stack: AP name, IP, then the AP icon."
    )
    detail = _c(row.get("story_detail"))
    if "no AP icon" not in detail.casefold():
        row["story_detail"] = f"{detail} {note}".strip() if detail else note


def _story_from_alignment(row: dict) -> tuple[str, str] | None:
    """Map technical alignment_bucket to a tagged Review bucket (plain Review = leftovers)."""
    align = _c(row.get("alignment_bucket"))
    human = _c(row.get("human_action")) or _c(row.get("recommended_action"))
    static = {
        "SOURCE_CONFLICT_REVIEW": STORY_REVIEW_SOURCE_CONFLICT,
        "MAC_CONFLICT_REVIEW": STORY_REVIEW_MAC_CONFLICT,
        "MANUAL_PORT_ON_VISIO": STORY_REVIEW_MANUAL_PORT,
        "IDENTITY_SPLIT_REVIEW": STORY_REVIEW_IDENTITY_SPLIT,
        "SAME_SOURCE_DUP_REVIEW": STORY_REVIEW_SAME_SOURCE_DUP,
        "SAME_IP_CROSS_NAME_REVIEW": STORY_REVIEW_SAME_IP_CROSS,
        "SOFT_VISIO_PORT_REVIEW": STORY_SOFT_VISIO_PORT,
        "REACH_SPLIT_REVIEW": STORY_REVIEW_STATUS_SPLIT,
        "VISIO_LAYOUT_REVIEW": STORY_REVIEW_LAYOUT,
        "VISIO_IP_VERIFY": STORY_VISIO_IP_VERIFY,
    }
    if align in static:
        return static[align], human or align
    return None


def _reach_split_detail(row: dict, *, on_visio: bool = False) -> str:
    rs = _c(row.get("reach_split"))
    detail = (
        f"Controller status contradicts ({rs}). "
        "Sources disagree on up/down — confirm on-site."
    )
    if on_visio:
        detail += " AP is on Visio; do not assume decom/unreachable from DNAC alone."
    else:
        detail += " Do not treat as dead until confirmed."
    ha = _c(row.get("human_action"))
    if ha and "contradicts" not in ha.casefold():
        detail = f"{detail} {ha}"
    return detail


def _apply_reach_split_story(row: dict, *, on_visio: bool = False) -> None:
    if not _c(row.get("reach_split")):
        return
    align = _c(row.get("alignment_bucket"))
    if align in {"", "REACH_SPLIT_REVIEW"}:
        row["alignment_bucket"] = "REACH_SPLIT_REVIEW"
    _set_story(row, STORY_REVIEW_STATUS_SPLIT, _reach_split_detail(row, on_visio=on_visio))


def _fallback_story(row: dict, rows: list[dict] | None = None) -> None:
    if row.get("story_bucket"):
        return
    if _c(row.get("reach_split")):
        on_visio = bool(row.get("paired")) or bool(_c(row.get("visio_ap_name")))
        _apply_reach_split_story(row, on_visio=on_visio)
        return
    bucket = _c(row.get("alignment_bucket"))
    paired = bool(row.get("paired"))
    state = row_up_down(row)
    if bucket == "ENABLE_LLDP" or (
        state == "up" and not paired and not _c(row.get("dnac_port")) and not _c(row.get("LLDP_uplink"))
    ):
        if bucket == "ENABLE_LLDP":
            _set_story(row, STORY_ENABLE_LLDP, _c(row.get("human_action")) or "Enable LLDP on the access switch.")
            return
    if state == "down" and not paired:
        if _c(row.get("reach_split")):
            row["alignment_bucket"] = "REACH_SPLIT_REVIEW"
            _set_story(
                row,
                STORY_REVIEW_STATUS_SPLIT,
                (
                    f"Controller status contradicts ({row['reach_split']}). "
                    "One source says up while another says down. "
                    "Do not treat as dead until confirmed."
                ),
            )
        else:
            _set_story(
                row,
                STORY_DEAD,
                "Unreachable in catalog and not on Visio. Do not add.",
            )
        return
    if state == "down" and paired:
        _set_story(
            row,
            STORY_CHECK_TAG,
            (
                "Unreachable and still drawn. Check the Visio label for decom or unreachable "
                "(under maintenance is optional)."
            ),
        )
        return
    name_soft = _yes(row.get("soft_hint"))
    port_soft = (
        _c(row.get("visio_soft_port_link")) == "yes" and not _c(row.get("visio_port"))
    )
    if name_soft and port_soft:
        cand = _c(row.get("visio_port_candidate"))
        vis = _c(row.get("visio_ap_name"))
        why = _c(row.get("soft_port_reason")) or "geometry not certified on drawing"
        _set_story(
            row,
            STORY_SOFT_NAME_AND_PORT,
            (
                f"Catalog name pairs to suggested Visio name {vis!r}. Drawing may show port "
                f"{cand!r} but geometry is not certified ({why}). Confirm both on the drawing, "
                "or re-run with --soft to trust soft ports in compare."
            ),
        )
        return
    if name_soft:
        vis = _c(row.get("visio_ap_name") or row.get("nearest_visio_ap_name"))
        path = _c(row.get("soft_path")) or "?"
        _set_story(
            row,
            STORY_SOFT_NAME_PAIR,
            (
                f"Soft name pair (Path {path}): catalog {_c(row.get('dnac_ap_name'))!r} "
                f"↔ suggested Visio name {vis!r}. The AP IP matches. "
                "Phase 1 plans the Visio text change. "
                "Phase 2 writes it when soft is true."
            ),
        )
        return
    if port_soft:
        cand = _c(row.get("visio_port_candidate"))
        why = _c(row.get("soft_port_reason")) or "geometry not certified on drawing"
        _set_story(
            row,
            STORY_SOFT_VISIO_PORT,
            (
                f"Visio may show port {cand} for this AP, but the link is not certified. "
                f"{why}. Confirm on the drawing, or re-run the pipeline with --soft to "
                "use this port in compare."
            ),
        )
        return
    if state == "up" and not paired:
        nce_live = _yes(row.get("in_NCE")) and _side_state(row, "NCE") == "up"
        peer_ok = _no_similar_peer(row, rows or [])
        extra = (
            " Not a migration twin (no similar peer). Check Visio for a wrong name before adding."
            if nce_live and peer_ok
            else ""
        )
        _set_story(
            row,
            STORY_ACTIVE,
            f"Reachable in catalog and not on Visio. Add this AP.{extra}".strip(),
        )
        return
    if bucket == "VISIO_LAYOUT_REVIEW":
        _set_story(
            row,
            STORY_REVIEW_LAYOUT,
            _c(row.get("human_action"))
            or (
                "This AP is on the Visio drawing and the catalog name, port, and IP agree, "
                "but the drawing has no AP icon. Redraw the stack (name, then IP, then icon). "
                "Do not treat this as a finished Visio record."
            ),
        )
        return
    if bucket in {"ALIGNED", "SWITCH_DIFF_REVIEW"}:
        _set_story(row, STORY_ALIGNED, _c(row.get("human_action")) or "Visio matches this catalog AP.")
        return
    if bucket == "VISIO_ONLY_REVIEW":
        _set_story(row, STORY_VISIO_ONLY, _c(row.get("human_action")) or "On Visio only.")
        return
    mapped = _story_from_alignment(row)
    if mapped:
        story_bucket, detail = mapped
        _set_story(row, story_bucket, detail)
        return
    _set_story(
        row,
        STORY_REVIEW,
        _c(row.get("human_action"))
        or "Leftover review — see alignment_bucket, human_action, and compare match fields.",
    )


def _mark_pending_visio_edit(rows: list[dict]) -> None:
    """AUTO_EDIT_READY: replace Review; keep any other story and add the pending note."""
    for row in rows:
        if _c(row.get("alignment_bucket")) != "AUTO_EDIT_READY":
            continue
        detail = _c(row.get("story_detail"))
        story = _c(row.get("story_bucket"))
        if "migration" in story.casefold():
            continue
        if story.startswith("Review [") or story == STORY_REVIEW:
            if story != STORY_REVIEW:
                continue
        if story == STORY_REVIEW:
            row["story_bucket"] = STORY_PENDING_VISIO
            row["story_detail"] = detail or STORY_PENDING_VISIO
            continue
        if STORY_PENDING_VISIO.casefold() in detail.casefold():
            continue
        row["story_detail"] = f"{detail} {STORY_PENDING_VISIO}.".strip() if detail else STORY_PENDING_VISIO


def _migration_siblings_on_shared_ip(row: dict, rows: list[dict]) -> list[dict]:
    ips = _row_ips(row)
    if not ips:
        return []
    out: list[dict] = []
    for other in rows:
        if other is row:
            continue
        if not (_row_ips(other) & ips):
            continue
        if _c(other.get("story_bucket")) not in MIGRATION_ANY_BUCKETS:
            continue
        out.append(other)
    return out


def _apply_shared_ip_migration_live_review(rows: list[dict]) -> None:
    """Re-label misleading BOTH_UP when migration already covers other rows on this IP."""
    for row in rows:
        if _c(row.get("story_bucket")) != STORY_BOTH_UP:
            continue
        if row_up_down(row) != "up":
            continue
        migration_sibs = _migration_siblings_on_shared_ip(row, rows)
        if not migration_sibs:
            continue
        self_key = normalize_name(_c(row.get("dnac_ap_name")))
        if self_key and all(
            normalize_name(_c(s.get("dnac_ap_name"))) == self_key for s in migration_sibs
        ):
            continue
        shared = ", ".join(sorted(_row_ips(row))[:2])
        sib_lines = [
            f"{_c(s.get('dnac_ap_name'))} ({_c(s.get('story_bucket'))})"
            for s in migration_sibs
        ]
        detail = (
            f"Shared IP {shared}: other catalog row(s) on this IP are in migration review "
            f"({'; '.join(sib_lines)}). This row is up with a different catalog name — "
            "not a generic \"two APs both up\" case. Likely replacement or rename during "
            "controller migration (e.g. Cisco DNAC/LLDP vs Huawei NCE); confirm which name "
            "is on the live AP before Visio edits. Use Potential migration tabs for down "
            "or stale twins on the same IP."
        )
        if "mixed export days" in _build_compare_flags(row).casefold():
            detail += (
                " Mixed export days: LLDP may be older than DNAC/NCE — stale wire names "
                "are possible."
            )
        row.pop("_story_locked", None)
        _set_story(
            row,
            STORY_SHARED_IP_MIGRATION_LIVE,
            detail,
            partner="; ".join(_c(s.get("dnac_ap_name")) for s in migration_sibs[:3]),
            place="same IP; migration on sibling row(s)",
        )


def _apply_new_vs_dead(rows: list[dict]) -> None:
    for row in rows:
        if row.get("_story_locked") or row.get("story_bucket"):
            continue
        state = row_up_down(row)
        dnac_dead = _yes(row.get("in_DNAC")) and not _yes(row.get("in_NCE")) and _side_state(row, "DNAC") == "down"
        if dnac_dead and _no_similar_peer(row, rows):
            visio = bool(row.get("paired")) or bool(_c(row.get("visio_ap_name")))
            if visio and _c(row.get("reach_split")):
                _apply_reach_split_story(row, on_visio=True)
            elif visio:
                _set_story(
                    row,
                    STORY_CHECK_TAG,
                    (
                        "DNAC-only unreachable with no live twin. Still on Visio — "
                        "expect a decom or unreachable tag."
                    ),
                )
            elif _c(row.get("reach_split")):
                _apply_reach_split_story(row, on_visio=False)
            else:
                _set_story(
                    row,
                    STORY_DEAD,
                    "DNAC-only unreachable with no live twin and no similar name. Dead AP. Do not add.",
                )


def apply_visio_delta(rows: list[dict], prior_names: set[str], current_names: set[str]) -> list[dict]:
    delta_rows: list[dict] = []
    prior_n = {normalize_name(n) for n in prior_names if n}
    current_n = {normalize_name(n) for n in current_names if n}
    if not prior_n:
        for row in rows:
            row.setdefault("visio_inventory_delta", "")
        return delta_rows
    for row in rows:
        name = _c(row.get("visio_ap_name") or row.get("dnac_ap_name") or row.get("nearest_visio_ap_name"))
        key = normalize_name(name)
        if not key:
            row["visio_inventory_delta"] = ""
            continue
        if key in current_n and key not in prior_n:
            row["visio_inventory_delta"] = "Prior Visio version did not have this AP"
        elif key in prior_n and key not in current_n:
            row["visio_inventory_delta"] = "Prior Visio version had this AP, current version does not"
        else:
            row["visio_inventory_delta"] = ""
    for name in sorted(prior_names):
        key = normalize_name(name)
        if key and key not in current_n:
            delta_rows.append(
                {
                    "story_bucket": "Visio inventory delta",
                    "visio_inventory_delta": "Prior Visio version had this AP, current version does not",
                    "visio_ap_name": name,
                    "dnac_ap_name": "",
                }
            )
    for name in sorted(current_names):
        key = normalize_name(name)
        if key and key not in prior_n:
            delta_rows.append(
                {
                    "story_bucket": "Visio inventory delta",
                    "visio_inventory_delta": "Prior Visio version did not have this AP",
                    "visio_ap_name": name,
                    "dnac_ap_name": "",
                }
            )
    return delta_rows


def load_visio_snapshot(results_dir: Path) -> set[str]:
    path = results_dir / SNAPSHOT_NAME
    if not path.is_file():
        return set()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return set()
    return { _c(n) for n in (data.get("names") or []) if _c(n) }


def save_visio_snapshot(results_dir: Path, names: set[str]) -> Path:
    path = results_dir / SNAPSHOT_NAME
    payload = {
        "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "names": sorted(names),
    }
    path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return path


def record_root(fast_root: Path) -> Path:
    return Path(fast_root) / RECORD_DIR_NAME


def _record_stamp_dirs(fast_root: Path) -> list[Path]:
    root = record_root(fast_root)
    if not root.is_dir():
        return []
    found: list[Path] = []
    for day in root.iterdir():
        if not day.is_dir():
            continue
        for stamp in day.iterdir():
            if stamp.is_dir() and (stamp / "stamp.txt").is_file():
                found.append(stamp)
    return sorted(found, key=lambda p: p.stat().st_mtime)


def latest_record_folder(fast_root: Path) -> Path | None:
    stamps = _record_stamp_dirs(fast_root)
    return stamps[-1] if stamps else None


def _prior_run_label(folder: Path) -> str:
    stamp = folder / "stamp.txt"
    if stamp.is_file():
        lines = stamp.read_text(encoding="utf-8").splitlines()
        if len(lines) >= 2:
            return f"{lines[1]} ({folder.name})"
    return folder.as_posix()


def _compare_row_key(row: dict) -> str:
    """Stable per catalog identity — not dnac name alone (migration old/new share names)."""
    dnac = normalize_name(_c(row.get("dnac_ap_name")))
    visio = normalize_name(
        _c(row.get("visio_ap_name") or row.get("nearest_visio_ap_name"))
    )
    final_row = _c(row.get("final_row"))
    if final_row and dnac:
        return f"{dnac}#r{final_row}"
    if not dnac:
        dnac = visio
    if not dnac:
        return ""
    reach = classify_reach_state(_status_text(row)) or "unknown"
    if visio:
        if visio != dnac:
            return f"{dnac}|v:{visio}"
        return f"{dnac}|v:{visio}|{reach}"
    return f"{dnac}|{reach}"


def _status_delta(prior: dict, row: dict) -> str:
    """Reachability wording changes (Reachable vs Up) are not real controller changes."""
    old = _status_text(prior)
    new = _status_text(row)
    if old == new:
        return ""
    if (
        classify_reach_state(old) == classify_reach_state(new)
        and classify_reach_state(new) != "unknown"
    ):
        return ""
    return _diff_field("status", old, new)


def _status_text(row: dict) -> str:
    return _c(row.get("controller_status")) or _c(row.get("reachability"))


def _diff_field(label: str, old: str, new: str) -> str:
    old, new = _c(old), _c(new)
    if old == new:
        return ""
    if not old and new:
        return f"{label}: (none) -> {new}"
    if old and not new:
        return f"{label}: {old} -> (none)"
    return f"{label}: {old} -> {new}"


def _read_prior_index_from_workbook(xlsx: Path) -> dict[str, dict]:
    """Load All APs rows from a saved 03 workbook (grouped or legacy headers)."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        return {}
    try:
        from visio_fix_03 import _header_row_for_03_sheet
    except ImportError:
        _header_row_for_03_sheet = None  # type: ignore
    try:
        wb = load_workbook(xlsx, read_only=True, data_only=True)
    except OSError:
        return {}
    ws = wb["All APs"] if "All APs" in wb.sheetnames else None
    if ws is None and "All results" in wb.sheetnames:
        ws = wb["All results"]
    if ws is None:
        wb.close()
        return {}
    header_row = (
        _header_row_for_03_sheet(ws)
        if _header_row_for_03_sheet
        else (3 if ws.title == "All results" else 1)
    )
    rows_iter = ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True)
    hdr = [_c(c) for c in next(rows_iter)]
    idx = {h: i for i, h in enumerate(hdr) if h}

    def cell(row: tuple, name: str) -> str:
        i = idx.get(name)
        if i is None or i >= len(row):
            return ""
        return _c(row[i])

    track = (
        "controller_status",
        "reachability",
        "dnac_ap_name",
        "visio_ap_name",
        "trusted_ip",
        "visio_ip",
        "dnac_port",
        "visio_port",
        "story_bucket",
        "bucket",
        "final_row",
    )
    index: dict[str, dict] = {}
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or not any(row):
            continue
        rec = {name: cell(row, name) for name in track}
        if not rec.get("story_bucket"):
            rec["story_bucket"] = rec.get("bucket") or ""
        key = _compare_row_key(rec)
        if not key:
            continue
        index[key] = rec
    wb.close()
    return index


def load_prior_compare_index(fast_root: Path) -> tuple[str, dict[str, dict]]:
    """Latest Record/03 All APs snapshot (newest stamp with a readable index)."""
    stamps = _record_stamp_dirs(fast_root)
    if not stamps:
        return "", {}
    for folder in reversed(stamps):
        xlsx = folder / "03_Catalog_vs_Visio_Compare.xlsx"
        if not xlsx.is_file():
            continue
        index = _read_prior_index_from_workbook(xlsx)
        if index:
            return _prior_run_label(folder), index
    folder = stamps[-1]
    xlsx = folder / "03_Catalog_vs_Visio_Compare.xlsx"
    label = _prior_run_label(folder)
    if xlsx.is_file():
        return label, _read_prior_index_from_workbook(xlsx)
    return label, {}


def apply_catalog_run_delta(result: dict, fast_root: Path | None) -> list[dict]:
    """Set delta_* columns vs latest Record/03 compare; return changed/removed rows."""
    if not fast_root:
        return []
    prior_at, prior_index = load_prior_compare_index(fast_root)
    result["prior_run_at"] = prior_at
    rows = list(result.get("all_results") or [])
    if not prior_index:
        for row in rows:
            for col in CATALOG_DELTA_COLS:
                row[col] = ""
        result["catalog_delta_counts"] = {}
        result["catalog_delta_rows"] = []
        return []
    current_keys: set[str] = set()
    changed_detail: list[dict] = []

    for row in rows:
        for col in CATALOG_DELTA_COLS:
            row.setdefault(col, "")
        row["prior_run_at"] = prior_at
        key = _compare_row_key(row)
        if not key:
            row["catalog_delta"] = ""
            continue
        current_keys.add(key)
        prior = prior_index.get(key)
        if not prior:
            row["catalog_delta"] = "New since prior run"
            changed_detail.append(
                {
                    **{k: row.get(k, "") for k in ("dnac_ap_name", "visio_ap_name", "story_bucket")},
                    "prior_run_at": prior_at,
                    "catalog_delta": row["catalog_delta"],
                    "delta_status": "",
                    "delta_ap_name": _c(row.get("dnac_ap_name")),
                    "delta_ip": _c(row.get("trusted_ip") or row.get("visio_ip")),
                    "delta_port": _c(row.get("dnac_port") or row.get("visio_port")),
                }
            )
            continue

        ds = _status_delta(prior, row)
        dn = _diff_field(
            "catalog name",
            _c(prior.get("dnac_ap_name")),
            _c(row.get("dnac_ap_name")),
        )
        vn = _diff_field(
            "Visio name",
            _c(prior.get("visio_ap_name")),
            _c(row.get("visio_ap_name")),
        )
        d_ap = "; ".join(x for x in (dn, vn) if x)
        dip = _diff_field(
            "trusted IP",
            normalize_ip(_c(prior.get("trusted_ip"))),
            normalize_ip(_c(row.get("trusted_ip"))),
        )
        vip = _diff_field(
            "Visio IP",
            normalize_ip(_c(prior.get("visio_ip"))),
            normalize_ip(_c(row.get("visio_ip"))),
        )
        d_ip = "; ".join(x for x in (dip, vip) if x)
        dp = _diff_field("catalog port", _c(prior.get("dnac_port")), _c(row.get("dnac_port")))
        vp = _diff_field("Visio port", _c(prior.get("visio_port")), _c(row.get("visio_port")))
        d_port = "; ".join(x for x in (dp, vp) if x)

        row["delta_status"] = ds
        row["delta_ap_name"] = d_ap
        row["delta_ip"] = d_ip
        row["delta_port"] = d_port
        parts = [p for p in (ds, d_ap, d_ip, d_port) if p]
        if not parts:
            row["catalog_delta"] = "Same as prior run"
        else:
            row["catalog_delta"] = "Changed vs prior run"
            changed_detail.append(
                {
                    "dnac_ap_name": row.get("dnac_ap_name"),
                    "visio_ap_name": row.get("visio_ap_name"),
                    "story_bucket": row.get("story_bucket"),
                    "prior_run_at": prior_at,
                    "catalog_delta": row["catalog_delta"],
                    "delta_status": ds,
                    "delta_ap_name": d_ap,
                    "delta_ip": d_ip,
                    "delta_port": d_port,
                    "prior_story_bucket": prior.get("story_bucket"),
                }
            )

    removed: list[dict] = []
    for key, prior in prior_index.items():
        if key in current_keys:
            continue
        removed.append(
            {
                "dnac_ap_name": prior.get("dnac_ap_name"),
                "visio_ap_name": prior.get("visio_ap_name"),
                "story_bucket": "",
                "prior_run_at": prior_at,
                "catalog_delta": "Removed since prior run",
                "delta_status": _c(prior.get("controller_status") or prior.get("reachability")),
                "delta_ap_name": "",
                "delta_ip": _c(prior.get("trusted_ip")),
                "delta_port": _c(prior.get("dnac_port")),
                "prior_story_bucket": prior.get("story_bucket"),
            }
        )
        changed_detail.append(removed[-1])

    counts = {
        "changed": sum(1 for r in rows if r.get("catalog_delta") == "Changed vs prior run"),
        "new": sum(1 for r in rows if r.get("catalog_delta") == "New since prior run"),
        "same": sum(1 for r in rows if r.get("catalog_delta") == "Same as prior run"),
        "removed": len(removed),
    }
    result["catalog_delta_counts"] = counts
    result["catalog_delta_rows"] = [r for r in changed_detail if r.get("catalog_delta") != "Same as prior run"]
    return result.get("catalog_delta_rows") or []


def latest_record_visio_names(fast_root: Path) -> set[str]:
    """Visio AP names from the newest Record folder, if one exists."""
    folder = latest_record_folder(fast_root)
    if not folder:
        return set()
    path = folder / SNAPSHOT_NAME
    if not path.is_file():
        return set()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return set()
    return {_c(n) for n in (data.get("names") or []) if _c(n)}


def save_run_record(
    fast_root: Path,
    results_dir: Path,
    *,
    names: set[str] | None = None,
    compare_path: Path | None = None,
) -> Path:
    """Copy 01–03 outputs into Fast/Record/<date>/<HH-MM-SS>/.

    Windows file names cannot contain ':'. The folder is 15-00-00.
    stamp.txt inside it records the clock time as 15:00:00.
    """
    now = datetime.now()
    day = now.strftime("%Y-%m-%d")
    clock = now.strftime("%H:%M:%S")
    folder_time = now.strftime("%H-%M-%S")
    dest = record_root(fast_root) / day / folder_time
    if dest.exists():
        dest = record_root(fast_root) / day / f"{folder_time}_{now.microsecond:06d}"
    dest.mkdir(parents=True, exist_ok=True)

    copied: list[str] = []
    results_dir = Path(results_dir)
    for name in RECORD_FILES:
        src = results_dir / name
        if name.startswith("03_") and compare_path and compare_path.is_file():
            src = compare_path
        if not src.is_file():
            continue
        stored_as = "03_Catalog_vs_Visio_Compare.xlsx" if name.startswith("03_") else src.name
        shutil.copy2(src, dest / stored_as)
        copied.append(stored_as)

    payload = {
        "saved_at": now.strftime("%Y-%m-%d %H:%M:%S"),
        "names": sorted(names or []),
    }
    (dest / SNAPSHOT_NAME).write_text(
        json.dumps(payload, indent=2), encoding="utf-8"
    )
    lines = [
        clock,
        now.strftime("%Y-%m-%d %H:%M:%S"),
        "Files:",
        *[f"  {name}" for name in copied],
    ]
    (dest / "stamp.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return dest


def apply_story(result: dict) -> dict:
    rows = list(result.get("all_results") or [])
    visio_only = list(result.get("visio_only_worklist") or [])
    manifest = result.get("source_manifest") or {}
    allow_mixed = bool(result.get("allow_mixed_exports"))
    mixed_dates = apply_manifest_export_days(rows + visio_only, manifest)
    result["export_dates_misaligned"] = mixed_dates
    export_status, export_note = export_dates_summary(manifest, allow_mixed=allow_mixed)
    result["export_collection_status"] = export_status
    result["mixed_export_summary"] = export_note

    prior = {_c(n) for n in (result.get("prior_visio_names") or set()) if _c(n)}
    current = {_c(n) for n in (result.get("current_visio_names") or set()) if _c(n)}

    for row in rows + visio_only:
        row["source_identity_mismatch"] = source_identity_mismatch(row)
        row["lldp_contradiction"] = lldp_contradiction(row)
        row.setdefault("migration_with", "")
        row.setdefault("place_match", "")
        row.setdefault("description_note", "")
        row.setdefault("story_bucket", "")
        row.setdefault("story_detail", "")

    _apply_pairs(rows)
    for row in rows:
        _apply_both_offline_same_row(row)
        _apply_same_row_migration(row)
    _resolve_migration_one_to_one(rows)
    _apply_shared_ip_migration_live_review(rows)
    _apply_new_vs_dead(rows)
    for row in rows:
        _fallback_story(row, rows)
    _mark_pending_visio_edit(rows)
    _finalize_migration_pairs(rows)
    _note_enable_lldp_with_migration(rows)
    apply_source_identity_review(rows)
    apply_same_ip_visio_name_review(rows, visio_only)
    apply_shared_visio_ip_tag(rows, visio_only)
    for row in visio_only:
        if not row.get("story_bucket"):
            _set_story(row, STORY_VISIO_ONLY, _c(row.get("human_action")) or "On Visio, not in catalog.")

    delta = apply_visio_delta(rows + visio_only, prior, current)
    result["visio_inventory_delta"] = delta
    fast_root = result.get("fast_root")
    if fast_root:
        apply_catalog_run_delta(result, Path(fast_root))
    counts: dict[str, int] = defaultdict(int)
    for row in rows + visio_only:
        enrich_controller_tag_fields(row)
        row["compare_flags"] = _build_compare_flags(row)
        row["tags"] = row["compare_flags"]
        counts[_c(row.get("story_bucket")) or STORY_REVIEW] += 1
        row["bucket"] = _c(row.get("story_bucket")) or STORY_REVIEW
        _append_missing_icon_review(row)
    if mixed_dates:
        counts["Export days misaligned"] = 1
    contra = sum(1 for r in rows if _c(r.get("lldp_contradiction")))
    if contra:
        counts["LLDP contradicts a source"] = contra
    result["story_counts"] = dict(sorted(counts.items(), key=lambda kv: (-kv[1], kv[0])))
    return result


def _write_sheet(wb: Workbook, title: str, rows: list[dict]) -> None:
    ws = wb.create_sheet(title[:31])
    cols = STORY_COLS
    for i, col in enumerate(cols, 1):
        cell = ws.cell(1, i, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(rows, 2):
        for ci, col in enumerate(cols, 1):
            val = row.get(col, "")
            if isinstance(val, (dict, list, set)):
                val = ""
            ws.cell(ri, ci, val)
    for i, col in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(42, max(14, len(col) + 2))
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(rows) + 1}"


def add_story_sheets(wb: Workbook, result: dict) -> None:
    rows = list(result.get("all_results") or []) + list(result.get("visio_only_worklist") or [])
    groups = {
        "Migration old": STORY_MIGRATION_OLD,
        "Migration new": STORY_MIGRATION_NEW,
        "Potential mig old": STORY_MIGRATION_OLD_POTENTIAL,
        "Potential mig new": STORY_MIGRATION_NEW_POTENTIAL,
        "Migration same row": STORY_MIGRATION_SAME_ROW,
        "Migration both offline": STORY_MIGRATION_BOTH_OFFLINE,
        "Dead AP": STORY_DEAD,
        "Active add Visio": STORY_ACTIVE,
        "Check Visio tag": STORY_CHECK_TAG,
        "Enable LLDP": STORY_ENABLE_LLDP,
        "Visio only": STORY_VISIO_ONLY,
        "Review both up": STORY_BOTH_UP,
        "Review shared IP mig": STORY_SHARED_IP_MIGRATION_LIVE,
        "Review weak link": STORY_REVIEW_WEAK_GLUE,
        "Review status split": STORY_REVIEW_STATUS_SPLIT,
        "Review source identity": STORY_REVIEW_SOURCE_IDENTITY,
        "Review same IP Visio name": STORY_REVIEW_SAME_IP_VISIO_NAME,
        "Aligned": STORY_ALIGNED,
        "Pending Visio edit": STORY_PENDING_VISIO,
    }
    for title, bucket in groups.items():
        _write_sheet(wb, title, [r for r in rows if r.get("story_bucket") == bucket])
    _write_sheet(
        wb,
        "LLDP contradicts",
        [r for r in rows if _c(r.get("lldp_contradiction"))],
    )
    _write_sheet(wb, "Visio inventory delta", list(result.get("visio_inventory_delta") or []))
    delta_cols = [
        "dnac_ap_name",
        "visio_ap_name",
        "story_bucket",
        "prior_story_bucket",
        "prior_run_at",
        "catalog_delta",
        "delta_status",
        "delta_ap_name",
        "delta_ip",
        "delta_port",
    ]
    changes = list(result.get("catalog_delta_rows") or [])
    if changes:
        ws = wb.create_sheet("Changes vs prior"[:31])
        for i, col in enumerate(delta_cols, 1):
            cell = ws.cell(1, i, col)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
        for ri, row in enumerate(changes, 2):
            for ci, col in enumerate(delta_cols, 1):
                ws.cell(ri, ci, row.get(col, ""))
        ws.freeze_panes = "A2"


def write_story_summary(ws, result: dict, start_row: int) -> None:
    ws.cell(start_row, 1, "Story (01-03)").font = BOLD
    row_i = start_row + 1
    for name, count in (result.get("story_counts") or {}).items():
        ws.cell(row_i, 1, name)
        ws.cell(row_i, 2, count)
        row_i += 1
    export_note = _c(result.get("mixed_export_summary"))
    if export_note:
        ws.cell(row_i + 1, 1, export_note)
        row_i += 2
    cd = result.get("catalog_delta_counts") or {}
    if cd:
        ws.cell(row_i, 1, "Vs prior Record run").font = BOLD
        row_i += 1
        ws.cell(row_i, 1, result.get("prior_run_at") or "")
        row_i += 1
        for label, key in (
            ("Changed (status/name/IP/port)", "changed"),
            ("New since prior run", "new"),
            ("Removed since prior", "removed"),
            ("Unchanged", "same"),
        ):
            ws.cell(row_i, 1, label)
            ws.cell(row_i, 2, cd.get(key, 0))
            row_i += 1
