# -*- coding: utf-8 -*-
"""Visio↔catalog glue rules (compare, align, 04_1, 05_1).

Accuracy-first: when name↔port geometry is weak, block auto Visio writes but
allow compare-only port match (typography) to mark ALIGNED where safe.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))

try:
    from common import (
        classify_reach_state,
        normalize_mac,
        visio_composite_stack_label_trusted,
        visio_link_auto_edit_ok,
        visio_pair_detect_only,
    )
except ImportError:
    visio_link_auto_edit_ok = None  # type: ignore
    visio_composite_stack_label_trusted = None  # type: ignore
    visio_pair_detect_only = None  # type: ignore
    classify_reach_state = None  # type: ignore
    normalize_mac = None  # type: ignore


def _clean(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


_LIFECYCLE_STALE = re.compile(
    r"(?i)\b(decom|discom|under\s+maintenance|retired|backup\s+only)\b"
)


def visio_glue_flags(
    row: dict,
    *,
    pair_method: str = "",
    port_linkage_tier: str = "",
    pair_confidence: str = "",
) -> dict:
    """Normalized glue fields from a compare or alignment row."""
    pm = _clean(pair_method or row.get("visio_pair_method") or row.get("pair_method"))
    plt = _clean(
        port_linkage_tier
        or row.get("port_linkage_tier")
        or row.get("visio_port_linkage_tier")
    )
    pc = _clean(
        pair_confidence or row.get("visio_pair_confidence") or row.get("pair_confidence")
    )
    detect_only = False
    auto_ok = False
    if visio_pair_detect_only:
        detect_only = bool(visio_pair_detect_only(pm, plt, pc))
    if visio_link_auto_edit_ok and pm:
        auto_ok = bool(visio_link_auto_edit_ok(pm, plt, pc))
    if visio_composite_stack_label_trusted:
        text = _clean(row.get("ap_text") or row.get("text") or "")
        name = _clean(row.get("visio_ap_name") or row.get("ap_name") or "")
        port = _clean(row.get("visio_port") or row.get("port") or "")
        ip = _clean(row.get("visio_ip") or "")
        if visio_composite_stack_label_trusted(text, name, port, ip, pm):
            auto_ok = True
            detect_only = False
    return {
        "pair_method": pm,
        "port_linkage_tier": plt,
        "pair_confidence": pc,
        "detect_only": detect_only,
        "auto_edit_ok": auto_ok and not detect_only,
    }


def visio_port_edit_staged_ok(row: dict) -> bool:
    """Weak name↔port geometry but catalog port differs — staged port write."""
    flags = visio_glue_flags(row)
    if flags["detect_only"]:
        return False
    if flags["auto_edit_ok"]:
        return True
    port_status = _clean(row.get("port_status") or "")
    rec_port = _clean(row.get("recommend_visio_port") or "")
    return port_status == "differ" and rec_port.startswith("Update Visio port to:")


def visio_text_edit_allowed(row: dict) -> tuple[bool, str]:
    """Whether 04_1 may auto-write AP name/port on this alignment row."""
    flags = visio_glue_flags(row)
    if flags["auto_edit_ok"]:
        return True, ""
    if flags["detect_only"]:
        return False, (
            "Detect-only Visio glue "
            f"({flags['pair_method'] or 'weak'}) — no auto Visio port/name write"
        )
    if visio_port_edit_staged_ok(row):
        pm = flags["pair_method"] or "weak"
        return True, (
            f"Weak Visio name↔port glue ({pm}) — port may auto-write; confirm on drawing"
        )
    pm = flags["pair_method"]
    if pm and not flags["auto_edit_ok"]:
        return False, f"Weak Visio name↔port glue ({pm}) — verify on drawing"
    return True, ""


def lldp_counts_in_uplink_conflict(item: dict) -> bool:
    """False when mixed-age policy says LLDP neighbor must not veto DNAC."""
    if not item.get("prefer_dnac_over_lldp"):
        return True
    uplinks = item.get("src_uplinks") or {}
    if not uplinks.get("DNAC"):
        return True
    if _clean(item.get("in_DNAC")) != "yes":
        return True
    return False


def same_ip_pair_is_proven_replacement(
    up_row: dict,
    down_row: dict,
    *,
    mac_verdict: str = "",
) -> tuple[bool, str]:
    """Strict evidence before suggesting retire/delete on the down AP."""
    up_name = _clean(up_row.get("ap_name") or up_row.get("dnac_ap_name"))
    down_name = _clean(down_row.get("ap_name") or down_row.get("dnac_ap_name"))
    if not up_name or not down_name:
        return False, "missing name"

    up_st = (
        classify_reach_state(_clean(up_row.get("reachability")))
        if classify_reach_state
        else "unknown"
    )
    down_st = (
        classify_reach_state(_clean(down_row.get("reachability")))
        if classify_reach_state
        else "unknown"
    )

    if up_st == "up" and down_st == "up":
        return False, "both controllers up — needs on-site (no auto obsolete)"

    if down_st != "down":
        return False, "down side not clearly down"

    tags = _clean(down_row.get("DNAC_tags") or down_row.get("tags"))
    if _LIFECYCLE_STALE.search(tags):
        return True, "down record lifecycle-tainted"

    mv = _clean(mac_verdict or down_row.get("mac_verdict") or up_row.get("mac_verdict"))
    if mv in {"NCE", "DNAC"}:
        winner = mv
        up_dnac = _clean(up_row.get("in_DNAC")).lower() == "yes"
        down_dnac = _clean(down_row.get("in_DNAC")).lower() == "yes"
        if winner == "NCE" and up_dnac is False and down_dnac:
            return True, "wire MAC agrees NCE (Cisco DNAC row stale)"
        if winner == "DNAC" and up_dnac and not down_dnac:
            return True, "wire MAC agrees DNAC"

    down_only_dnac = (
        _clean(down_row.get("in_DNAC")).lower() == "yes"
        and _clean(down_row.get("in_NCE")).lower() != "yes"
    )
    up_nce = _clean(up_row.get("in_NCE")).lower() == "yes"
    if down_only_dnac and up_nce and up_st == "up":
        return True, "Huawei/NCE live twin vs DNAC-only down"

    return False, "insufficient evidence — confirm replacement on-site"


def trusted_ip_owner_among_peers(
    peers: list[dict],
    visio_name: str = "",
) -> dict | None:
    """Pick one catalog row that should own a shared IP when evidence allows."""
    if not peers:
        return None
    visio_key = _clean(visio_name).casefold()
    for row in peers:
        if visio_key and _clean(row.get("ap_name") or row.get("dnac_ap_name")).casefold() == visio_key:
            if classify_reach_state(_clean(row.get("reachability"))) != "down":
                return row
    ups = [
        r
        for r in peers
        if classify_reach_state(_clean(r.get("reachability"))) == "up"
    ]
    if len(ups) == 1:
        return ups[0]
    return None