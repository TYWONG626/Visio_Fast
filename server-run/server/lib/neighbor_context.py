# -*- coding: utf-8 -*-
"""Switch-wide vs uplink-port CDP/LLDP neighbor gaps."""

from __future__ import annotations

from collections import defaultdict
from typing import Any

NS_SWITCH_CDP = "Enable CDP/LLDP on the access switch"
NS_PORT_CDP = "Enable CDP/LLDP on this AP uplink interface"

SCOPE_SWITCH = "Switch-wide"
SCOPE_PORT = "Port-only"
SCOPE_UNKNOWN = "Unknown"


def _s(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _real_port(port: str) -> bool:
    text = _s(port)
    if not text or text.casefold() in {"--", "n/a", "none", ""}:
        return False
    return True


def _switch_name(cat: dict) -> str:
    for key in (
        "trusted_switch",
        "DNAC_switch",
        "LLDP_switch",
        "NCE_switch",
    ):
        name = _s(cat.get(key))
        if name:
            return name
    return ""


def _has_neighbor_port(cat: dict) -> bool:
    port = _s(cat.get("trusted_port") or cat.get("DNAC_port") or cat.get("LLDP_port"))
    if _real_port(port):
        return True
    if _s(cat.get("uplink_source")) and _real_port(port):
        return True
    nb = _s(cat.get("DNAC_neighbor_valid") or cat.get("cdp_good")).lower()
    if nb in {"yes", "y", "1", "true"} and _real_port(
        _s(cat.get("DNAC_port") or cat.get("trusted_port"))
    ):
        return True
    if cat.get("LLDP_switch") and _real_port(_s(cat.get("LLDP_port"))):
        return True
    return False


def build_switch_neighbor_stats(catalog_rows: list[dict]) -> dict[str, dict[str, int]]:
    """Per switch: AP count with vs without learned neighbor port."""
    stats: dict[str, dict[str, int]] = defaultdict(
        lambda: {"with_port": 0, "without_port": 0, "display": ""}
    )
    for cat in catalog_rows:
        sw = _switch_name(cat)
        if not sw:
            continue
        key = sw.casefold()
        stats[key]["display"] = sw
        if _has_neighbor_port(cat):
            stats[key]["with_port"] += 1
        else:
            stats[key]["without_port"] += 1
    return dict(stats)


def classify_neighbor_scope(
    cat: dict | None,
    switch_stats: dict[str, dict[str, int]],
) -> tuple[str, str]:
    """Return (scope label, short detail for Problems detected)."""
    if not cat:
        return SCOPE_UNKNOWN, ""
    if _has_neighbor_port(cat):
        return "", ""
    sw = _switch_name(cat)
    if not sw:
        return SCOPE_UNKNOWN, "no switch name in catalog"
    key = sw.casefold()
    block = switch_stats.get(key)
    if not block:
        return SCOPE_UNKNOWN, ""
    with_p = int(block.get("with_port") or 0)
    without_p = int(block.get("without_port") or 0)
    if with_p >= 1 and without_p >= 1:
        return (
            SCOPE_PORT,
            f"other APs on {sw} have neighbor ({with_p} with port)",
        )
    if without_p >= 2 and with_p == 0:
        return SCOPE_SWITCH, f"no neighbors on switch {sw} ({without_p} APs)"
    if with_p == 0 and without_p == 1:
        return SCOPE_SWITCH, f"only AP on {sw} without neighbor"
    return SCOPE_UNKNOWN, ""


def next_step_for_neighbor_scope(scope: str) -> str:
    if scope == SCOPE_PORT:
        return NS_PORT_CDP
    if scope == SCOPE_SWITCH:
        return NS_SWITCH_CDP
    return "Check CDP/LLDP neighbor"


def apply_neighbor_discovery_context(
    rows: list[dict],
    catalog_rows: list[dict],
    *,
    catalog_by_name: dict[str, dict] | None = None,
) -> None:
    """Set scope column and refine Next step for neighbor-related follow-ups."""
    stats = build_switch_neighbor_stats(catalog_rows)
    by_name: dict[str, dict] = catalog_by_name or {}
    if not by_name:
        for cat in catalog_rows:
            name = _s(cat.get("ap_name")).casefold()
            if name:
                by_name[name] = cat

    neighbor_codes = {
        "Needs a person — no DNAC/LLDP neighbor",
        "Needs a person — name was updated, no DNAC/LLDP neighbor",
    }

    for row in rows:
        row.setdefault("Neighbor discovery scope", "")
        name = _s(row.get("Catalog AP name")).casefold()
        cat = by_name.get(name)
        scope, detail = classify_neighbor_scope(cat, stats)
        if not scope:
            continue
        row["Neighbor discovery scope"] = scope
        if detail and _s(row.get("Detail reasons")):
            if detail.lower() not in _s(row.get("Detail reasons")).lower():
                row["Detail reasons"] = (
                    _s(row.get("Detail reasons")) + "; " + detail
                )
        elif detail:
            row["Detail reasons"] = detail

        codes = [_s(c) for c in row.get("_issue_codes") or []]
        ns = _s(row.get("Next step"))
        if not any(c in neighbor_codes for c in codes) and ns != "Check CDP/LLDP neighbor":
            if "CDP/LLDP neighbor missing" not in _s(row.get("Controller status")):
                continue
        new_ns = next_step_for_neighbor_scope(scope)
        if ns in {"", "Check CDP/LLDP neighbor"} or any(c in neighbor_codes for c in codes):
            row["Next step"] = new_ns