# -*- coding: utf-8 -*-
"""Enclosure-first IP pairing: firm 1-AP dotted boxes, inner vote for multi-AP."""

from __future__ import annotations

from typing import TYPE_CHECKING

FIRM_TIER = "firm"
ENCLOSURE_VOTE_TIER = "enclosure_vote"
VOTE_PAGE_TIER = "page_vote"

FIRM_FROM = "enclosure_firm"


PROTECTED_TIERS = frozenset({FIRM_TIER, ENCLOSURE_VOTE_TIER, "page_heatmap"})


def is_firm_ap_ip(ap: dict) -> bool:
    if not ap or ap.get("kind") != "ap":
        return False
    if str(ap.get("ip_pair_tier") or "") == FIRM_TIER:
        return True
    return str(ap.get("visio_ip_from") or "") == FIRM_FROM


def is_protected_ip_row(ap: dict) -> bool:
    if is_firm_ap_ip(ap):
        return True
    tier = str(ap.get("ip_pair_tier") or "")
    return tier in PROTECTED_TIERS


def _strong_enclosure_pair(ap: dict) -> bool:
    pm = str(ap.get("pair_method") or "")
    return bool(ap.get("port")) and (
        pm.startswith("dotted_box") or pm.startswith("four_line_frame")
    )


def mark_firm_ap_ip(ap: dict, *, detail: str = "") -> None:
    ap["ip_pair_tier"] = FIRM_TIER
    ap["visio_ip_from"] = FIRM_FROM
    ap["visio_ip_read"] = "exact"
    prev = str(ap.get("ip_vote_detail") or "")
    ap["ip_vote_detail"] = ";".join(p for p in (prev, detail or "enclosure_firm") if p)
    extra = list(ap.get("_visio_ip_flags_extra") or [])
    extra.append("ip_firm_enclosure")
    ap["_visio_ip_flags_extra"] = extra


def _mark_enclosure_vote(ap: dict) -> None:
    if is_firm_ap_ip(ap):
        return
    if not ap.get("ip_pair_tier"):
        ap["ip_pair_tier"] = ENCLOSURE_VOTE_TIER


def apply_enclosure_tiered_ip_assignment(rows: list[dict], shapes: list[dict]) -> None:
    """Re-apply enclosure rules before page-wide column logic.

    1 AP inside enclosure + port + lone IP in box → firm (protected).
    Multi-AP enclosure → inner box vote only (column_ips / election).
    """
    if not rows or not shapes:
        return
    # Late import: called from write_workbook after visio_extract_core is loaded.
    import visio_extract_core as vec

    boxes = vec._all_enclosure_boxes(shapes)
    if not boxes:
        return
    aps = [
        r for r in rows if r.get("kind") == "ap" and r.get("x") is not None
    ]
    claimed: set[int] = set()
    for box in boxes:
        inside = [
            ap
            for ap in aps
            if vec._same_sheet(ap, box) and vec._point_in_box(ap["x"], ap["y"], box)
        ]
        if not inside:
            continue
        shape_ids = {str(ap.get("shape_id") or "") for ap in inside}
        holders = vec._box_ip_holders(box, rows)
        if len(inside) == 1 and len(shape_ids) == 1:
            ap = inside[0]
            if id(ap) in claimed and ap.get("visio_ip") and is_firm_ap_ip(ap):
                continue
            if not _strong_enclosure_pair(ap):
                if holders:
                    _mark_enclosure_vote(ap)
                    vec._assign_column_ips(box, inside, rows, claimed, shapes)
                continue
            if not holders:
                continue
            if len(holders) == 1:
                ip, holder = holders[0]
                own = vec._own_label_ips(ap.get("text") or "")
                if own and not any(
                    vec._ip_canon(o) == vec._ip_canon(ip) for o in own
                ):
                    continue
                page_c = str(ap.get("page") or "")
                src_c = str(ap.get("source_file") or "")
                strict_page = vec._is_strict_page_row(ap)
                _merged, client = vec._page_ip_client_context(rows, page_c, src_c)
                ip_pfx = vec._ip_prefix24(ip)
                # Step-up rule: on an intermingled-subnet (strict) page, a
                # firm-box IP outside the page's client /24s is not
                # auto-paired. Healthy pages keep the firm pairing.
                if (
                    client
                    and strict_page
                    and ip_pfx
                    and ip_pfx not in client
                ):
                    continue
                # Geometry agreement is required for the firm tier only on
                # strict pages; elsewhere the enclosure vote already vetted it.
                firm_ok = (
                    vec._geometry_allows_firm(ap, holder)
                    if strict_page
                    else True
                )
                vec._commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src=FIRM_FROM if firm_ok else "dotted_box",
                    shape_id=str(holder.get("shape_id") or ""),
                )
                ap["ip_vote_pass"] = 11
                if firm_ok:
                    mark_firm_ap_ip(ap, detail="firm_1ap_1ip")
                else:
                    _mark_enclosure_vote(ap)
                    vec._ip_flag(ap, "ip_firm_blocked_geometry")
                claimed.add(id(ap))
                continue
            if vec._assign_single_ap_box_ip_by_vote(
                ap, box, inside, rows, shapes, holders
            ):
                if int(ap.get("ip_vote_pass") or 0) >= 7:
                    holder_row = next(
                        (
                            h
                            for _ip, h in holders
                            if str(h.get("shape_id") or "")
                            == str(ap.get("visio_ip_shape_id") or "")
                        ),
                        None,
                    )
                    strict_page = vec._is_strict_page_row(ap)
                    firm_ok = (
                        vec._geometry_allows_firm(ap, holder_row)
                        if (strict_page and holder_row)
                        else True
                    )
                    vec._commit_ap_visio_ip(
                        ap,
                        drawn=str(ap.get("visio_ip") or ""),
                        from_src=FIRM_FROM if firm_ok else "dotted_box",
                        shape_id=str(ap.get("visio_ip_shape_id") or ""),
                    )
                    if firm_ok:
                        mark_firm_ap_ip(ap, detail="firm_1ap_vote")
                    else:
                        _mark_enclosure_vote(ap)
                        vec._ip_flag(ap, "ip_firm_blocked_geometry")
                claimed.add(id(ap))
            continue
        from visio_enclosure_screen import screen_multi_ap_enclosure

        for ap in inside:
            _mark_enclosure_vote(ap)
        screen_multi_ap_enclosure(box, inside, rows, shapes, claimed)


def ownership_rank_boost(ap: dict) -> int:
    """Lower sort key = stronger owner (used with other ranks)."""
    if is_firm_ap_ip(ap):
        return -2
    if str(ap.get("ip_pair_tier") or "") == ENCLOSURE_VOTE_TIER:
        return -1
    return 0