# -*- coding: utf-8 -*-
"""Geometry-first IP assignment inside multi-AP dotted / four-line enclosures."""

from __future__ import annotations

import math
import re
from itertools import permutations
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    pass

_AP_HALF_W = 0.35
_AP_HALF_H = 0.22

_CLOSET_RE = re.compile(r"(C\d+\s*-\s*R\d+)", re.I)


def _closet_keys(text: str) -> set[str]:
    if not text:
        return set()
    return {
        re.sub(r"\s+", "", m.group(1)).upper()
        for m in _CLOSET_RE.finditer(str(text))
    }


def ap_closet_key(ap: dict, rows: list[dict] | None = None) -> str:
    """Closet segment from AP name / label (SSP …/C1-R1/…)."""
    for blob in (
        str(ap.get("ap_name") or ""),
        str(ap.get("text") or ""),
        str(ap.get("bracket") or ""),
    ):
        keys = _closet_keys(blob)
        if keys:
            return sorted(keys)[0]
    if rows:
        import visio_extract_core as vec

        iface = vec._paired_interface_for_ap(ap, rows)
        if iface:
            for blob in (
                str(iface.get("text") or ""),
                str(iface.get("bracket") or ""),
            ):
                keys = _closet_keys(blob)
                if keys:
                    return sorted(keys)[0]
    return ""


def detect_box_layout(aps: list[dict]) -> str:
    """``column`` = APs stacked vertically; ``row`` = side-by-side."""
    if len(aps) < 2:
        return "column"
    import visio_extract_core as vec

    pts = [vec._ap_xy(ap) for ap in aps if ap.get("x") is not None]
    if len(pts) < 2:
        return "column"
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    spread_x = max(xs) - min(xs)
    spread_y = max(ys) - min(ys)
    if spread_y > spread_x * 1.15 and spread_y >= 0.35:
        return "column"
    if spread_x > spread_y * 1.15 and spread_x >= 0.35:
        return "row"
    return "column" if spread_y >= spread_x else "row"


def _ap_bounds(ap: dict) -> tuple[float, float, float, float]:
    import visio_extract_core as vec

    ax, ay = vec._ap_xy(ap)
    w = float(ap.get("w") or ap.get("width") or _AP_HALF_W * 2)
    h = float(ap.get("h") or ap.get("height") or _AP_HALF_H * 2)
    if w <= 0:
        w = _AP_HALF_W * 2
    if h <= 0:
        h = _AP_HALF_H * 2
    return ax - w / 2, ay - h / 2, ax + w / 2, ay + h / 2


def _holder_bounds(holder: dict) -> tuple[float, float, float, float]:
    hx = float(holder["x"])
    hy = float(holder["y"])
    w = float(holder.get("w") or holder.get("width") or 0.5)
    h = float(holder.get("h") or holder.get("height") or 0.18)
    if w <= 0:
        w = 0.5
    if h <= 0:
        h = 0.18
    return hx - w / 2, hy - h / 2, hx + w / 2, hy + h / 2


def edge_column_distance(
    ap: dict,
    holder: dict,
    layout: str,
) -> float:
    """Smaller is better. Column: IP below name; row: IP beside name."""
    import visio_extract_core as vec

    ax, ay = vec._ap_xy(ap)
    hx, hy = float(holder["x"]), float(holder["y"])
    al, ab, ar, at = _ap_bounds(ap)
    hl, hb, hr, ht = _holder_bounds(holder)
    if layout == "column":
        vertical = max(0.0, ab - ht)
        if hy > ay + 0.05:
            vertical = math.hypot(abs(ax - hx), abs(ay - hy))
        lateral = abs(ax - hx)
        if lateral > _AP_HALF_W * 1.1:
            lateral += (lateral - _AP_HALF_W) * 8.0
        return vertical + lateral * 2.5
    lateral = abs((al + ar) / 2 - (hl + hr) / 2)
    vertical = abs(ay - hy)
    if vertical > _AP_HALF_H * 1.5:
        vertical += (vertical - _AP_HALF_H) * 6.0
    return lateral + vertical * 2.5


def _closet_compatible(ap: dict, holder: dict, rows: list[dict]) -> bool:
    import visio_extract_core as vec

    ap_key = ap_closet_key(ap, rows)
    if not ap_key:
        return True
    holder_text = str(holder.get("text") or "")
    ip_keys = _closet_keys(holder_text)
    if ip_keys and ap_key not in ip_keys:
        if len(ip_keys) == 1:
            return False
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    seg, client = vec._page_ip_client_context(rows, page, src)
    ip = vec._lone_box_ipv4(holder_text) or vec._repair_glued_ipv4(holder_text) or ""
    if client and ip:
        pfx = vec._ip_prefix24(ip)
        if pfx and pfx not in client:
            return False
    return True


def _pair_geom_cost(
    ap: dict,
    ip: str,
    holder: dict,
    layout: str,
    rows: list[dict],
    *,
    strict_page: bool,
) -> float | None:
    import visio_extract_core as vec

    if not _closet_compatible(ap, holder, rows):
        return None
    own = vec._own_label_ips(ap.get("text") or "")
    if own and not any(vec._ip_canon(o) == vec._ip_canon(ip) for o in own):
        return None
    dist = edge_column_distance(ap, holder, layout)
    if strict_page and not vec._ip_holder_under_ap_column(ap, holder):
        if edge_column_distance(ap, holder, layout) > 2.0:
            return None
    try:
        gap = abs(
            int(str(holder.get("shape_id") or "").strip())
            - int(str(ap.get("shape_id") or "").strip())
        )
    except (TypeError, ValueError):
        gap = 999
    ctn_shape = max(0.0, (gap - 8) * 0.02) if strict_page else 0.0
    return dist * 1000.0 + ctn_shape * 50.0


def _greedy_min_cost_assignment(
    cost: list[list[float | None]],
) -> list[tuple[int, int]] | None:
    """Fallback matching when N is too large for full permutation search."""
    n_ap = len(cost)
    n_hold = len(cost[0]) if cost else 0
    if not n_ap or not n_hold:
        return None
    pairs: list[tuple[int, int]] = []
    used_ap: set[int] = set()
    used_h: set[int] = set()
    edges: list[tuple[float, int, int]] = []
    for i in range(n_ap):
        for j in range(n_hold):
            c = cost[i][j]
            if c is None or c >= 1e17:
                continue
            edges.append((c, i, j))
    edges.sort(key=lambda t: t[0])
    for _c, i, j in edges:
        if i in used_ap or j in used_h:
            continue
        pairs.append((i, j))
        used_ap.add(i)
        used_h.add(j)
        if len(pairs) == min(n_ap, n_hold):
            break
    return pairs if pairs else None


def _min_cost_assignment(
    cost: list[list[float | None]],
) -> list[tuple[int, int]] | None:
    """Minimum-cost injective matching (small N)."""
    n_ap = len(cost)
    n_hold = len(cost[0]) if cost else 0
    if n_ap < 1 or n_hold < 1:
        return None
    best: list[tuple[int, int]] | None = None
    best_sum = 1e18
    if n_ap > 12 or n_hold > 12:
        return _greedy_min_cost_assignment(cost)
    if n_ap <= n_hold:
        for perm in permutations(range(n_hold), n_ap):
            total = 0.0
            ok = True
            pairs: list[tuple[int, int]] = []
            for i, j in enumerate(perm):
                c = cost[i][j]
                if c is None or c >= 1e17:
                    ok = False
                    break
                total += c
                pairs.append((i, j))
            if ok and total < best_sum:
                best_sum = total
                best = pairs
    else:
        if n_hold > 12:
            return None
        for perm in permutations(range(n_ap), n_hold):
            total = 0.0
            ok = True
            pairs: list[tuple[int, int]] = []
            for j, i in enumerate(perm):
                c = cost[i][j]
                if c is None or c >= 1e17:
                    ok = False
                    break
                total += c
                pairs.append((i, j))
            if ok and total < best_sum:
                best_sum = total
                best = pairs
    return best


def _partition_by_closet(
    candidates: list[dict], rows: list[dict]
) -> dict[str, list[dict]]:
    from collections import defaultdict

    groups: dict[str, list[dict]] = defaultdict(list)
    for ap in candidates:
        key = ap_closet_key(ap, rows) or "_unset"
        groups[key].append(ap)
    if len(groups) == 1:
        return dict(groups)
    return {k: v for k, v in groups.items() if k != "_unset" and len(v) >= 1}


def _holder_eligible_for_closet_group(
    holder: dict,
    group: list[dict],
    layout: str,
) -> bool:
    import visio_extract_core as vec

    dists = [
        edge_column_distance(ap, holder, layout)
        for ap in group
        if ap.get("x") is not None
    ]
    if not dists:
        return True
    best = min(dists)
    if best > 2.4:
        return False
    second_groups = 0
    for ap in group:
        d = edge_column_distance(ap, holder, layout)
        if d <= best + 0.25:
            second_groups += 1
    return second_groups == 1


def _assign_geom_subgroup(
    box: dict,
    candidates: list[dict],
    holders: list[tuple[str, dict]],
    rows: list[dict],
    claimed: set[int],
    *,
    replace_existing: bool,
) -> int:
    import visio_extract_core as vec

    layout = detect_box_layout(candidates)
    strict_page = any(vec._is_strict_page_row(ap) for ap in candidates)
    if len(candidates) < 2 or len(holders) < 2:
        return 0
    if max(len(candidates), len(holders)) > 16:
        return 0
    elig_holders = [
        (ip, h)
        for ip, h in holders
        if _holder_eligible_for_closet_group(h, candidates, layout)
    ]
    if len(elig_holders) < 2:
        elig_holders = list(holders)
    cost: list[list[float | None]] = []
    for ap in candidates:
        row_c: list[float | None] = []
        for ip, holder in elig_holders:
            if not vec._point_in_box(holder["x"], holder["y"], box):
                row_c.append(None)
                continue
            row_c.append(_pair_geom_cost(ap, ip, holder, layout, rows, strict_page=strict_page))
        cost.append(row_c)
    pairs = _min_cost_assignment(cost)
    if not pairs:
        return 0
    taken_ip: set[str] = set()
    assigned = 0
    margins: list[float] = []
    for i, _ap in enumerate(candidates):
        opts = sorted(c for c in cost[i] if c is not None)
        if len(opts) >= 2:
            margins.append(opts[1] - opts[0])
    for i, j in pairs:
        ap = candidates[i]
        if ap.get("visio_ip") and not replace_existing:
            continue
        ip, holder = elig_holders[j]
        canon = vec._ip_canon(ip) or ip
        if canon in taken_ip:
            continue
        literal = vec._extract_drawn_ip_literal(str(holder.get("text") or "")) or str(ip)
        vec._commit_ap_visio_ip(
            ap,
            drawn=literal,
            from_src="dotted_box_geom",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_pair_tier"] = "enclosure_geom"
        ap["ip_vote_detail"] = f"box_geom_{layout}"
        vec._ip_flag(ap, "ip_box_geometry_match")
        margin_val = 0.0
        if i < len(margins):
            margin_val = margins[i]
        elif margins:
            margin_val = min(margins)
        ap["ip_geom_margin"] = round(float(margin_val), 1)
        if margins and min(margins) < 80.0:
            vec._ip_flag(ap, "ip_geom_low_margin")
        else:
            ap["ip_geom_margin"] = max(ap.get("ip_geom_margin") or 0, 80.0)
        taken_ip.add(canon)
        claimed.add(id(ap))
        assigned += 1
    return assigned


def try_geometry_box_ip_assignment(
    box: dict,
    work: list[dict],
    holders: list[tuple[str, dict]],
    rows: list[dict],
    inside: list[dict],
    claimed: set[int],
    *,
    replace_existing: bool = False,
) -> bool:
    """Assign IPs in one box via layout-aware geometry (1-to-1). Returns True if all ``work`` got an IP."""
    import visio_extract_core as vec

    candidates = []
    for ap in work:
        if id(ap) in claimed:
            continue
        if vec._ip_assignment_firm_locked(ap):
            continue
        if str(ap.get("pair_method") or "") == "same_label":
            continue
        if ap.get("visio_ip") and not replace_existing:
            continue
        if not ap.get("x"):
            continue
        candidates.append(ap)
    if len(candidates) < 2 or len(holders) < 2:
        return False
    groups = _partition_by_closet(candidates, rows)
    if len(groups) >= 2 and max(len(candidates), len(holders)) <= 16:
        return (
            _assign_geom_subgroup(
                box, candidates, holders, rows, claimed, replace_existing=replace_existing
            )
            > 0
        )
    if len(groups) >= 2:
        total = 0
        for _key, group in groups.items():
            if len(group) < 2:
                continue
            total += _assign_geom_subgroup(
                box, group, holders, rows, claimed, replace_existing=replace_existing
            )
        return total > 0
    return (
        _assign_geom_subgroup(
            box, candidates, holders, rows, claimed, replace_existing=replace_existing
        )
        > 0
    )


def _assign_single_ap_box_ip(
    box: dict,
    ap: dict,
    holders: list[tuple[str, dict]],
    rows: list[dict],
) -> bool:
    import visio_extract_core as vec

    if not ap.get("x") or vec._ip_assignment_firm_locked(ap) or ap.get("visio_ip"):
        return False
    layout = detect_box_layout([ap])
    best: tuple[float, str, dict] | None = None
    for ip, holder in holders:
        if not vec._point_in_box(holder["x"], holder["y"], box):
            continue
        cost = _pair_geom_cost(ap, ip, holder, layout, rows, strict_page=vec._is_strict_page_row(ap))
        if cost is None:
            continue
        if best is None or cost < best[0]:
            best = (cost, ip, holder)
    if not best or best[0] > 3500.0:
        return False
    _dist, ip, holder = best
    lit = vec._extract_drawn_ip_literal(str(holder.get("text") or "")) or str(ip)
    if ap.get("visio_ip"):
        cur_canon = vec._ip_canon(str(ap.get("visio_ip") or "")) or ""
        new_canon = vec._ip_canon(ip) or ip
        if cur_canon and new_canon != cur_canon:
            layout_ap = detect_box_layout([ap])
            cur_h = None
            sid = str(ap.get("visio_ip_shape_id") or "")
            for _ip, h in holders:
                if str(h.get("shape_id") or "") == sid:
                    cur_h = h
                    break
            if cur_h:
                cur_cost = _pair_geom_cost(
                    ap,
                    str(ap.get("visio_ip") or ""),
                    cur_h,
                    layout_ap,
                    rows,
                    strict_page=vec._is_strict_page_row(ap),
                )
                if cur_cost is not None and cur_cost <= _dist + 120.0:
                    return False
    vec._commit_ap_visio_ip(
        ap,
        drawn=lit,
        from_src="dotted_box_geom",
        shape_id=str(holder.get("shape_id") or ""),
    )
    ap["ip_pair_tier"] = "enclosure_geom"
    ap["ip_geom_margin"] = round(3500.0 - _dist, 1)
    vec._ip_flag(ap, "ip_box_geometry_match")
    return True


def apply_universal_box_ip_pairing(rows: list[dict], shapes: list[dict]) -> None:
    """Geometry-first 1-to-1 IP assignment per enclosure (all sites)."""
    import visio_extract_core as vec

    if not rows or not shapes:
        return
    claimed: set[int] = set()
    boxes = vec._all_enclosure_boxes(shapes)
    aps = [r for r in rows if r.get("kind") == "ap" and r.get("x") is not None]
    for box in boxes:
        inside = [ap for ap in aps if vec._point_in_box(ap["x"], ap["y"], box)]
        if not inside:
            continue
        holders = vec._box_ip_holders(box, rows)
        if not holders:
            continue
        page = str(inside[0].get("page") or "")
        src = str(inside[0].get("source_file") or "")
        holders = list(vec._holders_in_page_client(rows, page, src, holders))
        if not holders:
            continue
        if len(inside) >= 2 and len(holders) >= 2:
            try_geometry_box_ip_assignment(
                box,
                inside,
                holders,
                rows,
                inside,
                claimed,
                replace_existing=False,
            )
        for ap in inside:
            if not ap.get("visio_ip"):
                _assign_single_ap_box_ip(box, ap, holders, rows)
    audit_visio_ip_pairing(rows, shapes)


def _holder_supports_ap(ap: dict, rows: list[dict], by_shape: dict) -> tuple[bool, str]:
    """Return (geometry_ok, reason)."""
    import visio_extract_core as vec

    if not ap.get("visio_ip"):
        return False, "missing_ip"
    vf = str(ap.get("visio_ip_from") or "")
    if vf in {"ap_text", "enclosure_firm", "ap_text_path_sync", "ap_text_stack_sync"}:
        return True, "label_firm"
    sid = str(ap.get("visio_ip_shape_id") or "")
    holder = by_shape.get(sid)
    if not holder:
        return False, "no_holder_shape"
    layout = detect_box_layout([ap])
    cost = _pair_geom_cost(
        ap,
        str(ap.get("visio_ip") or ""),
        holder,
        layout,
        rows,
        strict_page=vec._is_strict_page_row(ap),
    )
    if cost is None:
        return False, "geom_reject"
    if cost > 2200.0:
        return False, "geom_far"
    flags = str(ap.get("visio_ip_flags") or "") + str(ap.get("_visio_ip_flags_extra") or "")
    if "ip_geom_low_margin" in flags:
        return False, "low_margin"
    if vf == "dotted_box_geom":
        margin = float(ap.get("ip_geom_margin") or 0)
        if margin >= 80.0:
            return True, "geom_firm"
    if vf in {"dotted_box", "under_ap", "glue_reglue"}:
        if vec._ip_holder_under_ap_column(ap, holder):
            return True, "column_under"
    if cost <= 1200.0:
        return True, "geom_close"
    return False, "weak_geom"


def audit_visio_ip_pairing(rows: list[dict], shapes: list[dict] | None) -> None:
    """Stamp ``visio_ip_pairing_status`` for step 03 (firm / typo_only / suspect / missing)."""
    import visio_extract_core as vec

    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}
    for ap in rows or []:
        if ap.get("kind") != "ap":
            continue
        ok, reason = _holder_supports_ap(ap, rows, by_shape)
        raw = str(ap.get("visio_ip") or "")
        if not raw:
            ap["visio_ip_pairing_status"] = "missing"
            continue
        if not ok:
            ap["visio_ip_pairing_status"] = "suspect"
            ap["visio_ip_pairing_detail"] = reason
            continue
        repaired = vec._repair_glued_ipv4(raw) or vec._ip_canon(raw) or ""
        raw_compact = re.sub(r"\s+", "", raw)
        if repaired and repaired != raw_compact and not vec.IP_ADDR_RE.fullmatch(raw_compact):
            ap["visio_ip_pairing_status"] = "typo_only"
            ap["visio_ip_pairing_detail"] = f"{reason};visio_label_typo"
        else:
            ap["visio_ip_pairing_status"] = "firm"
            ap["visio_ip_pairing_detail"] = reason


def assign_before_enclosure_vote(
    rows: list[dict],
    shapes: list[dict],
    claimed: set[int] | None = None,
) -> None:
    """Legacy hook — geometry reassignment disabled (audit-only)."""


def apply_universal_box_ip_pairing(rows: list[dict], shapes: list[dict]) -> None:
    """Disabled: reassignment regressed vs 2026-11-30 10:31 extract; audit only."""
    audit_visio_ip_pairing(rows, shapes)

