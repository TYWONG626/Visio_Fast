# -*- coding: utf-8 -*-
"""11-voter IP / port elections for Visio tripod (name, port, IP).

Each voter is boolean (+1 when true). Assignment requires an odd panel (11),
a minimum pass count, and a margin over the runner-up so ties abstain.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Callable

IP_VOTER_NAMES: tuple[str, ...] = (
    "zone_warden",
    "column_under_ap",
    "x_stack_under_ap",
    "lone_ip_shape",
    "ap_label_owner",
    "shape_id_proximity",
    "floor_client_subnet",
    "sandwich_xy_iface",
    "no_multi_ip_label",
    "holder_not_duplicate",
    "tripod_port_friend",
)

PORT_VOTER_NAMES: tuple[str, ...] = (
    "zone_warden",
    "connector_arrow_to_ap",
    "inbox_closest_ap",
    "port_name_on_label",
    "port_not_other_ap",
    "valid_interface_syntax",
    "switch_host_present",
    "vertical_stack",
    "certified_pair_method",
    "no_port_range",
    "ip_column_friend",
)

# Odd count: 11 voters; need strict majority (6) and chairman on tie.
IP_MIN_PASS = 6
IP_MIN_MARGIN = 2
IP_STRICT_MULTI_MIN_PASS = 8
IP_STRICT_MULTI_MIN_MARGIN = 3

PORT_MIN_PASS = 6
PORT_MIN_MARGIN = 2


@dataclass
class IpElectionContext:
    rows: list[dict]
    shapes: list[dict]
    box: dict
    inside_aps: list[dict]
    page: str
    source_file: str
    segment_prefixes: set[str]
    client_prefixes: set[str]
    multi_holder: bool
    single_holder: bool
    strict_page: bool
    point_in_box: Callable[[float, float, dict], bool]
    ap_xy: Callable[[dict], tuple[float, float]]
    ip_prefix24: Callable[[str], str]
    lone_box_ipv4: Callable[[str], str]
    repair_glued_ipv4: Callable[[str], str]
    ip_canon: Callable[[str], str]
    own_label_ips: Callable[[str], list[str]]
    holder_subnet_penalty: Callable[..., float]
    connector_segments: list[dict] | None = None
    ctn_fill_all: bool = False
    review_relax: bool = False


def _is_strict_page_ap(ap: dict) -> bool:
    """Universal strict pages (crowded + multi-subnet drawing style), stamped
    by visio_extract_core._stamp_strict_page_flags. No site names anywhere."""
    return str(ap.get("_strict_page") or "") == "yes"


def _distance(a: tuple[float, float], b: tuple[float, float]) -> float:
    return ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2) ** 0.5


def _arrow_supports_ap_to_point(
    ap: dict,
    px: float,
    py: float,
    segments: list[dict] | None,
    ap_xy: Callable[[dict], tuple[float, float]],
    *,
    attach: float = 1.45,
    tip: float = 1.35,
) -> bool:
    if not segments:
        return False
    ax, ay = ap_xy(ap)
    for seg in segments:
        begin = seg.get("begin")
        end = seg.get("end")
        if not begin or not end:
            continue
        b = (float(begin[0]), float(begin[1]))
        e = (float(end[0]), float(end[1]))
        near_ap_at_begin = _distance((ax, ay), b) <= attach
        near_ap_at_end = _distance((ax, ay), e) <= attach
        if not (near_ap_at_begin or near_ap_at_end):
            continue
        other = e if near_ap_at_begin else b
        if _distance(other, (px, py)) <= tip:
            return True
        if not seg.get("has_arrow"):
            # Plain leader: IP may sit on the segment (horizontal run to address box).
            mx, my = (b[0] + e[0]) / 2.0, (b[1] + e[1]) / 2.0
            if _distance((mx, my), (px, py)) <= tip * 0.85:
                return True
    return False


def vote_ip_holder(
    ap: dict,
    ip: str,
    holder: dict,
    ctx: IpElectionContext,
) -> tuple[int, list[str], list[str]]:
    """Return (pass_count, passed_voter_names, failed_voter_names)."""
    passed: list[str] = []
    failed: list[str] = []
    ax, ay = ctx.ap_xy(ap)
    hx, hy = float(holder["x"]), float(holder["y"])
    text = str(holder.get("text") or "")

    def record(name: str, ok: bool) -> None:
        (passed if ok else failed).append(name)

    # 1 zone warden
    in_box = ctx.point_in_box(ax, ay, ctx.box) and ctx.point_in_box(hx, hy, ctx.box)
    record("zone_warden", in_box)

    # 2 column under AP (stack below icon, or horizontal leader from icon to IP)
    dx = abs(hx - ax)
    dy = hy - ay
    column_ok = dx <= 0.45 and -1.35 <= dy <= -0.15
    if not column_ok and abs(dy) <= 0.48 and 0.18 <= dx <= 2.35:
        column_ok = _arrow_supports_ap_to_point(
            ap,
            hx,
            hy,
            ctx.connector_segments,
            ctx.ap_xy,
            attach=1.55,
            tip=1.65,
        )
    record("column_under_ap", column_ok)

    # 3 vertical stack under AP (geometry; location-only match de-emphasized)
    x_stack_ok = dx <= 0.52 and -1.45 <= dy <= -0.10
    record("x_stack_under_ap", x_stack_ok)

    # 4 lone IP shape
    lone = ctx.lone_box_ipv4(text)
    repaired = ctx.repair_glued_ipv4(text)
    lone_ok = bool(lone) or (bool(repaired) and len(re.findall(r"\d{1,3}\.\d{1,3}\.", text)) <= 1)
    record("lone_ip_shape", lone_ok)

    # 5 ap label owner
    own = ctx.own_label_ips(str(ap.get("text") or ""))
    canon_ip = ctx.ip_canon(ip) or ip
    label_ok = bool(own) and any(ctx.ip_canon(o) == canon_ip for o in own)
    record("ap_label_owner", label_ok)

    # 6 Visio shape ID horizontal band (page draw order; uplimit gap 5)
    shape_ok = column_ok or x_stack_ok
    try:
        a_id = int(str(ap.get("shape_id") or "").strip())
        h_id = int(str(holder.get("shape_id") or "").strip())
        gap = abs(h_id - a_id)
        shape_ok = gap <= 5
        if not shape_ok and gap <= 8 and (column_ok or x_stack_ok):
            shape_ok = True
    except (TypeError, ValueError):
        pass
    record("shape_id_proximity", shape_ok)

    # 7 floor client subnet (page banner may omit an in-box /24 — trust enclosure geometry)
    pfx = ctx.ip_prefix24(ip)
    client = ctx.client_prefixes
    subnet_ok = bool(pfx) and (not client or pfx in client)
    if (
        not subnet_ok
        and in_box
        and ctx.multi_holder
        and (column_ok or x_stack_ok)
        and pfx
    ):
        subnet_ok = True
    record("floor_client_subnet", subnet_ok)

    # 8 IP between AP and paired interface (vertical Y and horizontal X)
    sandwich_ok = column_ok
    ap_name = str(ap.get("ap_name") or "")
    port_key = str(ap.get("port") or "").upper()
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    iface_y = None
    iface_x = None
    for row in ctx.rows or []:
        if row.get("kind") != "interface" or row.get("y") is None:
            continue
        if str(row.get("page") or "") != page:
            continue
        if src and str(row.get("source_file") or "") != src:
            continue
        row_name = str(row.get("ap_name") or "").strip().casefold()
        if row_name != ap_name.strip().casefold():
            continue
        if port_key and str(row.get("port") or "").upper() != port_key:
            continue
        iface_y = float(row["y"])
        if row.get("x") is not None:
            iface_x = float(row["x"])
        break
    y_ok = sandwich_ok
    if iface_y is not None:
        lo, hi = (ay, iface_y) if ay <= iface_y else (iface_y, ay)
        span = hi - lo
        slack = max(2.5, span * 0.12 + 0.4)
        slack = min(slack, 4.5)
        y_ok = (lo - slack) <= hy <= (hi + slack)
    x_ok = column_ok
    if iface_x is not None:
        lo, hi = (ax, iface_x) if ax <= iface_x else (iface_x, ax)
        span = abs(hi - lo)
        slack = max(0.85, span * 0.15 + 0.35)
        slack = min(slack, 2.2)
        x_ok = (lo - slack) <= hx <= (hi + slack)
    sandwich_ok = y_ok or (x_ok and dx <= 0.58)
    record("sandwich_xy_iface", sandwich_ok)

    # 9 no multi IP on AP label
    record("no_multi_ip_label", len(own) <= 1)

    # 10 holder unique (shape text is not two different addresses)
    raw_ips = re.findall(r"(?<!\d)(?:\d{1,3}\.){3}\d{1,3}", text)
    canons = {ctx.ip_canon(x) for x in raw_ips if x and ctx.ip_canon(x)}
    dup = len(canons) > 1
    record("holder_not_duplicate", not dup)

    # 11 port certified in same box → IP should sit with that AP
    pm = str(ap.get("pair_method") or "")
    port_ok = bool(ap.get("port")) and (
        "dotted_box" in pm or "four_line_frame" in pm or pm.startswith("connector_arrow")
    )
    record("tripod_port_friend", port_ok)

    return len(passed), passed, failed


VISIO_SHAPE_GAP_STRONG = 5  # horizontal Visio shape-id uplimit for "same AP" band


def geometry_election_weight(
    ap: dict,
    holder: dict,
    ctx: IpElectionContext,
) -> tuple[int, int, bool]:
    """Return (effective_bonus, shape_rank, hv_both_agree).

    When column (horizontal) and vertical stack both agree, add ~40% of panel
  strength (+4 on an 11-voter scale).
    """
    ax, ay = ctx.ap_xy(ap)
    hx, hy = float(holder["x"]), float(holder["y"])
    dx = abs(hx - ax)
    dy = hy - ay
    column_ok = dx <= 0.45 and -1.35 <= dy <= -0.15
    if not column_ok and abs(dy) <= 0.48 and 0.18 <= dx <= 2.35:
        column_ok = _arrow_supports_ap_to_point(
            ap,
            hx,
            hy,
            ctx.connector_segments,
            ctx.ap_xy,
            attach=1.55,
            tip=1.65,
        )
    x_stack_ok = dx <= 0.52 and -1.45 <= dy <= -0.10
    hv_both = column_ok and x_stack_ok
    bonus = 0
    if hv_both:
        bonus += 4
    elif column_ok or x_stack_ok:
        bonus += 1
    shape_rank = 0
    try:
        gap = abs(
            int(str(holder.get("shape_id") or "").strip())
            - int(str(ap.get("shape_id") or "").strip())
        )
        if gap <= VISIO_SHAPE_GAP_STRONG:
            bonus += 2
            shape_rank = 5
        elif gap <= 10:
            bonus += 1
            shape_rank = 3
        elif gap <= 20:
            shape_rank = 1
    except (TypeError, ValueError):
        pass
    if hv_both and shape_rank >= 5:
        bonus += 1
    return bonus, shape_rank, hv_both


def _shape_vote_bonus(ap: dict, holder: dict) -> int:
    """Legacy alias — prefer geometry_election_weight with context."""
    try:
        gap = abs(
            int(str(holder.get("shape_id") or "").strip())
            - int(str(ap.get("shape_id") or "").strip())
        )
        if gap <= VISIO_SHAPE_GAP_STRONG:
            return 3
        if gap <= 10:
            return 1
    except (TypeError, ValueError):
        pass
    return 0


def elect_ip_for_ap(
    ap: dict,
    holders: list[tuple[str, dict]],
    ctx: IpElectionContext,
) -> tuple[str, dict, int, int, str]:
    """Return (ip, holder, pass_count, margin, detail) or empty ip if abstain."""
    if not holders:
        return "", {}, 0, 0, "no_holders"

    scores: list[tuple[int, int, int, float, str, dict, list[str]]] = []
    for ip, holder in holders:
        pfx = ctx.ip_prefix24(ip)
        if ctx.client_prefixes and pfx and pfx not in ctx.client_prefixes:
            continue
        n_pass, passed, _failed = vote_ip_holder(ap, ip, holder, ctx)
        hx, hy = float(holder["x"]), float(holder["y"])
        dist = _distance(ctx.ap_xy(ap), (hx, hy)) * 0.25
        bonus, shape_rank, _hv = geometry_election_weight(ap, holder, ctx)
        effective = n_pass + bonus
        scores.append((effective, n_pass, shape_rank, -dist, ip, holder, passed))

    scores.sort(key=lambda item: (-item[0], -item[2], item[3]))
    if not scores:
        return "", {}, 0, 0, "no_eligible_holders"
    best = scores[0]
    second = scores[1] if len(scores) > 1 else None
    second_pass = second[1] if second else -1
    margin = best[1] - second_pass
    if margin == 0 and second and (best[2], best[3]) > (second[2], second[3]):
        margin = 1

    if ctx.review_relax:
        min_margin = 1
        min_pass = (
            max(IP_MIN_PASS, IP_STRICT_MULTI_MIN_PASS - 1)
            if ctx.strict_page and ctx.multi_holder
            else IP_MIN_PASS
        )
    elif ctx.strict_page and ctx.multi_holder:
        min_pass = IP_STRICT_MULTI_MIN_PASS
        min_margin = IP_STRICT_MULTI_MIN_MARGIN
    elif ctx.ctn_fill_all and ctx.strict_page:
        min_pass = IP_MIN_PASS
        min_margin = 1
    elif ctx.single_holder and len(holders) == 1:
        min_pass = 5
        min_margin = 1
    else:
        min_pass = IP_MIN_PASS
        min_margin = IP_MIN_MARGIN

    if best[1] < min_pass:
        return "", {}, best[1], margin, f"abstain_low_pass {best[1]}/{min_pass}"
    if margin < min_margin:
        return "", {}, best[1], margin, f"abstain_low_margin {margin}/{min_margin}"

    passed_str = "+".join(best[6][:6])
    if len(best[6]) > 6:
        passed_str += f"+{len(best[6]) - 6}"
    detail = (
        f"pass {best[1]}/11 eff {best[0]} margin {margin} "
        f"shape+{best[2]} [{passed_str}]"
    )
    return best[4], best[5], best[1], margin, detail


def elect_ip_candidates(
    ap: dict,
    holders: list[tuple[str, dict]],
    ctx: IpElectionContext,
    *,
    max_rank: int = 8,
) -> list[tuple[str, dict, int, int, str]]:
    """Ranked IP choices for one AP (for global greedy matching)."""
    if not holders:
        return []

    scored: list[tuple[int, int, int, float, str, dict, list[str]]] = []
    for ip, holder in holders:
        pfx = ctx.ip_prefix24(ip)
        if ctx.client_prefixes and pfx and pfx not in ctx.client_prefixes:
            continue
        n_pass, passed, _failed = vote_ip_holder(ap, ip, holder, ctx)
        hx, hy = float(holder["x"]), float(holder["y"])
        dist = _distance(ctx.ap_xy(ap), (hx, hy)) * 0.25
        bonus, shape_rank, _hv = geometry_election_weight(ap, holder, ctx)
        scored.append((n_pass + bonus, n_pass, shape_rank, -dist, ip, holder, passed))
    scored.sort(key=lambda item: (-item[0], -item[2], item[3]))

    if ctx.review_relax:
        min_margin = 1
        min_pass = (
            max(IP_MIN_PASS, IP_STRICT_MULTI_MIN_PASS - 1)
            if ctx.strict_page and ctx.multi_holder
            else IP_MIN_PASS
        )
    elif ctx.strict_page and ctx.multi_holder:
        min_pass = IP_STRICT_MULTI_MIN_PASS
        min_margin = IP_STRICT_MULTI_MIN_MARGIN
    elif ctx.ctn_fill_all and ctx.strict_page:
        min_pass = IP_MIN_PASS
        min_margin = 1
    elif ctx.single_holder and len(holders) == 1:
        min_pass = 5
        min_margin = 1
    else:
        min_pass = IP_MIN_PASS
        min_margin = IP_MIN_MARGIN

    out: list[tuple[str, dict, int, int, str]] = []
    for idx, (eff, n_pass, _shape, _neg_dist, ip, holder, passed) in enumerate(
        scored[:max_rank]
    ):
        second_pass = scored[idx + 1][1] if idx + 1 < len(scored) else -1
        margin = n_pass - second_pass
        if n_pass < min_pass or margin < min_margin:
            continue
        passed_str = "+".join(passed[:5])
        detail = f"pass {n_pass}/11 eff {eff} margin {margin} [{passed_str}]"
        out.append((ip, holder, n_pass, margin, detail))
    return out


def vote_port_pair(ap: dict, *, shapes: list[dict] | None = None) -> tuple[int, str]:
    """Audit port pairing after _pair_ports (11 voters)."""
    passed: list[str] = []
    pm = str(ap.get("pair_method") or "")
    port = str(ap.get("port") or "")
    switch = str(ap.get("switch_name") or "")

    def ok(name: str, cond: bool) -> None:
        if cond:
            passed.append(name)

    ok("zone_warden", "dotted_box" in pm or "four_line_frame" in pm or "same_label" in pm)
    ok("connector_arrow_to_ap", pm.startswith("connector_arrow"))
    ok("inbox_closest_ap", "column" in pm or "1x1" in pm or "match" in pm or "same_label" in pm)
    ap_name = str(ap.get("ap_name") or "")
    ok("port_name_on_label", bool(ap_name) and "/" in ap_name and "AP" in ap_name.upper())
    ok("port_not_other_ap", bool(port))
    ok("valid_interface_syntax", bool(re.search(r"(?:MU|Gi|Te|GE|Ethernet)\d", port, re.I)) or "/" in port)
    ok("switch_host_present", len(switch) > 3)
    ok("vertical_stack", "column" in pm or "1x1" in pm or "same_label" in pm)
    ok(
        "certified_pair_method",
        pm.startswith(("dotted_box", "four_line_frame", "connector_arrow", "same_label", "connector_line")),
    )
    ok("no_port_range", not re.search(r"^\d+-\d+$", port.strip()))
    ok(
        "ip_column_friend",
        bool(ap.get("visio_ip"))
        or "dotted_box" in pm
        or "four_line_frame" in pm,
    )

    n = len(passed)
    detail = f"port_pass {n}/11 " + ",".join(passed[:8])
    return n, detail


def build_ip_election_context(
    *,
    rows: list[dict],
    shapes: list[dict],
    box: dict,
    inside: list[dict],
    page: str,
    source_file: str,
    segment_prefixes: set[str],
    client_prefixes: set[str],
    multi_holder: bool,
    helpers: dict[str, Any],
    single_holder: bool = False,
    ctn_fill_all: bool = False,
    review_relax: bool = False,
) -> IpElectionContext:
    segments = helpers.get("collect_connector_segments")
    conn = segments(shapes) if segments else []
    strict_page = any(_is_strict_page_ap(ap) for ap in inside)
    return IpElectionContext(
        rows=rows,
        shapes=shapes,
        box=box,
        inside_aps=inside,
        page=page,
        source_file=source_file,
        segment_prefixes=segment_prefixes,
        client_prefixes=client_prefixes,
        multi_holder=multi_holder,
        single_holder=single_holder,
        strict_page=strict_page,
        point_in_box=helpers["point_in_box"],
        ap_xy=helpers["ap_xy"],
        ip_prefix24=helpers["ip_prefix24"],
        lone_box_ipv4=helpers["lone_box_ipv4"],
        repair_glued_ipv4=helpers["repair_glued_ipv4"],
        ip_canon=helpers["ip_canon"],
        own_label_ips=helpers["own_label_ips"],
        holder_subnet_penalty=helpers["holder_subnet_penalty"],
        connector_segments=conn,
        ctn_fill_all=ctn_fill_all,
        review_relax=review_relax,
    )