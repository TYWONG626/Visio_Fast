# -*- coding: utf-8 -*-
"""Heatmap + k-means + two-pass IP screening inside enclosures and strict pages."""

from __future__ import annotations

import math
from typing import Any

from visio_enclosure_ip import ENCLOSURE_VOTE_TIER, mark_firm_ap_ip


def _point_xy(row: dict, ap_xy) -> tuple[float, float]:
    if row.get("kind") == "ap":
        return ap_xy(row)
    return float(row["x"]), float(row["y"])


def _box_bounds(box: dict) -> tuple[float, float, float, float]:
    left = float(box.get("left") or box.get("x") or 0)
    bottom = float(box.get("bottom") or box.get("y") or 0)
    w = float(box.get("w") or box.get("width") or 1.0)
    h = float(box.get("h") or box.get("height") or 1.0)
    return left, bottom, w, h


def build_density_grid(
    box: dict,
    points: list[tuple[float, float]],
    *,
    nx: int = 5,
    ny: int = 5,
) -> list[list[int]]:
    left, bottom, w, h = _box_bounds(box)
    grid = [[0 for _ in range(nx)] for _ in range(ny)]
    for x, y in points:
        if w <= 0 or h <= 0:
            continue
        ix = min(nx - 1, max(0, int((x - left) / w * nx)))
        iy = min(ny - 1, max(0, int((y - bottom) / h * ny)))
        grid[iy][ix] += 1
    return grid


def _cell_index(box: dict, x: float, y: float, nx: int = 5, ny: int = 5) -> tuple[int, int]:
    left, bottom, w, h = _box_bounds(box)
    if w <= 0 or h <= 0:
        return 0, 0
    ix = min(nx - 1, max(0, int((x - left) / w * nx)))
    iy = min(ny - 1, max(0, int((y - bottom) / h * ny)))
    return ix, iy


def kmeans_2d(
    points: list[tuple[float, float]],
    k: int,
    *,
    max_iter: int = 24,
) -> list[int]:
    """Return cluster index (0..k-1) for each point."""
    if not points or k <= 1:
        return [0] * len(points)
    k = min(k, len(points))
    sorted_x = sorted(p[0] for p in points)
    sorted_y = sorted(p[1] for p in points)
    centroids: list[tuple[float, float]] = []
    for i in range(k):
        q = (i + 0.5) / k
        idx = min(len(sorted_x) - 1, int(q * len(sorted_x)))
        idy = min(len(sorted_y) - 1, int(q * len(sorted_y)))
        centroids.append((sorted_x[idx], sorted_y[idy]))
    labels = [0] * len(points)
    for _ in range(max_iter):
        changed = False
        for i, (x, y) in enumerate(points):
            best_j = 0
            best_d = 1e18
            for j, (cx, cy) in enumerate(centroids):
                d = (x - cx) ** 2 + (y - cy) ** 2
                if d < best_d:
                    best_d = d
                    best_j = j
            if labels[i] != best_j:
                labels[i] = best_j
                changed = True
        if not changed:
            break
        for j in range(k):
            members = [points[i] for i, lab in enumerate(labels) if lab == j]
            if members:
                centroids[j] = (
                    sum(p[0] for p in members) / len(members),
                    sum(p[1] for p in members) / len(members),
                )
    return labels


def _geometry_accepts(ap: dict, holder: dict, rows: list[dict], ap_xy) -> bool:
    import visio_extract_core as vec

    try:
        gap = abs(
            int(str(holder.get("shape_id") or "").strip())
            - int(str(ap.get("shape_id") or "").strip())
        )
    except (TypeError, ValueError):
        gap = 999
    ax, ay = ap_xy(ap)
    hx, hy = float(holder["x"]), float(holder["y"])
    dx = abs(hx - ax)
    page = str(ap.get("page") or "")
    src = str(ap.get("source_file") or "")
    _seg, client = vec._page_ip_client_context(rows, page, src)
    if vec._ip_is_management_range(str(ap.get("visio_ip") or ""), client):
        return False
    pfx = vec._ip_prefix24(str(holder.get("text") or ""))
    if not pfx:
        ip = vec._lone_box_ipv4(str(holder.get("text") or "")) or vec._repair_glued_ipv4(
            str(holder.get("text") or "")
        )
        pfx = vec._ip_prefix24(ip or "")
    if client and pfx and pfx not in client:
        return False
    ip_text = vec._lone_box_ipv4(str(holder.get("text") or "")) or str(holder.get("text") or "")
    if not vec._wireless_holder_pool_allowed(ap, ip_text):
        return False
    if gap > 22 and dx > 0.72:
        return False
    if gap > 48:
        return False
    iface = vec._paired_interface_for_ap(ap, rows)
    if iface and iface.get("y") is not None:
        fy = float(iface["y"])
        if fy < ay and not (ay - 0.5 <= hy <= ay + 0.3):
            if gap > 12:
                return False
    return True


def screen_multi_ap_enclosure(
    box: dict,
    inside: list[dict],
    rows: list[dict],
    shapes: list[dict],
    claimed: set[int],
) -> None:
    """Pass 1: heatmap cells + k-means clusters; pass 2: boxed global vote + geometry."""
    import visio_extract_core as vec
    from visio_tripod_vote import (
        build_ip_election_context,
        elect_ip_candidates,
        elect_ip_for_ap,
    )

    free = [
        ap
        for ap in inside
        if ap.get("kind") == "ap"
        and ap.get("x") is not None
        and id(ap) not in claimed
    ]
    if len(free) < 1:
        return
    holders = vec._box_ip_holders(box, rows)
    if not holders:
        return
    page = str(free[0].get("page") or "")
    src = str(free[0].get("source_file") or "")
    holders = list(vec._holders_in_page_client(rows, page, src, holders))
    if not holders:
        return

    ap_xy = vec._ap_xy
    ap_pts = [ap_xy(ap) for ap in free]
    holder_pts = [(float(h["x"]), float(h["y"])) for _, h in holders]
    all_pts = ap_pts + holder_pts
    build_density_grid(box, all_pts)
    k = min(len(free), len(holders), max(2, min(6, len(free))))
    ap_clusters = kmeans_2d(ap_pts, k)
    holder_clusters = kmeans_2d(holder_pts, k)

    segment_prefixes, client = vec._page_ip_client_context(rows, page, src)
    holder_pfx = {vec._ip_prefix24(ip) for ip, _ in holders if vec._ip_prefix24(ip)}
    multi_holder = len(free) >= 2 and len(holders) >= 2 and len(holder_pfx) >= 2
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
        helpers=vec._tripod_vote_helpers(),
        ctn_fill_all=False,
        review_relax=False,
    )
    taken_ip: set[str] = {
        vec._ip_canon(str(r.get("visio_ip") or ""))
        for r in rows
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken_ip.discard("")

    # ---- Pass 1: cluster-local election ----
    for idx, ap in enumerate(free):
        cluster = ap_clusters[idx]
        cell_ix, cell_iy = _cell_index(box, ap_pts[idx][0], ap_pts[idx][1])
        local: list[tuple[str, dict]] = []
        for j, (ip, h) in enumerate(holders):
            hcell = _cell_index(box, float(h["x"]), float(h["y"]))
            if holder_clusters[j] == cluster or hcell == (cell_ix, cell_iy):
                if client:
                    pfx = vec._ip_prefix24(ip)
                    if pfx and pfx not in client:
                        continue
                local.append((ip, h))
        if not local:
            local = list(holders)

        def _local_holder_rank(t: tuple[str, dict]) -> tuple[int, float, float, int]:
            _ip, h = t
            try:
                gap = abs(
                    int(str(h.get("shape_id") or "").strip())
                    - int(str(ap.get("shape_id") or "").strip())
                )
            except (TypeError, ValueError):
                gap = 999
            ax, ay = ap_pts[idx][0], ap_pts[idx][1]
            hx, hy = float(h["x"]), float(h["y"])
            return (gap, abs(hx - ax), abs(hy - ay), -int(str(h.get("shape_id") or "0")))

        local.sort(key=_local_holder_rank)
        min_pass = 7 if multi_holder else 6
        ip, holder, n_pass, detail = "", {}, 0, ""
        for cand_ip, cand_h, cand_pass, _m, cand_detail in elect_ip_candidates(
            ap, local, ctx, max_rank=12
        ):
            if int(cand_pass or 0) < min_pass:
                continue
            if not _geometry_accepts(ap, cand_h, rows, ap_xy):
                continue
            ip, holder, n_pass, detail = cand_ip, cand_h, cand_pass, cand_detail
            break
        if not ip:
            ip, holder, n_pass, _margin, detail = elect_ip_for_ap(ap, local, ctx)
            if ip and not _geometry_accepts(ap, holder, rows, ap_xy):
                ip = ""
        if not ip:
            continue
        canon = vec._ip_canon(ip) or ip
        if canon in taken_ip:
            continue
        vec._commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="dotted_box",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_pair_tier"] = ENCLOSURE_VOTE_TIER
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{detail};enclosure_pass1_heatmap"
        ap["_enclosure_screen_pass"] = 1
        taken_ip.add(canon)
        claimed.add(id(ap))

    # ---- Pass 2: global matching for unassigned ----
    need2 = [ap for ap in free if not ap.get("visio_ip")]
    if need2:
        vec._assign_column_ips(
            box,
            need2,
            rows,
            claimed,
            shapes,
            enclosure_screen=True,
        )
        for ap in need2:
            if ap.get("visio_ip"):
                ap["ip_pair_tier"] = ENCLOSURE_VOTE_TIER
                prev = str(ap.get("ip_vote_detail") or "")
                ap["ip_vote_detail"] = f"{prev};enclosure_pass2_vote"
                ap["_enclosure_screen_pass"] = 2
                sid = str(ap.get("visio_ip_shape_id") or "")
                holder = next(
                    (h for ip, h in holders if str(h.get("shape_id") or "") == sid),
                    None,
                )
                if holder and not _geometry_accepts(ap, holder, rows, ap_xy):
                    vec._strip_ap_visio_ip(ap, audit="enclosure_geom_reject")
                    ap["ip_vote_detail"] = f"{ap.get('ip_vote_detail')};geom_reject"


def screen_ctn_wireless_page(
    rows: list[dict],
    shapes: list[dict],
    *,
    page: str,
    source_file: str,
) -> None:
    """Page-level heatmap screen for crowded strict wireless pages (not inside a 1-AP firm box)."""
    import visio_extract_core as vec
    from visio_enclosure_ip import is_firm_ap_ip
    from visio_tripod_vote import build_ip_election_context, elect_ip_candidates

    aps = [
        r
        for r in rows
        if r.get("kind") == "ap"
        and vec._is_strict_page_row(r)
        and r.get("x") is not None
        and str(r.get("page") or "") == page
        and str(r.get("source_file") or "") == source_file
        and not is_firm_ap_ip(r)
    ]
    if len(aps) < 2:
        return
    raw_holders = vec._ctn_page_ip_holders(rows, page, source_file)
    holders = vec._holders_in_page_client(rows, page, source_file, raw_holders)
    if len(holders) < 2 and len(raw_holders) < 2:
        return
    if len(holders) < 2:
        holders = list(raw_holders)
    all_page_aps = [
        r
        for r in rows
        if r.get("kind") == "ap"
        and vec._is_strict_page_row(r)
        and r.get("x") is not None
        and str(r.get("page") or "") == page
        and str(r.get("source_file") or "") == source_file
    ]
    box = vec._page_vote_box(aps[0], rows)
    ap_xy = vec._ap_xy
    ap_pts = [ap_xy(ap) for ap in aps]
    holder_pts = [(float(h["x"]), float(h["y"])) for _, h in holders]
    k = min(len(aps), len(holders), max(2, min(8, len(aps) // 2 + 1)))
    ap_clusters = kmeans_2d(ap_pts, k)
    holder_clusters = kmeans_2d(holder_pts, k)
    _seg, client = vec._page_ip_client_context(rows, page, source_file)
    multi_holder = True
    ctx = build_ip_election_context(
        rows=rows,
        shapes=shapes or [],
        box=box,
        inside=aps,
        page=page,
        source_file=source_file,
        segment_prefixes=set(vec._page_segment_prefixes(rows, page, source_file)),
        client_prefixes=client,
        multi_holder=multi_holder,
        helpers=vec._tripod_vote_helpers(),
        ctn_fill_all=False,
        review_relax=True,
    )
    taken: set[str] = {
        vec._ip_canon(str(r.get("visio_ip") or ""))
        for r in rows
        if r.get("kind") == "ap" and r.get("visio_ip") and not is_firm_ap_ip(r)
    }
    taken.discard("")

    if not aps[0].get("_ctn_page_screened"):
        for ap in aps:
            ip_cur = str(ap.get("visio_ip") or "")
            if vec._ip_is_management_range(ip_cur, client):
                vec._strip_ap_visio_ip(ap, audit="ctn_page_bad_segment")
            elif ip_cur and client:
                pfx0 = vec._ip_prefix24(ip_cur)
                if pfx0 and pfx0 not in client:
                    vec._strip_ap_visio_ip(ap, audit="ctn_page_off_client")
            elif ip_cur:
                holder0 = vec._ip_holder_row_for_ap(ap, rows)
                if holder0 and not _geometry_accepts(ap, holder0, rows, ap_xy):
                    vec._strip_ap_visio_ip(ap, audit="ctn_page_geom_snatch")
        for ap in aps:
            ap["_ctn_page_screened"] = True

    for ap in aps:
        if ap.get("visio_ip"):
            continue
        idx = aps.index(ap)
        cluster = ap_clusters[idx] if idx < len(ap_clusters) else 0
        local = [
            (ip, h)
            for j, (ip, h) in enumerate(holders)
            if holder_clusters[j] == cluster
        ]
        if not local:
            local = list(holders)
        best_ip, best_h, best_pass, best_detail = "", {}, 0, ""
        for cand_ip, cand_h, cand_pass, _m, cand_detail in elect_ip_candidates(
            ap, local, ctx, max_rank=16
        ):
            if int(cand_pass or 0) < 7:
                continue
            if not _geometry_accepts(ap, cand_h, rows, ap_xy):
                continue
            best_ip, best_h, best_pass, best_detail = (
                cand_ip,
                cand_h,
                cand_pass,
                cand_detail,
            )
            break
        if not best_ip:
            continue
        canon = vec._ip_canon(best_ip) or best_ip
        if canon in taken:
            continue
        vec._commit_ap_visio_ip(
            ap,
            drawn=best_ip,
            from_src="under_ap",
            shape_id=str(best_h.get("shape_id") or ""),
        )
        ap["ip_pair_tier"] = "page_heatmap"
        ap["ip_vote_pass"] = best_pass
        ap["ip_vote_detail"] = f"{best_detail};ctn_page_heatmap_pass1"
        taken.add(canon)

    # Pass 2: remaining blanks — column candidates with geometry only
    for ap in aps:
        if ap.get("visio_ip"):
            continue
        for score, ip, h in vec._ctn_column_ip_candidates(ap, holders, rows):
            if score > 5.5:
                break
            if not _geometry_accepts(ap, h, rows, ap_xy):
                continue
            canon = vec._ip_canon(ip) or ip
            if canon in taken:
                continue
            vec._commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(h.get("shape_id") or ""),
            )
            ap["ip_pair_tier"] = "page_heatmap"
            ap["ip_vote_detail"] = "ctn_page_heatmap_pass2"
            taken.add(canon)
            break

    # Pass 3: abstaining rows — subnet + column/score only (still in client /24)
    from visio_tripod_vote import elect_ip_for_ap

    ctx3 = build_ip_election_context(
        rows=rows,
        shapes=shapes or [],
        box=box,
        inside=aps,
        page=page,
        source_file=source_file,
        segment_prefixes=set(vec._page_segment_prefixes(rows, page, source_file)),
        client_prefixes=client,
        multi_holder=multi_holder,
        helpers=vec._tripod_vote_helpers(),
        ctn_fill_all=False,
        review_relax=True,
    )
    from visio_enclosure_ip import is_protected_ip_row

    for ap in aps:
        if ap.get("visio_ip"):
            continue
        ip, holder, n_pass, _m, detail = elect_ip_for_ap(ap, holders, ctx3)
        if not ip or int(n_pass or 0) < 6:
            continue
        pfx = vec._ip_prefix24(ip)
        if client and pfx and pfx not in client:
            continue
        canon = vec._ip_canon(ip) or ip
        if canon in taken:
            owner = None
            for other in rows:
                if other is ap or other.get("kind") != "ap":
                    continue
                if str(other.get("page") or "") != page:
                    continue
                if str(other.get("source_file") or "") != source_file:
                    continue
                if (vec._ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
                    continue
                owner = other
                break
            if owner and not is_protected_ip_row(owner):
                oh = vec._ip_holder_row_for_ap(owner, rows)
                if oh and not _geometry_accepts(owner, oh, rows, ap_xy):
                    vec._strip_ap_visio_ip(owner, audit="ctn_page_pass3_steal")
                    taken.discard(canon)
                else:
                    continue
            else:
                continue
        ax, _ = ap_xy(ap)
        hx = float(holder["x"])
        if int(n_pass or 0) < 8 and abs(hx - ax) > 1.35:
            continue
        vec._commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_pair_tier"] = "page_heatmap"
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"{detail};ctn_page_pass3"
        taken.add(canon)

    _ctn_page_geometry_rematch(
        rows,
        shapes,
        page=page,
        source_file=source_file,
        aps=aps,
        holders=holders,
        ctx=ctx3,
        ap_xy=ap_xy,
    )
    # (hardcoded per-AP subnet submatch deleted — page client /24s still apply)


def _ctn_page_geometry_rematch(
    rows: list[dict],
    shapes: list[dict],
    *,
    page: str,
    source_file: str,
    aps: list[dict],
    holders: list[tuple[str, dict]],
    ctx: Any,
    ap_xy,
) -> None:
    """Global 1:1 rematch on crowded wireless pages (fixes adjacent AP swaps)."""
    import visio_extract_core as vec
    from visio_enclosure_ip import is_firm_ap_ip, is_protected_ip_row
    from visio_tripod_vote import geometry_election_weight, vote_ip_holder

    def _rf_ap(ap: dict) -> bool:
        label = f"{ap.get('ap_name') or ''}|{ap.get('name') or ''}|{ap.get('hostname') or ''}"
        u = label.upper()
        return "RF_" in u or "GYM" in u or "CANTEEN" in u

    targets = [
        ap
        for ap in aps
        if ap.get("x") is not None and not is_firm_ap_ip(ap) and (_rf_ap(ap) or not ap.get("visio_ip"))
    ]
    if len(targets) < 2 or len(holders) < 2:
        return

    edges: list[tuple] = []
    min_pass = 7
    for ap in targets:
        cur = str(ap.get("visio_ip") or "")
        need = vec._rf_ip_prefix_for_ap(ap)
        if need and cur and not cur.startswith(need):
            vec._strip_ap_visio_ip(ap, audit="ctn_geom_rematch_bad_rf_subnet")
        for ip, h in holders:
            if not vec._wireless_holder_pool_allowed(ap, ip):
                continue
            n_pass, _passed, _failed = vote_ip_holder(ap, ip, h, ctx)
            if int(n_pass or 0) < min_pass:
                continue
            if not _geometry_accepts(ap, h, rows, ap_xy):
                continue
            bonus, shape_rank, hv = geometry_election_weight(ap, h, ctx)
            eff = int(n_pass) + int(bonus)
            col_sc = 99.0
            for score, cip, _ch in vec._ctn_column_ip_candidates(ap, holders, rows)[:4]:
                if cip == ip:
                    col_sc = score
                    break
            edges.append(
                (-eff, not hv, -shape_rank, col_sc, id(ap), ip, h, n_pass, bonus)
            )
    if not edges:
        return
    edges.sort()
    used_ap: set[int] = set()
    used_ip: set[str] = set()
    plan: dict[int, tuple[str, dict, int, int]] = {}
    for tup in edges:
        _neff, _hv, _sr, _col, ap_id, ip, h, n_pass, bonus = tup
        if ap_id in used_ap:
            continue
        canon = vec._ip_canon(ip) or ip
        if canon in used_ip:
            continue
        used_ap.add(ap_id)
        used_ip.add(canon)
        plan[ap_id] = (ip, h, n_pass, bonus)

    ap_by_id = {id(ap): ap for ap in targets}
    for ap_id, (ip, holder, n_pass, bonus) in plan.items():
        ap = ap_by_id.get(ap_id)
        if not ap:
            continue
        canon = vec._ip_canon(ip) or ip
        cur = vec._ip_canon(str(ap.get("visio_ip") or "")) or ""
        if cur == canon:
            continue
        if cur:
            cur_h = vec._ip_holder_row_for_ap(ap, rows)
            if cur_h:
                _nb, rank_cur, hv_cur = geometry_election_weight(ap, cur_h, ctx)
                new_eff = int(n_pass) + int(bonus)
                try:
                    cur_pass = int(ap.get("ip_vote_pass") or 0)
                except (TypeError, ValueError):
                    cur_pass = 0
                cur_eff = cur_pass + _nb
                if is_protected_ip_row(ap) and new_eff <= cur_eff + 1 and rank_cur >= 4:
                    continue
        if canon:
            for other in rows:
                if other is ap or other.get("kind") != "ap":
                    continue
                if str(other.get("page") or "") != page:
                    continue
                if str(other.get("source_file") or "") != source_file:
                    continue
                if (vec._ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
                    continue
                if is_protected_ip_row(other) and is_firm_ap_ip(other):
                    continue
                vec._strip_ap_visio_ip(other, audit="ctn_geom_rematch_steal")
        vec._commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(holder.get("shape_id") or ""),
        )
        ap["ip_pair_tier"] = "page_heatmap"
        ap["ip_vote_pass"] = n_pass
        ap["ip_vote_detail"] = f"ctn_geom_rematch;bonus={bonus}"


def _recover_dotted_port_blanks(
    rows: list[dict],
    shapes: list[dict],
    *,
    page: str,
    source_file: str,
) -> None:
    """Certified dotted-box ports still blank after heatmap passes."""
    import visio_extract_core as vec
    from visio_enclosure_ip import mark_firm_ap_ip

    boxes = vec._all_enclosure_boxes(shapes)
    aps = [
        r
        for r in rows or []
        if r.get("kind") == "ap"
        and vec._is_strict_page_row(r)
        and not r.get("visio_ip")
        and r.get("port")
        and str(r.get("page") or "") == page
        and str(r.get("source_file") or "") == source_file
        and (
            str(r.get("pair_method") or "").startswith("dotted_box")
            or str(r.get("pair_method") or "").startswith("four_line_frame")
        )
    ]
    if not aps or not boxes:
        return
    holders_page = vec._holders_in_page_client(
        rows, page, source_file, vec._ctn_page_ip_holders(rows, page, source_file)
    )
    taken = {
        vec._ip_canon(str(r.get("visio_ip") or ""))
        for r in rows
        if r.get("kind") == "ap" and r.get("visio_ip")
    }
    taken.discard("")
    page_aps = [r for r in rows if r.get("kind") == "ap"]
    for ap in aps:
        for box in boxes:
            if not vec._point_in_box(ap["x"], ap["y"], box):
                continue
            inside = [
                r
                for r in rows
                if r.get("kind") == "ap"
                and r.get("x") is not None
                and vec._point_in_box(r["x"], r["y"], box)
            ]
            in_box = [h for h in holders_page if vec._point_in_box(h[1]["x"], h[1]["y"], box)]
            if len(inside) == 1 and len(in_box) == 1:
                ip, holder = in_box[0]
                canon = vec._ip_canon(ip) or ip
                if canon in taken:
                    continue
                vec._commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src="enclosure_firm",
                    shape_id=str(holder.get("shape_id") or ""),
                )
                mark_firm_ap_ip(ap, detail="recover_1ap_box")
                taken.add(canon)
                break
            vec._reglue_lone_ip_under_ap(ap, page_aps, rows, boxes=[box])
            if ap.get("visio_ip"):
                ap["ip_pair_tier"] = "page_heatmap"
                break
        if ap.get("visio_ip"):
            continue
        pools = [
            holders_page,
            list(vec._ctn_page_ip_holders(rows, page, source_file)),
        ]
        for pool in pools:
            if not pool:
                continue
            ranked = vec._ctn_column_ip_candidates(ap, pool, rows)
            for score, ip, holder in ranked[:10]:
                if score > 8.5:
                    break
                canon = vec._ip_canon(ip) or ip
                if canon in taken:
                    continue
                client = vec._client_segment_prefixes(
                    vec._page_segment_prefixes(rows, page, source_file)
                )
                pfx = vec._ip_prefix24(ip)
                if client and pfx and pfx not in client:
                    continue
                vec._commit_ap_visio_ip(
                    ap,
                    drawn=ip,
                    from_src="under_ap",
                    shape_id=str(holder.get("shape_id") or ""),
                )
                ap["ip_pair_tier"] = "page_heatmap"
                ap["ip_vote_detail"] = "recover_dotted_column"
                taken.add(canon)
                break
            if ap.get("visio_ip"):
                break
        if ap.get("visio_ip"):
            continue
        ax, ay = ap_xy(ap)
        nearest: tuple[float, str, dict] | None = None
        for ip, h in holders_page or vec._ctn_page_ip_holders(rows, page, source_file):
            pfx = vec._ip_prefix24(ip)
            if client and pfx and pfx not in client:
                continue
            canon = vec._ip_canon(ip) or ip
            if canon in taken:
                continue
            d = abs(float(h["x"]) - ax) + abs(float(h["y"]) - ay)
            if d > 2.8:
                continue
            if nearest is None or d < nearest[0]:
                nearest = (d, ip, h)
        if nearest:
            _d, ip, holder = nearest
            vec._commit_ap_visio_ip(
                ap,
                drawn=ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_pair_tier"] = "page_heatmap"
            ap["ip_vote_detail"] = "recover_dotted_nearest"
            taken.add(vec._ip_canon(ip) or ip)


def _maybe_steal_ip(
    rows,
    ap,
    ip,
    page,
    source_file,
    taken,
    vec,
    is_protected_ip_row,
) -> bool:
    canon = vec._ip_canon(ip) or ip
    for other in rows or []:
        if other is ap or other.get("kind") != "ap":
            continue
        if str(other.get("page") or "") != page:
            continue
        if str(other.get("source_file") or "") != source_file:
            continue
        if (vec._ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
            continue
        if is_protected_ip_row(other):
            return False
        vec._strip_ap_visio_ip(other, audit="final_scrub_steal")
        taken.discard(canon)
        return True
    return False


def final_scrub_off_client_ips(rows: list[dict], shapes: list[dict]) -> None:
    """Last resort: drop mgmt/wrong segment and refill from client column on page."""
    import visio_extract_core as vec
    from visio_enclosure_ip import is_protected_ip_row

    for ap in rows or []:
        if ap.get("kind") != "ap" or not vec._is_strict_page_row(ap) or ap.get("x") is None:
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        _seg, client = vec._page_ip_client_context(rows, page, src)
        ip = str(ap.get("visio_ip") or "")
        pfx = vec._ip_prefix24(ip) if ip else ""
        need_rf = vec._rf_ip_prefix_for_ap(ap)
        if is_protected_ip_row(ap) and not (
            need_rf and ip and not ip.startswith(need_rf)
        ):
            continue
        bad = (
            vec._ip_is_management_range(ip, client)
            or (client and pfx and pfx not in client)
            or bool(need_rf and ip and not ip.startswith(need_rf))
        )
        needs_fill = not ip
        if not needs_fill and "wireless" not in page.casefold():
            continue
        if ip and not bad:
            continue
        if ip and bad:
            vec._strip_ap_visio_ip(ap, audit="final_off_client_scrub")
        if ap.get("visio_ip") and not bad:
            continue
        raw_h = vec._ctn_page_ip_holders(rows, page, src)
        holders = list(vec._holders_in_page_client(rows, page, src, raw_h))
        if not holders:
            holders = list(raw_h)
        if ap.get("x") is None or not holders:
            continue
        ranked = vec._ctn_column_ip_candidates(ap, holders, rows)
        taken = {
            vec._ip_canon(str(r.get("visio_ip") or ""))
            for r in rows
            if r.get("kind") == "ap" and r.get("visio_ip") and r is not ap
        }
        for score, cand_ip, holder in ranked[:12]:
            if score > 9.0:
                break
            if not vec._wireless_holder_pool_allowed(ap, cand_ip):
                continue
            canon = vec._ip_canon(cand_ip) or cand_ip
            if canon in taken and not _maybe_steal_ip(
                rows, ap, cand_ip, page, src, taken, vec, is_protected_ip_row
            ):
                continue
            if canon in taken:
                continue
            vec._commit_ap_visio_ip(
                ap,
                drawn=cand_ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_pair_tier"] = "page_heatmap"
            ap["ip_vote_detail"] = "final_scrub_refill"
            break
        if ap.get("visio_ip"):
            continue
        from visio_tripod_vote import build_ip_election_context, elect_ip_for_ap

        box = vec._page_vote_box(ap, rows)
        ctx_f = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=box,
            inside=[r for r in rows if r.get("kind") == "ap" and str(r.get("page") or "") == page],
            page=page,
            source_file=src,
            segment_prefixes=set(vec._page_segment_prefixes(rows, page, src)),
            client_prefixes=client,
            multi_holder=True,
            helpers=vec._tripod_vote_helpers(),
            review_relax=True,
        )
        el_ip, el_h, el_pass, _, el_d = elect_ip_for_ap(ap, holders, ctx_f)
        if el_ip and not vec._wireless_holder_pool_allowed(ap, el_ip):
            el_ip = ""
        if el_ip and int(el_pass or 0) >= 6:
            canon = vec._ip_canon(el_ip) or el_ip
            if canon not in taken or _maybe_steal_ip(
                rows, ap, el_ip, page, src, taken, vec, is_protected_ip_row
            ):
                if canon in taken:
                    pass
                else:
                    vec._commit_ap_visio_ip(
                        ap,
                        drawn=el_ip,
                        from_src="under_ap",
                        shape_id=str(el_h.get("shape_id") or ""),
                    )
                    ap["ip_pair_tier"] = "page_heatmap"
                    ap["ip_vote_pass"] = el_pass
                    ap["ip_vote_detail"] = f"{el_d};final_scrub_elect"
                    taken.add(canon)
        if ap.get("visio_ip"):
            continue
        ax, ay = vec._ap_xy(ap)
        best_nearest: tuple[float, str, dict] | None = None
        for cand_ip, holder in holders:
            if not vec._wireless_holder_pool_allowed(ap, cand_ip):
                continue
            canon = vec._ip_canon(cand_ip) or cand_ip
            pfx_c = vec._ip_prefix24(cand_ip)
            if client and pfx_c and pfx_c not in client:
                continue
            if canon in taken and not _maybe_steal_ip(
                rows, ap, cand_ip, page, src, taken, vec, is_protected_ip_row
            ):
                continue
            if canon in taken:
                continue
            d = abs(float(holder["x"]) - ax) + abs(float(holder["y"]) - ay)
            if d > 5.5:
                continue
            if best_nearest is None or d < best_nearest[0]:
                best_nearest = (d, cand_ip, holder)
        if best_nearest:
            _d, cand_ip, holder = best_nearest
            vec._commit_ap_visio_ip(
                ap,
                drawn=cand_ip,
                from_src="under_ap",
                shape_id=str(holder.get("shape_id") or ""),
            )
            ap["ip_pair_tier"] = "page_heatmap"
            ap["ip_vote_detail"] = "final_scrub_nearest"

    _ctn_rf_fixup_all_wireless_pages(rows, shapes)


def _ctn_page_shape_gap_rematch(
    rows: list[dict],
    *,
    page: str,
    source_file: str,
    aps: list[dict],
    raw_holders: list[tuple[str, dict]],
    ap_xy,
) -> None:
    """Prefer AP↔IP pairs whose Visio shape IDs are within the strong horizontal band.

    Universal step-up rules (no site names):

    - Strip: a pair is stripped only when its IP holder sits far outside the
      AP's shape-ID neighbourhood (gap >= 9) while the earlier voting round
      gave it a clear pass (>= 9 votes, margin >= 2) — the signature of a
      confidently *wrong* vote this pass exists to fix — or when the IP is
      provably off the page's documented client /24s.
    - Re-assign: only blank rows or rows with a weak mandate (< 9 votes)
      receive a new IP. A confidently voted row is never overwritten.
    - Steal: an IP currently held by a confidently voted row is never taken
      for another AP; weak holders can be displaced.
    """
    import re as _re

    import visio_extract_core as vec
    from visio_enclosure_ip import is_firm_ap_ip
    from visio_tripod_vote import VISIO_SHAPE_GAP_STRONG

    STRIP_GAP_MIN = 9  # holder far outside the AP's shape-ID neighbourhood
    CONFIDENT_VOTES = 9  # a clear pass in the earlier voting rounds

    def _votes(ap: dict) -> int:
        try:
            return int(ap.get("ip_vote_pass") or 0)
        except (TypeError, ValueError):
            return 0

    def _margin(ap: dict) -> int:
        m = _re.search(r"margin (\d+)", str(ap.get("ip_vote_detail") or ""))
        return int(m.group(1)) if m else 0

    targets = [
        ap
        for ap in aps
        if ap.get("x") is not None and ap.get("kind") == "ap" and not is_firm_ap_ip(ap)
    ]
    if not targets or not raw_holders:
        return
    for ap in targets:
        cur = str(ap.get("visio_ip") or "")
        need = vec._rf_ip_prefix_for_ap(ap)
        if need and cur and not cur.startswith(need):
            vec._strip_ap_visio_ip(ap, audit="ctn_shape_gap_bad_subnet")
            continue
        if not cur:
            continue
        try:
            a_sid = int(str(ap.get("shape_id") or "").strip())
        except (TypeError, ValueError):
            continue
        holder = vec._ip_holder_row_for_ap(ap, rows)
        if not holder:
            # Universal: strip only when the current IP is provably off the
            # page's documented client /24s (no hardcoded ranges).
            if vec._ap_visio_ip_off_client(ap, rows):
                vec._strip_ap_visio_ip(ap, audit="ctn_shape_gap_off_client")
            continue
        try:
            gap = abs(int(str(holder.get("shape_id") or "").strip()) - a_sid)
        except (TypeError, ValueError):
            gap = 99
        if gap >= STRIP_GAP_MIN and _votes(ap) >= CONFIDENT_VOTES and _margin(ap) >= 2:
            vec._strip_ap_visio_ip(ap, audit="ctn_shape_gap_far")

    edges: list[tuple] = []
    for ap in targets:
        if ap.get("visio_ip") and _votes(ap) >= CONFIDENT_VOTES:
            continue  # confidently voted: never overwritten
        try:
            a_sid = int(str(ap.get("shape_id") or "").strip())
        except (TypeError, ValueError):
            continue
        for ip, h in raw_holders:
            if not vec._wireless_holder_pool_allowed(ap, ip):
                continue
            try:
                gap = abs(int(str(h.get("shape_id") or "").strip()) - a_sid)
            except (TypeError, ValueError):
                continue
            if gap > VISIO_SHAPE_GAP_STRONG:
                continue
            if not _geometry_accepts(ap, h, rows, ap_xy):
                continue
            col_sc = 99.0
            for score, cip, _ in vec._ctn_column_ip_candidates(ap, raw_holders, rows)[:4]:
                if cip == ip:
                    col_sc = score
                    break
            edges.append((gap, col_sc, id(ap), ip, h))
    edges.sort()
    used_ap: set[int] = set()
    used_ip: set[str] = set()
    for gap, _col, ap_id, ip, h in edges:
        if ap_id in used_ap:
            continue
        canon = vec._ip_canon(ip) or ip
        if canon in used_ip:
            continue
        ap = next(a for a in targets if id(a) == ap_id)
        steal_from: list[dict] = []
        blocked = False
        for other in rows:
            if other is ap or other.get("kind") != "ap":
                continue
            if str(other.get("page") or "") != page:
                continue
            if str(other.get("source_file") or "") != source_file:
                continue
            if (vec._ip_canon(str(other.get("visio_ip") or "")) or "") != canon:
                continue
            if _votes(other) >= CONFIDENT_VOTES:
                blocked = True  # never displace a confident holder
                break
            steal_from.append(other)
        if blocked:
            continue
        used_ap.add(ap_id)
        used_ip.add(canon)
        for other in steal_from:
            vec._strip_ap_visio_ip(other, audit="ctn_shape_gap_steal")
        vec._commit_ap_visio_ip(
            ap,
            drawn=ip,
            from_src="under_ap",
            shape_id=str(h.get("shape_id") or ""),
        )
        ap["ip_pair_tier"] = "page_heatmap"
        ap["ip_vote_detail"] = f"ctn_shape_gap_{gap}"


def _ctn_rf_fixup_all_wireless_pages(rows: list[dict], shapes: list[dict]) -> None:
    import visio_extract_core as vec
    from visio_enclosure_ip import is_firm_ap_ip
    from visio_tripod_vote import build_ip_election_context

    seen: set[tuple[str, str]] = set()
    ap_xy = vec._ap_xy
    for ap in rows or []:
        if ap.get("kind") != "ap" or not vec._is_strict_page_row(ap):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        if "wireless" not in page.casefold():
            continue
        key = (src, page)
        if key in seen:
            continue
        seen.add(key)
        aps = [
            r
            for r in rows
            if r.get("kind") == "ap"
            and str(r.get("page") or "") == page
            and str(r.get("source_file") or "") == src
            and r.get("x") is not None
        ]
        raw_h = vec._ctn_page_ip_holders(rows, page, src)
        holders = list(vec._holders_in_page_client(rows, page, src, raw_h))
        if not holders:
            holders = list(raw_h)
        if not aps or not raw_h:
            continue
        _seg, client = vec._page_ip_client_context(rows, page, src)
        ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes or [],
            box=vec._page_vote_box(aps[0], rows),
            inside=aps,
            page=page,
            source_file=src,
            segment_prefixes=set(vec._page_segment_prefixes(rows, page, src)),
            client_prefixes=client,
            multi_holder=True,
            helpers=vec._tripod_vote_helpers(),
            ctn_fill_all=False,
            review_relax=True,
        )
        _ctn_page_shape_gap_rematch(
            rows,
            page=page,
            source_file=src,
            aps=aps,
            raw_holders=raw_h,
            ap_xy=ap_xy,
        )


def apply_full_ctn_page_screens(rows: list[dict], shapes: list[dict]) -> None:
    import visio_extract_core as vec

    seen: set[tuple[str, str]] = set()
    for ap in rows or []:
        if ap.get("kind") != "ap" or not vec._is_strict_page_row(ap):
            continue
        page = str(ap.get("page") or "")
        src = str(ap.get("source_file") or "")
        key = (src, page)
        if key in seen:
            continue
        seen.add(key)
        if not vec._ctn_page_is_crowded(rows, page, src):
            continue
        if "wireless" not in page.casefold() and "wireless" not in page.lower():
            continue
        screen_ctn_wireless_page(rows, shapes, page=page, source_file=src)
        _recover_dotted_port_blanks(rows, shapes, page=page, source_file=src)