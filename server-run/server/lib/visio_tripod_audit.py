# -*- coding: utf-8 -*-
"""Post-pipeline audit export: voters, shape-ID geometry, heatmap, election ranks."""

from __future__ import annotations

from typing import Any

from visio_enclosure_screen import _cell_index, build_density_grid, kmeans_2d
from visio_tripod_vote import (
    IP_MIN_MARGIN,
    IP_MIN_PASS,
    IP_VOTER_NAMES,
    PORT_VOTER_NAMES,
    VISIO_SHAPE_GAP_STRONG,
    build_ip_election_context,
    elect_ip_candidates,
    geometry_election_weight,
    vote_ip_holder,
    vote_port_pair,
)

IP_AUDIT_COLUMNS = [
    "source_file",
    "page",
    "ap_name",
    "ap_shape_id",
    "visio_ip",
    "visio_ip_shape_id",
    "visio_ip_from",
    "ip_pair_tier",
    "visio_ip_flags",
    "ip_vote_detail",
    "port_pair_method",
    "port_nearest_location",
    "ap_x",
    "ap_y",
    "holder_x",
    "holder_y",
    "geom_dx",
    "geom_dy",
    "vote_column_under_ap",
    "vote_x_stack_under_ap",
    "vote_hv_both",
    "shape_id_signed_delta",
    "shape_id_abs_gap",
    "shape_id_band",
    "nearest_ip_shape_id",
    "nearest_ip",
    "nearest_signed_delta",
    "nearest_abs_gap",
    "runner_ip_shape_id",
    "runner_ip",
    "runner_signed_delta",
    "ip_vote_pass",
    "ip_vote_passed",
    "ip_vote_failed",
    "geom_election_bonus",
    "geom_shape_rank",
    "election_effective",
    "ip_voters_failed_count",
    "enclosure_box_index",
    "enclosure_ap_count",
    "enclosure_ip_count",
    "closet_band",
    "column_partition",
    "column_partition_size",
    "column_slack",
    "box_shape_id_inversions",
    "horizontal_column_reconcile_skipped",
    "heatmap_grid",
    "heatmap_ap_cell",
    "heatmap_ip_cell",
    "heatmap_same_cell",
    "heatmap_cell_counts",
    "kmeans_cluster",
    "kmeans_k",
    "candidate_rank1",
    "candidate_rank2",
    "candidate_rank3",
    "port_vote_pass",
    "port_vote_detail",
]

RULES_REFERENCE_ROWS = [
    ("layer", "rule_id", "what_it_does", "vote_weight_pct", "notes"),
    (
        "port_tier",
        "dotted_box_*",
        "AP↔port inside dashed rectangle",
        "—",
        "Highest port tier; skips nearest_location",
    ),
    (
        "port_tier",
        "four_line_frame_*",
        "AP↔port inside 4-line frame",
        "—",
        "Same tier family as dotted_box",
    ),
    (
        "port_tier",
        "same_label",
        "Port text embedded in AP label",
        "—",
        "Exact / high confidence",
    ),
    (
        "port_tier",
        "connector_arrow_*",
        "Arrow from AP to interface",
        "—",
        "Skipped for unpaired multi-AP box members",
    ),
    (
        "port_tier",
        "connector_line_*",
        "Elbow / line connector",
        "—",
        "Weaker geometry",
    ),
    (
        "port_tier",
        "nearest_location",
        "Unique nearest AP↔port on page",
        "—",
        "Last resort; not used for IPs in multi-AP boxes",
    ),
    (
        "ip_tier",
        "enclosure_firm",
        "1 AP + 1 IP in enclosure",
        "—",
        "Protected; voters not re-run",
    ),
    (
        "ip_tier",
        "enclosure_vote",
        "Multi-AP box inner vote",
        "—",
        "Before page-wide fill",
    ),
    (
        "ip_tier",
        "page_vote",
        "Page column / voter fill",
        "—",
        "After box rules",
    ),
    (
        "ip_tier",
        "page_heatmap",
        "Heatmap + k-means screen (strict page)",
        "—",
        "visio_enclosure_screen",
    ),
    (
        "ip_voter",
        "zone_warden",
        "AP + IP holder inside vote box",
        "9.09",
        "1 of 11 boolean voters",
    ),
    (
        "ip_voter",
        "column_under_ap",
        "IP under AP (dx≤0.45, dy band) or leader",
        "9.09",
        "Unlocks geometry bonus +1..+7",
    ),
    (
        "ip_voter",
        "x_stack_under_ap",
        "Tight vertical stack under icon",
        "9.09",
        "With column → +4 bonus (~36% lift on 11)",
    ),
    (
        "ip_voter",
        "lone_ip_shape",
        "Holder text is lone IPv4",
        "9.09",
        "",
    ),
    (
        "ip_voter",
        "ap_label_owner",
        "IP matches text on AP shape",
        "9.09",
        "",
    ),
    (
        "ip_voter",
        "shape_id_proximity",
        "Visio ID gap ≤5 (≤8 if column/stack)",
        "9.09",
        "Not “nearest ID wins” alone",
    ),
    (
        "ip_voter",
        "floor_client_subnet",
        "IP /24 on page client banner",
        "9.09",
        "",
    ),
    (
        "ip_voter",
        "sandwich_xy_iface",
        "IP between AP and interface Y/X",
        "9.09",
        "Often passes without column lock",
    ),
    (
        "ip_voter",
        "no_multi_ip_label",
        "AP label has ≤1 IP",
        "9.09",
        "",
    ),
    (
        "ip_voter",
        "holder_not_duplicate",
        "Holder has one canonical IP",
        "9.09",
        "",
    ),
    (
        "ip_voter",
        "tripod_port_friend",
        "Certified port pairing method",
        "9.09",
        "",
    ),
    (
        "ip_election",
        "min_pass",
        f"Need ≥{IP_MIN_PASS}/11 passes",
        "54.5",
        "Majority of panel",
    ),
    (
        "ip_election",
        "min_margin",
        f"Runner-up ≤ pass−{IP_MIN_MARGIN}",
        "—",
        "Abstain on ties",
    ),
    (
        "ip_election",
        "geometry_bonus",
        "eff = pass + bonus (max ~+7)",
        "—",
        "gap≤5 +2; hv_both +4",
    ),
    (
        "ip_election",
        "sort_key",
        "Higher eff, then shape_rank, then distance",
        "—",
        "dist weighted ×0.25",
    ),
    (
        "post_rule",
        "box_shape_monotone",
        "Zip AP/IP shape IDs in box",
        "—",
        "Off when ≥2 closet keys",
    ),
    (
        "post_rule",
        "shape_cross_swap",
        "Pairwise invert crossed holders",
        "—",
        "Only 2-AP box shortcut",
    ),
    (
        "post_rule",
        "horizontal_column",
        "Column partition + Y swap",
        "—",
        "Skipped if >6 APs, 1 partition",
    ),
    (
        "heatmap",
        "density_grid",
        "5×5 cells inside enclosure",
        "—",
        "build_density_grid in enclosure_screen",
    ),
    (
        "heatmap",
        "kmeans_2d",
        "Cluster AP+IP points in box",
        "—",
        "Audit only; not sole IP assigner",
    ),
]


def _yn(ok: bool) -> str:
    return "Y" if ok else "N"


def _shape_band(gap: int) -> str:
    if gap <= VISIO_SHAPE_GAP_STRONG:
        return f"strong≤{VISIO_SHAPE_GAP_STRONG}"
    if gap <= 10:
        return "loose≤10"
    if gap <= 20:
        return "far≤20"
    return "very_far"


def _signed_delta(ap_sid: int, hold_sid: int) -> int | str:
    if not ap_sid or not hold_sid:
        return ""
    return hold_sid - ap_sid


def _grid_counts_str(grid: list[list[int]]) -> str:
    parts = []
    for iy, row in enumerate(grid):
        parts.append(f"r{iy}:" + ",".join(str(c) for c in row))
    return " | ".join(parts)


def _box_area(box: dict) -> float:
    return float(box.get("w") or 0) * float(box.get("h") or 0)


def _smallest_enclosure_box(ap: dict, boxes: list[dict], point_in_box) -> dict | None:
    hits = [
        box
        for box in boxes
        if ap.get("x") is not None and point_in_box(float(ap["x"]), float(ap["y"]), box)
    ]
    if not hits:
        return None
    return min(hits, key=_box_area)


def _candidate_summary(
    ap: dict,
    cands: list[tuple[str, dict, int, int, str]],
) -> tuple[str, str, str]:
    out: list[str] = []
    try:
        ap_sid = int(str(ap.get("shape_id") or "0"))
    except (TypeError, ValueError):
        ap_sid = 0
    for ip, holder, n_pass, margin, _detail in cands[:3]:
        try:
            gap = abs(int(str(holder.get("shape_id") or "0")) - ap_sid)
        except (TypeError, ValueError):
            gap = "?"
        out.append(
            f"{ip}@sid{holder.get('shape_id')} pass={n_pass} m={margin} gap={gap}"
        )
    while len(out) < 3:
        out.append("")
    return out[0], out[1], out[2]


def build_ip_pairing_audit(
    rows: list[dict],
    enc_shapes: list[dict] | None,
    *,
    page_enclosures: dict[tuple[str, str], list[dict]] | None = None,
) -> tuple[list[dict], dict[tuple[str, str, str, str], dict]]:
    """Return (audit rows, lookup by source, page, ap_name, shape_id)."""
    import visio_extract_core as vec

    aps = [r for r in rows or [] if r.get("kind") == "ap" and r.get("x") is not None]
    if not aps:
        return [], {}

    shapes = enc_shapes or []
    page_enclosures = page_enclosures or {}
    helpers = vec._tripod_vote_helpers()
    by_shape = {str(r.get("shape_id") or ""): r for r in rows if r.get("shape_id")}

    audit_rows: list[dict] = []
    lookup: dict[tuple[str, str, str, str], dict] = {}

    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in aps:
        key = (str(ap.get("source_file") or ""), str(ap.get("page") or ""))
        by_page.setdefault(key, []).append(ap)

    for (src, page), page_aps in by_page.items():
        holders_page: list[tuple[str, dict]] = []
        for row in rows:
            if row.get("kind") == "ap" or row.get("x") is None:
                continue
            if str(row.get("page") or "") != page:
                continue
            if src and str(row.get("source_file") or "") != src:
                continue
            ip = vec._lone_box_ipv4(str(row.get("text") or "")) or vec._repair_glued_ipv4(
                str(row.get("text") or "")
            )
            if ip:
                holders_page.append((ip, row))

        segment_prefixes, client = vec._page_ip_client_context(rows, page, src)
        multi_holder = len(page_aps) >= 2 and len(holders_page) >= 2

        boxes = list(page_enclosures.get((src, page), []))
        if not boxes and shapes:
            boxes = vec._all_enclosure_boxes(shapes)
            boxes = [
                box
                for box in boxes
                if any(
                    vec._point_in_box(float(ap["x"]), float(ap["y"]), box) for ap in page_aps
                )
            ]

        box_cache: dict[int, dict] = {}
        for box_index, box in enumerate(boxes):
            inside = [
                ap
                for ap in page_aps
                if vec._point_in_box(float(ap["x"]), float(ap["y"]), box)
            ]
            if not inside:
                continue
            hold_in_box = vec._holders_in_drawn_client_subnet(
                rows, page, src, vec._box_ip_holders(box, rows)
            )
            width = float(box.get("w") or 0) or 4.0
            column_slack = round(max(0.55, min(1.15, width / 8.0)), 3)
            parts = vec._column_partitions(inside, hold_in_box)
            reconcile_skipped = len(parts) < 2 and len(inside) > 6
            inv_count = vec._box_shape_id_inversion_count(inside) if len(inside) >= 2 else 0
            points = []
            for ap in inside:
                ax, ay = helpers["ap_xy"](ap)
                points.append((ax, ay))
            for _ip, h in hold_in_box:
                points.append((float(h["x"]), float(h["y"])))
            k = min(4, max(2, len(points) // 3)) if len(points) >= 3 else 1
            k_labels = kmeans_2d(points, k) if len(points) >= 2 else [0] * len(points)
            grid = build_density_grid(box, points, nx=5, ny=5)
            part_map: dict[int, tuple[int, int]] = {}
            for pi, (part_aps, _part_h) in enumerate(parts):
                for ap in part_aps:
                    part_map[id(ap)] = (pi, len(part_aps))
            ap_index = {id(ap): idx for idx, ap in enumerate(inside)}
            box_cache[id(box)] = {
                "box_index": box_index,
                "inside": inside,
                "hold_in_box": hold_in_box,
                "column_slack": column_slack,
                "reconcile_skipped": reconcile_skipped,
                "inv_count": inv_count,
                "k": k,
                "k_labels": k_labels,
                "grid": grid,
                "part_map": part_map,
                "ap_index": ap_index,
            }

        page_ctx = build_ip_election_context(
            rows=rows,
            shapes=shapes,
            box=vec._page_vote_box(page_aps[0], rows) if page_aps else {},
            inside=page_aps,
            page=page,
            source_file=src,
            segment_prefixes=set(segment_prefixes),
            client_prefixes=client,
            multi_holder=multi_holder,
            helpers=helpers,
            ctn_fill_all=True,
            review_relax=True,
        )
        cands_cache: dict[int, tuple] = {}

        for ap in page_aps:
            lkey_probe = (
                src,
                page,
                str(ap.get("ap_name") or "").strip(),
                str(ap.get("shape_id") or ""),
            )
            if lkey_probe in lookup:
                continue
            box = _smallest_enclosure_box(ap, boxes, vec._point_in_box)
            if not box or id(box) not in box_cache:
                continue
            meta = box_cache[id(box)]
            box_index = meta["box_index"]
            inside = meta["inside"]
            hold_in_box = meta["hold_in_box"]
            column_slack = meta["column_slack"]
            reconcile_skipped = meta["reconcile_skipped"]
            inv_count = meta["inv_count"]
            k = meta["k"]
            k_labels = meta["k_labels"]
            grid = meta["grid"]
            part_map = meta["part_map"]
            pi, psize = part_map.get(id(ap), (0, len(inside)))
            ap_sid = vec._visio_shape_id_int(ap.get("shape_id"))
            holder = by_shape.get(str(ap.get("visio_ip_shape_id") or ""))
            ax, ay = helpers["ap_xy"](ap)
            hx = hy = ""
            dx = dy = ""
            if holder and holder.get("x") is not None:
                hx, hy = float(holder["x"]), float(holder["y"])
                dx = round(abs(hx - ax), 4)
                dy = round(hy - ay, 4)

            ctx = page_ctx

            n_pass, passed, failed = (0, [], [])
            col_ok = stack_ok = hv_both = False
            bonus = shape_rank = 0
            if holder and ap.get("visio_ip"):
                n_pass, passed, failed = vote_ip_holder(
                    ap, str(ap.get("visio_ip") or ""), holder, ctx
                )
                bonus, shape_rank, hv_both = geometry_election_weight(ap, holder, ctx)
                col_ok = "column_under_ap" in passed
                stack_ok = "x_stack_under_ap" in passed

            hold_sid = vec._visio_shape_id_int(
                (holder or {}).get("shape_id") if holder else ap.get("visio_ip_shape_id")
            )
            signed = _signed_delta(ap_sid, hold_sid)
            abs_gap = abs(int(signed)) if signed != "" else ""

            ranked_gaps: list[tuple[int, int, str, dict]] = []
            for ip, h in holders_page:
                try:
                    hs = int(str(h.get("shape_id") or "0"))
                except (TypeError, ValueError):
                    continue
                ranked_gaps.append((abs(hs - ap_sid), hs - ap_sid, ip, h))
            ranked_gaps.sort(key=lambda t: (t[0], t[1]))
            near = ranked_gaps[0] if ranked_gaps else None
            run = ranked_gaps[1] if len(ranked_gaps) > 1 else None

            if id(ap) not in cands_cache:
                cands_cache[id(ap)] = _candidate_summary(
                    ap, elect_ip_candidates(ap, holders_page, ctx, max_rank=4)
                )
            c1, c2, c3 = cands_cache[id(ap)]

            ap_ix, ap_iy = _cell_index(box, ax, ay, nx=5, ny=5)
            ip_ix, ip_iy = ("", "")
            if holder and holder.get("x") is not None:
                ip_ix, ip_iy = _cell_index(box, float(holder["x"]), float(holder["y"]), nx=5, ny=5)
            same_cell = (
                _yn(ap_ix == ip_ix and ap_iy == ip_iy)
                if ip_ix != "" and ip_iy != ""
                else ""
            )

            pt_idx = meta["ap_index"].get(id(ap))
            km_cluster = k_labels[pt_idx] if pt_idx is not None and pt_idx < len(k_labels) else ""

            pm = str(ap.get("pair_method") or "")
            port_v_pass, port_v_detail = vote_port_pair(ap, shapes=shapes)

            row_out = {
                "source_file": src,
                "page": page,
                "ap_name": ap.get("ap_name") or "",
                "ap_shape_id": ap.get("shape_id") or "",
                "visio_ip": ap.get("visio_ip") or "",
                "visio_ip_shape_id": ap.get("visio_ip_shape_id") or "",
                "visio_ip_from": ap.get("visio_ip_from") or "",
                "ip_pair_tier": ap.get("ip_pair_tier") or "",
                "visio_ip_flags": ap.get("visio_ip_flags") or "",
                "ip_vote_detail": ap.get("ip_vote_detail") or "",
                "port_pair_method": pm,
                "port_nearest_location": _yn(pm == "nearest_location"),
                "ap_x": round(ax, 4),
                "ap_y": round(ay, 4),
                "holder_x": hx,
                "holder_y": hy,
                "geom_dx": dx,
                "geom_dy": dy,
                "vote_column_under_ap": _yn(col_ok),
                "vote_x_stack_under_ap": _yn(stack_ok),
                "vote_hv_both": _yn(hv_both),
                "shape_id_signed_delta": signed,
                "shape_id_abs_gap": abs_gap,
                "shape_id_band": _shape_band(abs_gap) if abs_gap != "" else "",
                "nearest_ip_shape_id": near[3].get("shape_id") if near else "",
                "nearest_ip": near[2] if near else "",
                "nearest_signed_delta": near[1] if near else "",
                "nearest_abs_gap": near[0] if near else "",
                "runner_ip_shape_id": run[3].get("shape_id") if run else "",
                "runner_ip": run[2] if run else "",
                "runner_signed_delta": run[1] if run else "",
                "ip_vote_pass": n_pass,
                "ip_vote_passed": ";".join(passed),
                "ip_vote_failed": ";".join(failed),
                "geom_election_bonus": bonus,
                "geom_shape_rank": shape_rank,
                "election_effective": n_pass + bonus,
                "ip_voters_failed_count": len(failed),
                "enclosure_box_index": box_index + 1,
                "enclosure_ap_count": len(inside),
                "enclosure_ip_count": len(hold_in_box),
                "closet_band": vec._closet_band_key(ap),
                "column_partition": pi + 1,
                "column_partition_size": psize,
                "column_slack": column_slack,
                "box_shape_id_inversions": inv_count,
                "horizontal_column_reconcile_skipped": _yn(reconcile_skipped),
                "heatmap_grid": "5x5",
                "heatmap_ap_cell": f"{ap_ix},{ap_iy}",
                "heatmap_ip_cell": f"{ip_ix},{ip_iy}" if ip_ix != "" else "",
                "heatmap_same_cell": same_cell,
                "heatmap_cell_counts": _grid_counts_str(grid),
                "kmeans_cluster": km_cluster,
                "kmeans_k": k if len(inside) >= 2 else "",
                "candidate_rank1": c1,
                "candidate_rank2": c2,
                "candidate_rank3": c3,
                "port_vote_pass": port_v_pass,
                "port_vote_detail": port_v_detail,
            }
            audit_rows.append(row_out)
            lookup[lkey_probe] = row_out

        for ap in page_aps:
            lkey = (
                src,
                page,
                str(ap.get("ap_name") or "").strip(),
                str(ap.get("shape_id") or ""),
            )
            if lkey in lookup:
                continue
            ctx = build_ip_election_context(
                rows=rows,
                shapes=shapes,
                box=vec._page_vote_box(ap, rows),
                inside=page_aps,
                page=page,
                source_file=src,
                segment_prefixes=set(segment_prefixes),
                client_prefixes=client,
                multi_holder=multi_holder,
                helpers=helpers,
                ctn_fill_all=True,
                review_relax=True,
            )
            holder = by_shape.get(str(ap.get("visio_ip_shape_id") or ""))
            cands = elect_ip_candidates(ap, holders_page, ctx, max_rank=3)
            c1, c2, c3 = _candidate_summary(ap, cands)
            port_v_pass, port_v_detail = vote_port_pair(ap, shapes=shapes)
            ax, ay = helpers["ap_xy"](ap)
            page_box = vec._page_vote_box(ap, rows)
            page_points = [
                (helpers["ap_xy"](p)[0], helpers["ap_xy"](p)[1]) for p in page_aps
            ]
            page_grid = build_density_grid(page_box, page_points, nx=5, ny=5)
            ap_ix, ap_iy = _cell_index(page_box, ax, ay, nx=5, ny=5)
            ip_ix, ip_iy, same_cell = "", "", ""
            if holder and holder.get("x") is not None:
                ip_ix, ip_iy = _cell_index(
                    page_box, float(holder["x"]), float(holder["y"]), nx=5, ny=5
                )
                same_cell = _yn(ap_ix == ip_ix and ap_iy == ip_iy)
            row_out = {
                "source_file": src,
                "page": page,
                "ap_name": ap.get("ap_name") or "",
                "ap_shape_id": ap.get("shape_id") or "",
                "visio_ip": ap.get("visio_ip") or "",
                "visio_ip_shape_id": ap.get("visio_ip_shape_id") or "",
                "visio_ip_from": ap.get("visio_ip_from") or "",
                "ip_pair_tier": ap.get("ip_pair_tier") or "",
                "visio_ip_flags": ap.get("visio_ip_flags") or "",
                "ip_vote_detail": ap.get("ip_vote_detail") or "",
                "port_pair_method": str(ap.get("pair_method") or ""),
                "port_nearest_location": _yn(str(ap.get("pair_method") or "") == "nearest_location"),
                "ap_x": round(ax, 4),
                "ap_y": round(ay, 4),
                "enclosure_box_index": "",
                "horizontal_column_reconcile_skipped": "",
                "heatmap_grid": "5x5_page_bounding",
                "heatmap_ap_cell": f"{ap_ix},{ap_iy}",
                "heatmap_ip_cell": f"{ip_ix},{ip_iy}" if ip_ix != "" else "",
                "heatmap_same_cell": same_cell,
                "heatmap_cell_counts": _grid_counts_str(page_grid),
                "candidate_rank1": c1,
                "candidate_rank2": c2,
                "candidate_rank3": c3,
                "port_vote_pass": port_v_pass,
                "port_vote_detail": port_v_detail,
            }
            if holder:
                n_pass, passed, failed = vote_ip_holder(
                    ap, str(ap.get("visio_ip") or ""), holder, ctx
                )
                row_out.update(
                    {
                        "ip_vote_pass": n_pass,
                        "ip_vote_passed": ";".join(passed),
                        "ip_vote_failed": ";".join(failed),
                    }
                )
            audit_rows.append(row_out)
            lookup[lkey] = row_out

    return audit_rows, lookup


def audit_link_fields(ap_audit: dict | None) -> dict[str, Any]:
    """Compact columns copied onto Links sheet."""
    if not ap_audit:
        return {}
    return {
        "audit_shape_signed_delta": ap_audit.get("shape_id_signed_delta", ""),
        "audit_nearest_ip_gap": ap_audit.get("nearest_abs_gap", ""),
        "audit_nearest_signed_delta": ap_audit.get("nearest_signed_delta", ""),
        "audit_column_under_ap": ap_audit.get("vote_column_under_ap", ""),
        "audit_hv_both": ap_audit.get("vote_hv_both", ""),
        "audit_heatmap_cell": ap_audit.get("heatmap_ap_cell", ""),
        "audit_heatmap_same_cell": ap_audit.get("heatmap_same_cell", ""),
        "audit_election_effective": ap_audit.get("election_effective", ""),
        "audit_column_partition": ap_audit.get("column_partition", ""),
        "audit_box_inversions": ap_audit.get("box_shape_id_inversions", ""),
        "audit_h_reconcile_skip": ap_audit.get("horizontal_column_reconcile_skipped", ""),
        "audit_ip_vote_failed": ap_audit.get("ip_vote_failed", ""),
        "audit_candidate_rank1": ap_audit.get("candidate_rank1", ""),
    }


def voter_weight_reference() -> list[tuple[str, str, str]]:
    """Flat list for a small voter weight sheet."""
    rows = []
    for name in IP_VOTER_NAMES:
        rows.append(("IP", name, "9.09", "boolean +1 each; need 6/11 minimum"))
    for name in PORT_VOTER_NAMES:
        rows.append(("Port", name, "9.09", "audit after port pairing"))
    return rows