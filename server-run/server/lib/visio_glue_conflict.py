# -*- coding: utf-8 -*-
"""Visio multi-signal glue audit — port, IP, AP#, and room/location description.

Policy:
  • Compare **name lock 5/5** (site/floor/closet/AP#/desc) runs **before** glue; those
    shapes are not glue-blocked (IP/port on the label may still be wrong).
  • Count **distinct catalog AP names** supported by each field (not signal count).
  • **≥3 distinct APs** → block hard/soft pairing (`visio_glue_conflict=yes`).
  • **2 distinct APs** → annotate `visio_glue_two_way=yes`; pairing allowed unless IP/port
    nominees point at a different catalog row (compare_core pair consent).
  • **0–1** → no glue annotation.

Description compares room text after AP# (e.g. Fiber_room-2) within the same
site/floor/closet path; AP# on the Visio label and AP# on the catalog row need
not match for the description signal. Path tokens treat ``/`` and ``_`` alike
where closet/site matching already does.

Only **exact** or **prefix** description matches count (no fuzzy "similar").
IP and port must be present and trusted on the Visio side to fire those signals.
"""

from __future__ import annotations

import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
_LIB = Path(__file__).resolve().parent
for p in (_SCRIPTS, _LIB):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))

from common import (  # noqa: E402
    normalize_ip,
    normalize_switch,
    trusted_ap_ip_live,
)

try:
    from compare_core import (  # noqa: E402
        PAIR_MIN,
        ap_similarity,
        clean,
        closet_family_match,
        desc_related,
        floor_compatible,
        parse_parts,
        site_family_match,
        _port_status,
    )
    from compare_core import normalize_name as _normalize_ap_name  # noqa: E402
except ImportError:
    PAIR_MIN = 0.90  # type: ignore
    ap_similarity = None  # type: ignore
    clean = lambda v: ("" if v is None else str(v).strip())  # type: ignore
    parse_parts = desc_related = site_family_match = floor_compatible = None  # type: ignore
    closet_family_match = None  # type: ignore
    _port_status = None  # type: ignore
    _normalize_ap_name = lambda n: clean(n).casefold()  # type: ignore

MIN_BLOCK_CATALOG_APS = 3
TWO_WAY_CATALOG_APS = 2

_SIGNAL_ORDER = (
    "switch_port",
    "ip",
    "ap_index",
    "description",
)

_SIGNAL_LABEL = {
    "switch_port": "Interface port on shape (switch+port)",
    "ip": "IP on shape",
    "ap_index": "AP index (AP#)",
    "description": "AP description (room/location text after AP#)",
}

_GLUE_FIELD_KEYS = (
    "visio_glue_conflict",
    "visio_glue_two_way",
    "visio_glue_detail",
    "visio_glue_what_to_do",
    "visio_glue_lines",
    "visio_glue_short",
    "visio_glue_nominees",
    "visio_glue_signal_count",
    "visio_glue_catalog_count",
    "visio_glue_preferred_catalog",
    "visio_glue_anchor",
)


def _path_token(text: str) -> str:
    """Loosen ``/`` vs ``_`` for glue path comparisons."""
    t = clean(text)
    if not t:
        return ""
    t = t.replace("\\", "/").replace("_", "/")
    t = re.sub(r"/+", "/", t)
    return t.casefold()


def _site_root(name: str) -> str:
    text = clean(name)
    if not text or "/" not in text:
        return _path_token(text)
    return _path_token(text.split("/", 1)[0])


def _same_site_prefix(vis_name: str, cat_name: str) -> bool:
    """Glue signals only within the same site path prefix (e.g. TSE-ADM ≠ TSE-400)."""
    if parse_parts:
        vp, cp = parse_parts(vis_name), parse_parts(cat_name)
        vs = _path_token(vp.get("site") or "")
        cs = _path_token(cp.get("site") or "")
        if vs and cs:
            return vs == cs
    return _site_root(vis_name) == _site_root(cat_name)


def _switches_agree(left: str, right: str) -> bool:
    a = normalize_switch(left)
    b = normalize_switch(right)
    if not a or not b:
        return False
    if a == b:
        return True
    if _path_token(left) == _path_token(right):
        return True
    short, long = (a, b) if len(a) <= len(b) else (b, a)
    return len(short) >= 10 and long.startswith(short)


def _catalog_item_name(item: dict) -> str:
    return clean(item.get("dnac_ap_name") or item.get("ap_name") or "")


def _catalog_trusted_ip(item: dict) -> tuple[str, str]:
    tip, src = trusted_ap_ip_live(
        item.get("ap_vendor") or "",
        item.get("switch_vendor") or "",
        item.get("DNAC_ip") or item.get("dnac_ip") or "",
        item.get("NCE_ip") or item.get("nce_ip") or "",
        item.get("LLDP_ip") or item.get("lldp_ip") or "",
        item.get("DNAC_reachability") or "",
        item.get("NCE_reachability") or "",
        item.get("LLDP_reachability") or "",
    )
    return clean(tip), clean(src)


def normalize_catalog_row(row: dict) -> dict:
    name = _catalog_item_name(row)
    out = dict(row)
    out["dnac_ap_name"] = name
    for key in ("DNAC_ip", "NCE_ip", "LLDP_ip"):
        if key not in out:
            low = key.replace("DNAC", "dnac").replace("NCE", "nce").replace("LLDP", "lldp")
            out[key] = clean(row.get(low) or "")
    if "src_uplinks" not in out or not isinstance(out.get("src_uplinks"), dict):
        sw = clean(row.get("dnac_switch") or row.get("access_switch") or "")
        pt = clean(row.get("dnac_port") or row.get("access_port") or "")
        out["src_uplinks"] = {"DNAC": (sw, pt)} if sw or pt else {}
    return out


def _ap_nums_equal(left: str, right: str) -> bool:
    try:
        from compare_core import B  # noqa: WPS433

        return bool(B._ap_num_equal(left, right))
    except Exception:
        return clean(left).upper() == clean(right).upper()


def _closet_rack_exact(vis_parts: dict, cat_parts: dict) -> bool:
    """Exact closet/rack (C1-R1 ≠ C1-R2); ``/`` and ``_`` equivalent."""
    v = clean(vis_parts.get("closet") or vis_parts.get("closet_rack") or "")
    c = clean(cat_parts.get("closet") or cat_parts.get("closet_rack") or "")
    if not v or not c:
        return False
    if _path_token(v) == _path_token(c):
        return True
    try:
        from compare_core import B  # noqa: WPS433

        return B._norm_token(v) == B._norm_token(c)
    except Exception:
        return clean(v).casefold() == clean(c).casefold()


def _ap_index_placement_ok(vis_parts: dict, cat_name: str) -> bool:
    """Site + floor + exact closet for AP# glue (no closet-family collapse)."""
    if not parse_parts:
        return True
    c_parts = parse_parts(cat_name)
    if site_family_match:
        site_ok, _ = site_family_match(vis_parts.get("site") or "", c_parts.get("site") or "")
        if not site_ok:
            return False
    if floor_compatible and not floor_compatible(
        vis_parts.get("floor") or "", c_parts.get("floor") or ""
    ):
        return False
    return _closet_rack_exact(vis_parts, c_parts)


def _location_gates(vis_parts: dict, cat_name: str, *, require_closet: bool = False) -> bool:
    if not parse_parts or not site_family_match or not floor_compatible:
        return True
    c_parts = parse_parts(cat_name)
    site_ok, _ = site_family_match(vis_parts.get("site") or "", c_parts.get("site") or "")
    if not site_ok:
        return False
    if not floor_compatible(vis_parts.get("floor") or "", c_parts.get("floor") or ""):
        return False
    if not require_closet or not closet_family_match:
        return True
    v_closet = clean(vis_parts.get("closet") or vis_parts.get("closet_rack") or "")
    c_closet = clean(c_parts.get("closet") or c_parts.get("closet_rack") or "")
    if not v_closet or not c_closet:
        return False
    if _path_token(v_closet) == _path_token(c_closet):
        return True
    ok, how = closet_family_match(v_closet, c_closet)
    return ok and how in {"exact", "family"}


def _uplink_pairs(item: dict) -> list[tuple[str, str, str]]:
    out: list[tuple[str, str, str]] = []
    uplinks = item.get("src_uplinks") or {}
    if isinstance(uplinks, dict):
        for src, pair in uplinks.items():
            if not isinstance(pair, (list, tuple)) or len(pair) < 2:
                continue
            sw, pt = clean(pair[0]), clean(pair[1])
            if sw or pt:
                out.append((str(src).upper(), sw, pt))
    sw = clean(item.get("dnac_switch") or "")
    pt = clean(item.get("dnac_port") or "")
    if (sw or pt) and not any(sw == u[1] and pt == u[2] for u in out):
        out.append(("trusted", sw, pt))
    return out


def _nominee_switch_port(vis: dict, item: dict) -> tuple[bool, str]:
    vis_sw = clean(vis.get("visio_switch") or "")
    vis_pt = clean(vis.get("visio_port") or vis.get("port") or "")
    if not vis_pt:
        return False, ""
    vis_name = clean(vis.get("visio_ap_name") or "")
    cat_name = _catalog_item_name(item)
    if not _same_site_prefix(vis_name, cat_name):
        return False, ""
    for src, sw, pt in _uplink_pairs(item):
        if not pt:
            continue
        if _port_status and _port_status(vis_pt, pt) != "exact":
            continue
        if vis_sw and sw and not _switches_agree(vis_sw, sw):
            continue
        return True, src or "LLDP/NCE"
    return False, ""


def _nominee_ip(vis: dict, item: dict) -> bool:
    vis_name = clean(vis.get("visio_ap_name") or "")
    cat_name = _catalog_item_name(item)
    if not _same_site_prefix(vis_name, cat_name):
        return False
    vis_ip = clean(vis.get("visio_ip") or "")
    ip_read = clean(vis.get("visio_ip_read") or "exact")
    if not vis_ip:
        return False
    if ip_read and ip_read.casefold() not in {"exact", "yes"}:
        return False
    tip, _ = _catalog_trusted_ip(item)
    if not tip:
        return False
    return normalize_ip(vis_ip) == normalize_ip(tip) and bool(normalize_ip(vis_ip))


def _nominee_ap_index(vis: dict, item: dict) -> tuple[bool, str]:
    if not parse_parts:
        return False, ""
    vis_name = clean(vis.get("visio_ap_name") or "")
    cat_name = _catalog_item_name(item)
    if not _same_site_prefix(vis_name, cat_name):
        return False, ""
    vp, cp = parse_parts(vis_name), parse_parts(cat_name)
    if not vp.get("ap_num") or not cp.get("ap_num"):
        return False, ""
    if not _ap_nums_equal(vp["ap_num"], cp["ap_num"]):
        return False, ""
    if not _ap_index_placement_ok(vp, cat_name):
        return False, ""
    return True, f"AP{vp['ap_num']}"


def _nominee_description(vis: dict, item: dict) -> tuple[bool, str]:
    """Room/location text on the Visio hostname vs catalog (same closet path).

    AP# on the catalog row may differ (e.g. AP6-Fiber_room-2 vs AP5-Fiber_room-2).
    """
    if not desc_related:
        return False, ""
    vis_name = clean(vis.get("visio_ap_name") or "")
    cat_name = _catalog_item_name(item)
    if not _same_site_prefix(vis_name, cat_name):
        return False, ""
    vp, cp = parse_parts(vis_name), parse_parts(cat_name)
    vd, cd = clean(vp.get("desc") or ""), clean(cp.get("desc") or "")
    if not vd or not cd:
        return False, ""
    if not _location_gates(vp, cat_name, require_closet=True):
        return False, ""
    same_ap = _ap_nums_equal(vp.get("ap_num") or "", cp.get("ap_num") or "")
    ok, how = desc_related(vd, cd)
    if not ok:
        return False, ""
    if same_ap:
        if how not in {"exact", "prefix"}:
            return False, ""
        return True, how
    # Cross-AP#: only exact room text (e.g. AP6 label + Fiber_room-2 → AP5-Fiber_room-2).
    if how != "exact":
        return False, ""
    return True, how


def build_catalog_site_buckets(catalog_items: list[dict]) -> dict[str, list[dict]]:
    """Index catalog rows by site path prefix for scoped glue scans."""
    buckets: dict[str, list[dict]] = defaultdict(list)
    for item in catalog_items:
        name = _catalog_item_name(item)
        if not name:
            continue
        buckets[_site_root(name)].append(item)
    return buckets


def catalog_subset_for_visio(
    vis: dict,
    buckets: dict[str, list[dict]],
    *,
    fallback: list[dict],
) -> list[dict]:
    vis_name = clean(vis.get("visio_ap_name") or "")
    root = _site_root(vis_name)
    if root and buckets.get(root):
        return buckets[root]
    return fallback


def copy_glue_fields(dst: dict, src: dict) -> None:
    for key in _GLUE_FIELD_KEYS:
        val = src.get(key)
        if val not in (None, "", [], {}):
            dst[key] = val


def merge_glue_onto_report(report_aps: list[dict], compare_aps: list[dict]) -> None:
    """Reuse glue from compare pass onto report rows (same visio_key)."""
    by_key = {clean(a.get("visio_key")): a for a in compare_aps if clean(a.get("visio_key"))}
    for ap in report_aps:
        hit = by_key.get(clean(ap.get("visio_key")))
        if hit:
            copy_glue_fields(ap, hit)


def _pick_best(vis: dict, catalog_items: list[dict], detector) -> dict | None:
    best: dict | None = None
    best_rank: tuple = ()
    for item in catalog_items:
        name = _catalog_item_name(item)
        if not name:
            continue
        hit = detector(vis, item)
        if not hit or not hit.get("hit"):
            continue
        rank = hit.get("rank") or (0,)
        if best is None or rank > best_rank:
            best_rank = rank
            best = {
                "catalog_ap_name": name,
                "catalog_key": _normalize_ap_name(name),
                "signal": hit["signal"],
                "strength": hit.get("strength") or "",
                "detail": hit.get("detail") or "",
            }
    return best


def _collect_signals(vis: dict, catalog_items: list[dict]) -> dict[str, dict]:
    def det_port(v, it):
        ok, src = _nominee_switch_port(v, it)
        if not ok:
            return {"hit": False}
        return {
            "hit": True,
            "signal": "switch_port",
            "rank": (4,),
            "strength": "exact",
            "detail": src,
        }

    def det_ip(v, it):
        if not _nominee_ip(v, it):
            return {"hit": False}
        return {"hit": True, "signal": "ip", "rank": (3,), "strength": "exact", "detail": ""}

    def det_index(v, it):
        ok, apn = _nominee_ap_index(v, it)
        if not ok:
            return {"hit": False}
        return {"hit": True, "signal": "ap_index", "rank": (2,), "strength": apn, "detail": ""}

    def det_desc(v, it):
        ok, how = _nominee_description(v, it)
        if not ok:
            return {"hit": False}
        return {
            "hit": True,
            "signal": "description",
            "rank": (2 if how == "exact" else 1,),
            "strength": how,
            "detail": "",
        }

    by_signal: dict[str, dict] = {}
    for sig, fn in (
        ("switch_port", det_port),
        ("ip", det_ip),
        ("ap_index", det_index),
        ("description", det_desc),
    ):
        pick = _pick_best(vis, catalog_items, fn)
        if pick:
            by_signal[sig] = pick
    return by_signal


def _catalogs_by_signal(by_signal: dict[str, dict]) -> dict[str, list[str]]:
    by_cat: dict[str, list[str]] = defaultdict(list)
    for sig, pick in by_signal.items():
        key = pick.get("catalog_key") or _normalize_ap_name(pick.get("catalog_ap_name") or "")
        if key:
            by_cat[key].append(sig)
    return by_cat


def _preferred_catalog(by_signal: dict[str, dict]) -> str:
  # port > IP > AP# > description when two catalog rows disagree
    for sig in _SIGNAL_ORDER:
        pick = by_signal.get(sig)
        if pick:
            return clean(pick.get("catalog_ap_name"))
    return ""


def _primary_catalog(by_signal: dict[str, dict], vis: dict, catalog_items: list[dict]) -> str:
    """Catalog row with the most agreeing strong signals (for anchor line only)."""
    vis_name = clean(vis.get("visio_ap_name") or "")
    if not vis_name:
        return ""
    best_name = ""
    best_score = -1
    for item in catalog_items:
        cat = _catalog_item_name(item)
        if not cat or not _same_site_prefix(vis_name, cat):
            continue
        score = 0
        if _nominee_switch_port(vis, item)[0]:
            score += 4
        if _nominee_ip(vis, item):
            score += 3
        if _nominee_ap_index(vis, item)[0]:
            score += 2
        if _nominee_description(vis, item)[0]:
            score += 1
        sim = float(ap_similarity(vis_name, cat)) if ap_similarity else 0.0
        if sim >= 0.999:
            score += 1
        if score > best_score:
            best_score = score
            best_name = cat
    return best_name if best_score >= 4 else ""


def _format_detail_lines(
    by_signal: dict[str, dict],
    vis: dict,
    *,
  anchor: str = "",
) -> list[str]:
    vis_ip = clean(vis.get("visio_ip") or "")
    vis_sw = clean(vis.get("visio_switch") or "")
    vis_pt = clean(vis.get("visio_port") or "")
    lines: list[str] = []
    if anchor:
        lines.append(f"• Strongest single-row match: {anchor}")
    for sig in _SIGNAL_ORDER:
        pick = by_signal.get(sig)
        if not pick:
            continue
        label = _SIGNAL_LABEL[sig]
        cat = pick["catalog_ap_name"]
        extra = ""
        if sig == "ip" and vis_ip:
            extra = f" ({vis_ip})"
        elif sig == "switch_port":
            extra = f" ({vis_sw} {vis_pt})".strip()
        elif sig == "ap_index" and pick.get("strength"):
            extra = f" ({pick['strength']})"
        elif sig == "description" and pick.get("strength"):
            extra = f" ({pick['strength']} match)"
        detail = ""
        if sig == "switch_port" and pick.get("detail"):
            detail = f" [{pick['detail']} uplink]"
        lines.append(f"• {label}{extra} → catalog {cat}{detail}")
    return lines


def audit_visio_glue(vis: dict, catalog_items: list[dict]) -> dict | None:
    """Return glue metadata when 2 or 3+ distinct catalog APs are supported."""
    catalog_items = [normalize_catalog_row(c) for c in catalog_items if _catalog_item_name(c)]
    if not catalog_items:
        return None

    vis_name = clean(vis.get("visio_ap_name") or "")
    if vis_name:
        try:
            from compare_core import ap_name_five_of_five
        except ImportError:
            ap_name_five_of_five = None  # type: ignore
        if ap_name_five_of_five:
            owners = [
                c
                for c in catalog_items
                if ap_name_five_of_five(vis_name, _catalog_item_name(c))
            ]
            if len(owners) == 1:
                return None

    by_signal = _collect_signals(vis, catalog_items)
    if not by_signal:
        return None

    by_cat = _catalogs_by_signal(by_signal)
    distinct = len(by_cat)
    if distinct < TWO_WAY_CATALOG_APS:
        return None
    # Two-way hints need a trusted IP or port signal (not only AP# vs room text).
    if distinct == TWO_WAY_CATALOG_APS and not any(
        s in by_signal for s in ("switch_port", "ip")
    ):
        return None

    vis_name = clean(vis.get("visio_ap_name") or "")
    anchor = _primary_catalog(by_signal, vis, catalog_items)
    lines = _format_detail_lines(by_signal, vis, anchor=anchor if distinct >= MIN_BLOCK_CATALOG_APS else "")
    preferred = _preferred_catalog(by_signal)

    if distinct >= MIN_BLOCK_CATALOG_APS:
        what_to_do = (
            f"Visio shape splits across {distinct} catalog APs — do not auto-pair.\n"
            f"Drawn label: {vis_name}\n"
            + "\n".join(lines)
            + "\n\nConfirm on the drawing which switch port owns this box, pick that catalog row, "
            "then fix the other typed fields."
        )
        return {
            "visio_glue_conflict": "yes",
            "visio_glue_two_way": "",
            "visio_glue_signal_count": len(by_signal),
            "visio_glue_catalog_count": distinct,
            "visio_glue_anchor": anchor,
            "visio_glue_preferred_catalog": preferred,
            "visio_glue_lines": lines,
            "visio_glue_detail": "; ".join(lines),
            "visio_glue_nominees": by_signal,
            "visio_glue_what_to_do": what_to_do,
            "visio_glue_short": (
                f"Visio fields split {distinct} ways (≥{MIN_BLOCK_CATALOG_APS} catalog APs)"
            ),
        }

    what_to_do = (
        f"Visio fields point at {distinct} different catalog APs — likely one wrong label.\n"
        f"Drawn label: {vis_name}\n"
        + "\n".join(lines)
        + f"\n\nStrongest signal suggests catalog **{preferred}**. "
        "Fix the conflicting Visio field(s), then re-run."
    )
    return {
        "visio_glue_conflict": "",
        "visio_glue_two_way": "yes",
        "visio_glue_signal_count": len(by_signal),
        "visio_glue_catalog_count": distinct,
        "visio_glue_anchor": anchor,
        "visio_glue_preferred_catalog": preferred,
        "visio_glue_lines": lines,
        "visio_glue_detail": "; ".join(lines),
        "visio_glue_nominees": by_signal,
        "visio_glue_what_to_do": what_to_do,
        "visio_glue_short": f"Visio fields split {distinct} ways (2 catalog APs — fix one field)",
    }


def audit_visio_glue_conflict(vis: dict, catalog_items: list[dict]) -> dict | None:
    """Backward-compatible: 3+ way block only."""
    audit = audit_visio_glue(vis, catalog_items)
    if not audit or clean(audit.get("visio_glue_conflict")) != "yes":
        return None
    return audit


def _shape_needs_glue_audit(vis: dict, catalog_subset: list[dict]) -> bool:
    """Skip expensive signal scan when the shape cannot split across catalog rows."""
    if clean(vis.get("visio_ip")) or clean(vis.get("visio_port")):
        return True
    vis_name = clean(vis.get("visio_ap_name") or "")
    if not vis_name:
        return False
    vp = parse_parts(vis_name)
    if clean(vp.get("desc")):
        return True
    close_matches = 0
    for row in catalog_subset:
        cat = _catalog_item_name(row)
        if not cat:
            continue
        if ap_similarity(cat, vis_name) >= PAIR_MIN:
            close_matches += 1
            if close_matches > 1:
                return True
    return False


def annotate_visio_glue_conflicts(
    visio_aps: list[dict],
    catalog_items: list[dict],
    *,
    site_buckets: dict[str, list[dict]] | None = None,
    reserve_visio_keys: set[str] | None = None,
) -> tuple[int, set[str]]:
    blocked: set[str] = set()
    block_count = 0
    two_way_count = 0
    reserved = set(reserve_visio_keys or ())
    normalized = [normalize_catalog_row(c) for c in catalog_items if _catalog_item_name(c)]
    buckets = site_buckets or build_catalog_site_buckets(normalized)
    for vis in visio_aps:
        vkey = clean(vis.get("visio_key") or _normalize_ap_name(vis.get("visio_ap_name") or ""))
        if vkey and vkey in reserved:
            for k in _GLUE_FIELD_KEYS:
                vis.pop(k, None)
            continue
        if clean(vis.get("potential_high")) == "yes":
            continue
        subset = catalog_subset_for_visio(vis, buckets, fallback=normalized)
        if not _shape_needs_glue_audit(vis, subset):
            for k in _GLUE_FIELD_KEYS:
                vis.pop(k, None)
            continue
        audit = audit_visio_glue(vis, subset)
        if not audit:
            for k in _GLUE_FIELD_KEYS:
                vis.pop(k, None)
            continue
        vis.update(audit)
        if clean(audit.get("visio_glue_conflict")) == "yes":
            vkey = clean(vis.get("visio_key") or _normalize_ap_name(vis.get("visio_ap_name") or ""))
            if vkey:
                blocked.add(vkey)
            block_count += 1
        elif clean(audit.get("visio_glue_two_way")) == "yes":
            two_way_count += 1
    return block_count, blocked


def glue_fields_from_visio(vis: dict | None) -> dict[str, Any]:
    if not vis:
        return {}
    out: dict[str, Any] = {}
    for k in _GLUE_FIELD_KEYS:
        val = vis.get(k)
        if val not in (None, "", [], {}):
            out[k] = val
    return out


def blocked_visio_keys_from_alignment(align_rows: list[dict]) -> set[str]:
    """Reuse step-03 glue blocks when step 05_1 skips a full glue re-scan."""
    blocked: set[str] = set()
    for row in align_rows or []:
        bucket = clean(row.get("alignment_bucket") or "")
        if clean(row.get("visio_glue_conflict")) != "yes" and bucket != "VISIO_LABEL_CONFLICT":
            continue
        for name in (
            clean(row.get("visio_ap_name") or ""),
            clean(row.get("visio_ap_name_current") or ""),
        ):
            if not name:
                continue
            vkey = clean(row.get("visio_key") or _normalize_ap_name(name))
            if vkey:
                blocked.add(vkey)
    return blocked


def apply_alignment_glue_to_visio(visio_aps: list[dict], align_rows: list[dict]) -> int:
    """Copy glue metadata from 03 alignment onto live Visio rows (by name / key)."""
    by_key: dict[str, dict] = {}
    by_name: dict[str, dict] = {}
    for row in align_rows or []:
        if clean(row.get("visio_glue_conflict")) != "yes" and clean(
            row.get("visio_glue_two_way")
        ) != "yes":
            if clean(row.get("alignment_bucket")) != "VISIO_LABEL_CONFLICT":
                continue
        name = clean(row.get("visio_ap_name") or row.get("visio_ap_name_current") or "")
        if not name:
            continue
        by_name[name.casefold()] = row
        vk = clean(row.get("visio_key") or _normalize_ap_name(name))
        if vk:
            by_key[vk] = row
    n = 0
    for vis in visio_aps or []:
        src = None
        vk = clean(vis.get("visio_key") or "")
        if vk and vk in by_key:
            src = by_key[vk]
        if src is None:
            vn = clean(vis.get("visio_ap_name") or "")
            if vn:
                src = by_name.get(vn.casefold())
        if not src:
            continue
        audit = {
            k: src.get(k)
            for k in _GLUE_FIELD_KEYS
            if src.get(k) not in (None, "", [], {})
        }
        if not audit:
            continue
        for k in _GLUE_FIELD_KEYS:
            vis.pop(k, None)
        vis.update(audit)
        n += 1
    return n


def build_row_glue_fields(vis: dict | None) -> dict[str, Any]:
    if not vis:
        return {}
    if clean(vis.get("visio_glue_conflict")) != "yes" and clean(vis.get("visio_glue_two_way")) != "yes":
        return {}
    out = {
        "visio_glue_detail": clean(vis.get("visio_glue_detail")),
        "visio_glue_what_to_do": clean(vis.get("visio_glue_what_to_do")),
        "visio_glue_lines": list(vis.get("visio_glue_lines") or []),
    }
    if clean(vis.get("visio_glue_conflict")) == "yes":
        out["visio_glue_conflict"] = "yes"
    if clean(vis.get("visio_glue_two_way")) == "yes":
        out["visio_glue_two_way"] = "yes"
        out["visio_glue_preferred_catalog"] = clean(vis.get("visio_glue_preferred_catalog"))
    return out


def _self_check() -> int:
    vis_tse = {
        "visio_ap_name": "TSE-ADM/1F/C1-R1/AP2-Office_1",
        "visio_ip": "10.243.13.119",
        "visio_ip_read": "exact",
        "visio_switch": "TSE-ADM_1F_C1-R1_ST1-S5755-H48UM-2",
        "visio_port": "MU2/0/1",
    }
    items_tse = [
        {
            "dnac_ap_name": "TSE-ADM/1F/C1-R1/AP2-Office_1",
            "NCE_ip": "10.243.13.119",
            "NCE_reachability": "Normal",
            "src_uplinks": {"NCE": ("TSE-ADM_1F_C1-R1_ST1-S5755-H48UM-2", "MU2/0/1")},
        },
        {
            "dnac_ap_name": "TSE-400/1F/C1-R1/AP2-Office_2",
            "NCE_ip": "10.243.49.119",
            "NCE_reachability": "Normal",
        },
        {
            "dnac_ap_name": "TSE-400/1F/C1-R1/AP1-Office_1",
            "NCE_ip": "10.243.49.118",
            "NCE_reachability": "Normal",
        },
    ]
    assert audit_visio_glue_conflict(vis_tse, items_tse) is None, "single catalog TSE-ADM must not block"

    vis_cpa = {
        "visio_ap_name": "CPA-ADM/1F/C1-R2/AP1-Multi1_2",
        "visio_ip": "10.251.1.119",
        "visio_ip_read": "exact",
        "visio_switch": "CPA-ADM/1F/C1-R1R2/ST1-C2960X-LPS-2",
        "visio_port": "GE2/0/46",
    }
    items_cpa = [
        {
            "dnac_ap_name": "CPA-ADM/1F/C1-R2/AP1-Multi1_2",
            "DNAC_ip": "10.251.1.119",
            "DNAC_reachability": "Reachable",
            "src_uplinks": {"DNAC": ("CPA-ADM/1F/C1-R1R2/ST1-C2960X-LPS-2", "GE2/0/46")},
        },
        {
            "dnac_ap_name": "CPA-ADM/1F/C1-R1/AP2-Multi2_1",
            "DNAC_ip": "10.251.1.120",
            "DNAC_reachability": "Reachable",
            "src_uplinks": {"DNAC": ("CPA-ADM/1F/C1-R1R2/ST1-C2960X-LPS-2", "GE2/0/46")},
        },
        {
            "dnac_ap_name": "CPA-ADM/1F/C1-R1/AP1-Multi1_1",
            "DNAC_ip": "10.251.1.118",
            "DNAC_reachability": "Reachable",
        },
    ]
    assert audit_visio_glue_conflict(vis_cpa, items_cpa) is None, (
        "CPA C1-R2 shape must not 3-block from C1-R1 AP1 index nominee"
    )

    vis_cpa_ptw = {
        "visio_ap_name": "CPA-CTR/4F/PT-R1/AP1-POTD_Rm",
        "visio_ip": "10.251.24.117",
        "visio_ip_read": "exact",
        "visio_switch": "CPA-CTR/4F/PT-R1/ST1-C2960X-LPS-1",
        "visio_port": "GE1/0/45",
    }
    items_cpa_ptw = [
        {
            "dnac_ap_name": "CPA-CTR/4F/PT-R1/AP1-POTD_Rm",
            "DNAC_ip": "10.251.20.117",
            "DNAC_reachability": "Reachable",
            "src_uplinks": {"DNAC": ("CPA-CTR/4F/PT-R1/ST1-C2960X-LPS-1", "GigabitEthernet1/0/46")},
        },
        {
            "dnac_ap_name": "CPA-CTR/4F/PT-R1/AP2-Product_Rm",
            "DNAC_ip": "10.251.20.118",
            "DNAC_reachability": "Reachable",
            "src_uplinks": {"DNAC": ("CPA-CTR/4F/PT-R1/ST1-C2960X-LPS-1", "GigabitEthernet1/0/45")},
        },
        {
            "dnac_ap_name": "CPA-CTR/3F/TE-R1/AP1-4F_CCR_1",
            "DNAC_ip": "10.251.24.117",
            "DNAC_reachability": "Reachable",
        },
    ]
    assert audit_visio_glue(vis_cpa_ptw, items_cpa_ptw) is None, (
        "5/5 title match must not 3-block when IP/port nominees disagree"
    )

    vis_fiber = {
        "visio_ap_name": "SSP/5F/C1-R1/AP6-Fiber_room-2",
        "visio_ip": "10.247.48.7",
        "visio_ip_read": "exact",
        "visio_switch": "SSP-5F-C1-R1-ST1",
        "visio_port": "MultiGE1/0/6",
    }
    items_fiber = [
        {
            "dnac_ap_name": "SSP/5F/C1-R1/AP4-5D",
            "NCE_ip": "10.247.48.7",
            "NCE_reachability": "Normal",
        },
        {
            "dnac_ap_name": "SSP/5F/C1-R1/AP5-Fiber_room-2",
            "NCE_ip": "10.247.48.9",
            "NCE_reachability": "Normal",
        },
        {
            "dnac_ap_name": "SSP/5F/C1-R1/AP6-5C",
            "NCE_ip": "10.247.48.11",
            "NCE_reachability": "Normal",
            "src_uplinks": {"NCE": ("SSP-5F-C1-R1-ST1", "MultiGE1/0/6")},
        },
    ]
    audit = audit_visio_glue_conflict(vis_fiber, items_fiber)
    assert audit is not None, "fiber 3-way must block"
    assert audit.get("visio_glue_catalog_count", 0) >= MIN_BLOCK_CATALOG_APS

    vis_two = {
        "visio_ap_name": "SITE/1F/C1-R1/AP2-RoomA-draw",
        "visio_ip": "10.0.0.1",
        "visio_ip_read": "exact",
    }
    items_two = [
        {"dnac_ap_name": "SITE/1F/C1-R1/AP2-RoomA", "NCE_ip": "10.0.0.2", "NCE_reachability": "Normal"},
        {"dnac_ap_name": "SITE/1F/C1-R1/AP1-RoomB", "NCE_ip": "10.0.0.1", "NCE_reachability": "Normal"},
    ]
    two = audit_visio_glue(vis_two, items_two)
    assert two and two.get("visio_glue_two_way") == "yes", "2-way must not set conflict"
    assert not audit_visio_glue_conflict(vis_two, items_two), "2-way must not block"

    print("visio_glue_conflict self-check OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(_self_check())