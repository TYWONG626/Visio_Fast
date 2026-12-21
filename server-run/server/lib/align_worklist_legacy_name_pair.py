# -*- coding: utf-8 -*-
"""Alignment worklist: classify Visio vs DNAC/LLDP/NCE gaps for humans + records.

Buckets (alignment_bucket)
--------------------------
ALIGNED                 — hard-paired, name+port already match (switch ignored)
AUTO_EDIT_READY         — safe Visio text edit available (name and/or port)
ENABLE_LLDP             — AP alive on controller; uplink neighbor missing (not a fake AP)
ADD_TO_VISIO            — in catalog, missing on Visio, controller reachable/up
DO_NOT_ADD_UNREACHABLE  — in catalog, missing on Visio, controller down/unreachable
VISIO_ONLY_REVIEW       — on Visio, not paired to catalog
MANUAL_PORT_ON_VISIO    — paired but Visio has no port text to update
SWITCH_DIFF_REVIEW      — paired name+port OK/editable but switch text differs
REVIEW                  — everything else needing eyes

Does not edit Visio drawings. Used by step 03/04 Excel + JSON/TXT records.
"""

from __future__ import annotations

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import (  # noqa: E402
    classify_reach_state,
    pick_controller_reachability,
)

BOLD = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")
FILL_OK = PatternFill("solid", fgColor="C6EFCE")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")

_UP = re.compile(
    r"^(reachable|up|online|normal|managed|connected)$", re.I
)
_DOWN = re.compile(
    r"^(unreachable|down|offline|dead|non[- ]?registered|not\s*reachable|"
    r"unmanaged|unknown|no such information)$",
    re.I,
)


def _clean(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _flag_yes(value) -> bool:
    return _clean(value).lower() in {"yes", "y", "1", "true"}


def controller_status(row: dict) -> tuple[str, str]:
    """Return (status_text, source).

    Confirmed same-vendor AP+switch → source-first (Cisco→DNAC, Huawei→NCE).
    Otherwise status-first among DNAC/NCE (alive beats unreachable). LLDP last.
    Prefer catalog reachability/status_source when already chosen by step 01.
    """
    cat = _clean(row.get("reachability"))
    cat_src = _clean(
        row.get("status_source")
        or row.get("status_from")
        or row.get("controller_status_source")
    )
    dnac = _clean(row.get("DNAC_reachability") or row.get("DNAC_status"))
    nce = _clean(row.get("NCE_reachability") or row.get("NCE_status"))
    has_per_src = bool(
        (dnac and dnac.lower() != "no such information")
        or (nce and nce.lower() != "no such information")
    )
    if has_per_src:
        text, src, _ok = pick_controller_reachability(
            dnac_status=dnac,
            nce_status=nce,
            lldp_status=_clean(row.get("LLDP_reachability")),
            in_dnac=_flag_yes(row.get("in_DNAC")) or bool(dnac),
            in_nce=_flag_yes(row.get("in_NCE")) or bool(nce),
            in_lldp=_flag_yes(row.get("in_LLDP")),
            ap_vendor=_clean(row.get("ap_vendor")),
            sw_vendor=_clean(row.get("switch_vendor")),
            topology=_clean(row.get("topology_class")),
        )
        if text:
            return text, src
    if cat and cat.lower() != "no such information":
        return cat, cat_src or "catalog"
    text, src, _ok = pick_controller_reachability(
        dnac_status=dnac,
        nce_status=nce,
        lldp_status=_clean(row.get("LLDP_reachability")),
        in_dnac=_flag_yes(row.get("in_DNAC")),
        in_nce=_flag_yes(row.get("in_NCE")),
        in_lldp=_flag_yes(row.get("in_LLDP")),
        ap_vendor=_clean(row.get("ap_vendor")),
        sw_vendor=_clean(row.get("switch_vendor")),
        topology=_clean(row.get("topology_class")),
    )
    return text, src


def is_controller_reachable(row: dict) -> bool | None:
    """True=up, False=down, None=unknown."""
    status, _src = controller_status(row)
    if not status:
        return None
    state = classify_reach_state(status)
    if state == "up":
        return True
    if state == "down":
        return False
    return None


def has_trusted_uplink(row: dict) -> bool:
    sw = _clean(row.get("dnac_switch"))
    port = _clean(row.get("dnac_port"))
    src = _clean(row.get("monitor_switch_source")).upper()
    if src in {"DNAC", "LLDP"} and (sw or port):
        return True
    # Some rows only carry trusted_* after catalog Presence mapping into compare
    if _clean(row.get("trusted_switch")) or _clean(row.get("trusted_port")):
        return True
    return bool(sw and port)


def _site_token(ap_name: str) -> str:
    text = _clean(ap_name)
    if not text:
        return ""
    return text.split("/")[0].strip().upper()


def _folder_hint(source_file: str) -> str:
    if not source_file:
        return ""
    parts = Path(str(source_file).replace("\\", "/")).parts
    # Prefer a folder that looks like a site code (short, not "CDN"/"drawings")
    skip = {"CDN", "DRAWINGS", "WORK", "V0", "V1", "V2", "V3", "V4", "V5", "V6", "V7", "V8", "V9"}
    for part in reversed(parts[:-1]):
        if part.upper() in skip or part.startswith("V") and part[1:].isdigit():
            continue
        if part.lower().endswith((".vsdx", ".vsd")):
            continue
        return part
    return parts[-2] if len(parts) >= 2 else ""


def build_visio_placement_index(visio_aps: list[dict]) -> dict:
    """Index Visio APs by site and by switch for add-back page suggestions."""
    by_site: dict[str, list[dict]] = defaultdict(list)
    by_switch: dict[str, list[dict]] = defaultdict(list)
    for ap in visio_aps or []:
        name = _clean(ap.get("visio_ap_name") or ap.get("ap_name"))
        site = _site_token(name)
        sw = _clean(ap.get("visio_switch") or ap.get("switch_name")).upper()
        rec = {
            "ap_name": name,
            "page": _clean(ap.get("page") or ap.get("visio_page")),
            "source_file": _clean(ap.get("source_file") or ap.get("visio_source_file")),
            "folder": _folder_hint(ap.get("source_file") or ap.get("visio_source_file") or ""),
            "switch": _clean(ap.get("visio_switch") or ap.get("switch_name")),
        }
        if site:
            by_site[site].append(rec)
        if sw:
            by_switch[sw].append(rec)
    return {"by_site": by_site, "by_switch": by_switch}


def suggest_visio_placement(row: dict, index: dict) -> tuple[str, str, str]:
    """Return (site_or_folder, page, evidence)."""
    ap = _clean(row.get("dnac_ap_name"))
    site = _site_token(ap)
    sw = _clean(row.get("dnac_switch") or row.get("trusted_switch")).upper()

    candidates: list[dict] = []
    if sw and sw in index.get("by_switch", {}):
        candidates = index["by_switch"][sw]
        evidence = f"same switch as other Visio APs ({sw})"
    elif site and site in index.get("by_site", {}):
        candidates = index["by_site"][site]
        evidence = f"same site token ({site})"
    else:
        return site, "", "no Visio peers found for site/switch"

    if not candidates:
        return site, "", evidence

    page_counts = Counter(c["page"] for c in candidates if c["page"])
    folder_counts = Counter(c["folder"] for c in candidates if c["folder"])
    page = page_counts.most_common(1)[0][0] if page_counts else ""
    folder = folder_counts.most_common(1)[0][0] if folder_counts else site
    file_counts = Counter(c["source_file"] for c in candidates if c["source_file"])
    src = file_counts.most_common(1)[0][0] if file_counts else ""
    where = folder or site
    if src:
        evidence = f"{evidence}; example file={Path(src).name}"
    return where, page, evidence


def classify_row(row: dict, *, placement_index: dict | None = None) -> dict:
    """Attach alignment_bucket / human_action / suggested placement fields."""
    out = dict(row)
    paired = bool(row.get("paired"))
    soft = bool(row.get("soft_port_hint") or row.get("soft_hint"))
    port_status = _clean(row.get("port_status"))
    sw_status = _clean(row.get("switch_status"))
    rec_ap = _clean(row.get("recommend_visio_ap_name"))
    rec_port = _clean(row.get("recommend_visio_port"))
    alive = is_controller_reachable(row)
    status, status_src = controller_status(row)
    uplink = has_trusted_uplink(row)

    site, page, evidence = ("", "", "")
    if placement_index is not None:
        site, page, evidence = suggest_visio_placement(row, placement_index)

    bucket = "REVIEW"
    human = _clean(row.get("recommended_action")) or "Review manually"

    if paired:
        ap100 = False
        try:
            ap100 = float(row.get("ap_similarity_pct") or 0) >= 100.0
        except (TypeError, ValueError):
            ap100 = False
        if ap100 and port_status == "exact":
            bucket = "ALIGNED"
            human = "No Visio change needed (AP name + port already aligned)"
            # Only hard switch wording mismatch — "close" (ST1↔SWS style) stays ALIGNED
            if sw_status == "differ":
                bucket = "SWITCH_DIFF_REVIEW"
                human = (
                    "AP name + port aligned; switch text differs — review drawing "
                    f"(Visio={_clean(row.get('visio_switch'))} vs "
                    f"catalog={_clean(row.get('dnac_switch'))})"
                )
        elif port_status == "Visio missing":
            bucket = "MANUAL_PORT_ON_VISIO"
            human = (
                "Add port text on Visio for this AP (catalog has "
                f"{_clean(row.get('dnac_port')) or 'no port'}); file not auto-edited"
            )
            if not uplink and alive is True:
                bucket = "ENABLE_LLDP"
                human = (
                    f"Controller status {status or 'reachable'} ({status_src or 'DNAC/NCE'}). "
                    "No trusted CDP/LLDP uplink — enable LLDP neighbor on the access "
                    "switch port. Do not treat this Visio AP as fake/dead."
                )
        elif rec_ap or (rec_port.startswith("Update Visio port to:") and port_status == "differ"):
            bucket = "AUTO_EDIT_READY"
            human = "Auto-edit Visio text to match catalog (name and/or port)"
        elif not uplink and alive is True:
            bucket = "ENABLE_LLDP"
            human = (
                f"Controller status {status or 'reachable'} ({status_src or 'DNAC/NCE'}). "
                "Missing CDP/LLDP uplink — enable LLDP neighbor on access switch. "
                "Do not remove/ignore the Visio AP as fake."
            )
        else:
            bucket = "REVIEW"
            human = _clean(row.get("recommended_action")) or "Paired with differences — review"
    elif soft:
        if rec_ap or rec_port:
            bucket = "AUTO_EDIT_READY"
            human = "Soft near-miss — auto-edit only if identity confirmed; else review"
        elif not uplink and alive is True:
            bucket = "ENABLE_LLDP"
            human = (
                f"Soft near-miss; controller {status or 'reachable'}. "
                "No uplink neighbor — enable LLDP; not a fake AP."
            )
        else:
            bucket = "REVIEW"
            human = "Soft near-miss — confirm identity before editing Visio"
    else:
        # Catalog AP with no Visio pair
        ap = _clean(row.get("dnac_ap_name"))
        if alive is True:
            bucket = "ADD_TO_VISIO"
            human = (
                f"AP reachable/up ({status}; {status_src or 'DNAC/NCE'}) but not found "
                f"on Visio. Recommend add on site/folder '{site or _site_token(ap)}' "
                f"page '{page or '(unknown — pick wireless page for that site)'}' "
                f"({evidence}). Switch={_clean(row.get('dnac_switch')) or '-'} "
                f"Port={_clean(row.get('dnac_port')) or '-'}."
            )
            if not uplink:
                out["add_to_visio_note"] = (
                    "No CDP/LLDP uplink yet — enable LLDP neighbor on the access switch "
                    "so port can be filled accurately after add."
                )
                human += " " + out["add_to_visio_note"]
        elif alive is False:
            bucket = "DO_NOT_ADD_UNREACHABLE"
            human = (
                f"AP status {status or 'unreachable/down'} ({status_src or 'DNAC/NCE'}) — "
                "no need to add back to Visio map."
            )
        else:
            bucket = "REVIEW"
            human = (
                "AP not paired and controller reachability unknown — review inventory "
                "before adding to Visio."
            )

    out["alignment_bucket"] = bucket
    out["human_action"] = human
    out["controller_status"] = status
    out["controller_status_source"] = status_src
    out["suggested_visio_site"] = site
    out["suggested_visio_page"] = page
    out["placement_evidence"] = evidence
    # Keep recommended_action in sync for Excel readers
    out["recommended_action"] = human
    return out


def classify_visio_only(ap: dict) -> dict:
    name = _clean(ap.get("visio_ap_name") or ap.get("ap_name"))
    return {
        "alignment_bucket": "VISIO_ONLY_REVIEW",
        "human_action": (
            "Visio has this AP but it was not paired to DNAC/LLDP/NCE. "
            "Verify if retired/wrong name, or missing from inventory export."
        ),
        "dnac_ap_name": "",
        "visio_ap_name": name,
        "visio_page": _clean(ap.get("page") or ap.get("visio_page")),
        "visio_source_file": _clean(ap.get("source_file") or ap.get("visio_source_file")),
        "visio_switch": _clean(ap.get("visio_switch") or ap.get("switch_name")),
        "visio_port": _clean(ap.get("visio_port") or ap.get("port")),
        "ap_text": _clean(ap.get("ap_text") or ap.get("text")),
        "page_index": _clean(ap.get("page_index")),
        "ap_shape_id": _clean(ap.get("ap_shape_id") or ap.get("shape_id")),
        "controller_status": "",
        "controller_status_source": "",
        "suggested_visio_site": _folder_hint(ap.get("source_file") or ""),
        "suggested_visio_page": _clean(ap.get("page") or ""),
        "placement_evidence": "",
        "recommended_action": (
            "Visio-only AP — review; not auto-deleted."
        ),
        "reachability": "",
        "paired": False,
    }


def enrich_compare_result(result: dict) -> dict:
    """Mutate result rows with alignment fields; attach worklist lists."""
    visio_aps = []
    # Rebuild placement peers from paired/soft rows + unpaired_visio
    for row in result.get("all_results") or []:
        if row.get("visio_ap_name") or row.get("nearest_visio_ap_name"):
            visio_aps.append(
                {
                    "visio_ap_name": row.get("visio_ap_name") or row.get("nearest_visio_ap_name"),
                    "page": row.get("visio_page"),
                    "source_file": row.get("visio_source_file"),
                    "visio_switch": row.get("visio_switch"),
                }
            )
    for ap in result.get("unpaired_visio") or []:
        visio_aps.append(ap)

    index = build_visio_placement_index(visio_aps)
    enriched = [classify_row(r, placement_index=index) for r in (result.get("all_results") or [])]
    result["all_results"] = enriched

    # Refresh by_sheet lists if present
    if result.get("by_sheet"):
        for sheet, rows in list(result["by_sheet"].items()):
            keys = {(r.get("final_sheet"), r.get("final_row"), r.get("dnac_ap_name")) for r in rows}
            result["by_sheet"][sheet] = [
                r
                for r in enriched
                if (r.get("final_sheet"), r.get("final_row"), r.get("dnac_ap_name")) in keys
            ]

    if result.get("unpaired_dnac") is not None:
        result["unpaired_dnac"] = [r for r in enriched if not r.get("paired")]

    visio_only = [classify_visio_only(ap) for ap in (result.get("unpaired_visio") or [])]
    result["visio_only_worklist"] = visio_only

    # Page-local APx+IP hard-layout outliers + port spacing cosmetics (flag only)
    try:
        from modify_logic import (
            annotate_page_layout_outliers,
            annotate_port_cosmetic_flags,
        )
    except Exception:
        annotate_page_layout_outliers = None  # type: ignore
        annotate_port_cosmetic_flags = None  # type: ignore
    layout_pool = list(enriched) + list(visio_only)
    if annotate_page_layout_outliers:
        annotate_page_layout_outliers(layout_pool)
    if annotate_port_cosmetic_flags:
        annotate_port_cosmetic_flags(layout_pool)
    format_followups = [r for r in layout_pool if r.get("format_followup")]
    port_cosmetics = [r for r in layout_pool if r.get("port_cosmetic_followup")]
    result["format_followups"] = format_followups
    result["port_cosmetic_followups"] = port_cosmetics

    buckets: dict[str, list[dict]] = defaultdict(list)
    for row in enriched:
        buckets[row.get("alignment_bucket") or "REVIEW"].append(row)
    for row in visio_only:
        buckets["VISIO_ONLY_REVIEW"].append(row)
    result["alignment_buckets"] = dict(buckets)
    result["alignment_counts"] = {k: len(v) for k, v in sorted(buckets.items())}
    return result


_BUCKET_PLAIN = {
    "ALIGNED": ("Aligned — no Visio text change", "ok"),
    "AUTO_EDIT_READY": ("Auto edit ready — run step 04 / 04_1", "action"),
    "SWITCH_DIFF_REVIEW": ("Switch text differs — name/port OK, review switch wording", "review"),
    "ADD_TO_VISIO": ("Add to Visio — catalog AP missing on drawing (controller up)", "action"),
    "DO_NOT_ADD_UNREACHABLE": ("Do not add — missing on Visio and controller down", "skip"),
    "ENABLE_LLDP": ("Enable LLDP — controller up, no uplink neighbor", "action"),
    "VISIO_ONLY_REVIEW": ("Visio only — on drawing, not paired to catalog", "review"),
    "MANUAL_PORT_ON_VISIO": ("Manual port on Visio — no port text to auto-fix", "review"),
    "REVIEW": ("Review other — needs human eyes", "review"),
}


WORKLIST_COLS = [
    "alignment_bucket",
    "human_action",
    "format_followup_tag",
    "format_layout",
    "format_page_norm",
    "format_followup_reason",
    "port_cosmetic_tag",
    "port_cosmetic_suggested",
    "port_cosmetic_reason",
    "dnac_ap_name",
    "visio_ap_name",
    "nearest_visio_ap_name",
    "controller_status",
    "controller_status_source",
    "reachability",
    "DNAC_reachability",
    "NCE_reachability",
    "LLDP_reachability",
    "ap_sources",
    "in_DNAC",
    "in_LLDP",
    "in_NCE",
    "dnac_switch",
    "dnac_port",
    "visio_switch",
    "visio_port",
    "port_status",
    "switch_status",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "suggested_visio_site",
    "suggested_visio_page",
    "placement_evidence",
    "add_to_visio_note",
    "visio_page",
    "visio_source_file",
    "ap_shape_id",
    "paired",
    "soft_hint",
]

FORMAT_FOLLOWUP_COLS = [
    "format_followup_tag",
    "format_layout",
    "format_page_norm",
    "format_followup_reason",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_page",
    "visio_source_file",
    "ap_shape_id",
    "ap_text",
    "alignment_bucket",
    "human_action",
]

PORT_COSMETIC_WORKLIST_COLS = [
    "port_cosmetic_tag",
    "visio_port",
    "port_cosmetic_suggested",
    "port_cosmetic_reason",
    "dnac_port",
    "port_status",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_page",
    "visio_source_file",
    "alignment_bucket",
    "human_action",
]


def _write_sheet(wb: Workbook, title: str, rows: list[dict], cols: list[str]) -> None:
    ws = wb.create_sheet(title[:31])
    for i, col in enumerate(cols, 1):
        cell = ws.cell(1, i, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(rows, 2):
        for ci, col in enumerate(cols, 1):
            val = row.get(col, "")
            if isinstance(val, bool):
                val = "yes" if val else "no"
            ws.cell(ri, ci, val)
    for i, col in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(48, len(col) + 2))
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(rows) + 1}"


def write_alignment_workbook(path: Path, result: dict, meta: dict | None = None) -> Path:
    """Write dedicated alignment / human worklist Excel."""
    meta = meta or {}
    if "alignment_buckets" not in result:
        enrich_compare_result(result)
    buckets = result.get("alignment_buckets") or {}
    counts = result.get("alignment_counts") or {}
    format_followups = list(result.get("format_followups") or [])
    port_cosmetics = list(result.get("port_cosmetic_followups") or [])
    all_rows = list(result.get("all_results") or []) + list(result.get("visio_only_worklist") or [])
    total = len(all_rows)
    auto_n = int(counts.get("AUTO_EDIT_READY") or 0)
    human_n = total - auto_n - int(counts.get("ALIGNED") or 0)

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "Alignment worklist — Visio vs DNAC / LLDP / NCE"
    summary["A1"].font = BOLD
    summary["A2"] = (
        "What this file is: planning view of catalog vs Visio. "
        "It does NOT edit drawings by itself."
    )
    summary["A2"].fill = FILL_NOTE
    summary.merge_cells("A2:D2")
    summary["A3"] = _clean(meta.get("stamp"))
    summary["A5"] = "Pipeline status"
    summary["A5"].font = BOLD
    summary["A6"] = f"Compared / listed APs: {total}"
    summary["A7"] = f"Already OK (Aligned): {counts.get('ALIGNED') or 0}"
    summary["A7"].fill = FILL_OK
    summary["A8"] = f"Auto-edit ready (run 04 / 04_1): {auto_n}"
    summary["A8"].fill = FILL_WARN
    summary["A9"] = (
        f"Switch wording only (name/port OK): {counts.get('SWITCH_DIFF_REVIEW') or 0}"
    )
    summary["A10"] = f"Need human follow-up (other buckets): {max(0, human_n)}"
    summary["A11"] = f"Visio format follow-up (page layout outliers): {len(format_followups)}"
    if format_followups:
        summary["A11"].fill = FILL_WARN
    summary["A12"] = (
        f"Port cosmetic follow-up (e.g. TE2/0/ 48 spacing): {len(port_cosmetics)}"
    )
    if port_cosmetics:
        summary["A12"].fill = FILL_WARN

    summary["A14"] = "What to do next (suggested order)"
    summary["A14"].font = BOLD
    next_steps = [
        "1. Open sheet Auto edit ready → run scripts/04_1_update_visio_drawings.py when ready.",
        "2. Open Add to Visio → humans add shapes (not automated).",
        "3. Open Enable LLDP → fix uplink neighbor on access switches.",
        "4. Open Switch diff review → optional switch-text cleanup (AP name/port already OK).",
        "5. Open Visio format follow-up → Visio editors align hard layout "
        "(e.g. remove forced newline before IP) with peers on the same page.",
        "6. Open Port cosmetic follow-up → Visio editors remove extra spaces "
        "(e.g. TE2/0/ 48 → TE2/0/48); flag only, not auto-edited.",
        "7. Review Visio only / Review other / Do not add as needed.",
    ]
    for i, line in enumerate(next_steps, 15):
        summary.cell(i, 1, line)

    start = 15 + len(next_steps) + 1
    summary.cell(start, 1, "Bucket").font = BOLD
    summary.cell(start, 2, "Count").font = BOLD
    summary.cell(start, 3, "Plain-English meaning").font = BOLD
    summary.cell(start, 4, "Who acts").font = BOLD
    who = {
        "ok": "None",
        "action": "Ops / auto step 04",
        "review": "Human review",
        "skip": "Usually skip",
    }
    row_i = start + 1
    for name, count in sorted(counts.items(), key=lambda x: (-x[1], x[0])):
        plain, kind = _BUCKET_PLAIN.get(name, (name, "review"))
        summary.cell(row_i, 1, name)
        cell = summary.cell(row_i, 2, count)
        summary.cell(row_i, 3, plain)
        summary.cell(row_i, 4, who.get(kind, "Human"))
        if name == "ALIGNED":
            cell.fill = FILL_OK
        elif name in {"ADD_TO_VISIO", "ENABLE_LLDP", "AUTO_EDIT_READY"}:
            cell.fill = FILL_WARN
        elif name in {"DO_NOT_ADD_UNREACHABLE", "VISIO_ONLY_REVIEW"}:
            cell.fill = FILL_BAD
        row_i += 1
    if format_followups:
        summary.cell(row_i, 1, "VISIO_FORMAT_FOLLOWUP")
        cell = summary.cell(row_i, 2, len(format_followups))
        cell.fill = FILL_WARN
        summary.cell(
            row_i,
            3,
            "Page-local APx+IP hard layout differs from peers (data often OK)",
        )
        summary.cell(row_i, 4, "Visio editor")
        row_i += 1
    if port_cosmetics:
        summary.cell(row_i, 1, "PORT_COSMETIC_SPACING")
        cell = summary.cell(row_i, 2, len(port_cosmetics))
        cell.fill = FILL_WARN
        summary.cell(
            row_i,
            3,
            "Visio port has extra spaces (e.g. TE2/0/ 48); identity often already OK",
        )
        summary.cell(row_i, 4, "Visio editor")

    # Optional: top pages with format follow-ups
    if format_followups:
        row_i += 2
        summary.cell(row_i, 1, "Top pages with format follow-ups").font = BOLD
        row_i += 1
        top = Counter(
            (
                f"{_clean(r.get('visio_source_file'))} | {_clean(r.get('visio_page'))}"
                for r in format_followups
            )
        )
        for label, n in top.most_common(8):
            summary.cell(row_i, 1, label)
            summary.cell(row_i, 2, n)
            row_i += 1

    summary.column_dimensions["A"].width = 72
    summary.column_dimensions["B"].width = 12
    summary.column_dimensions["C"].width = 70
    summary.column_dimensions["D"].width = 18

    _write_sheet(wb, "All alignment", all_rows, WORKLIST_COLS)
    for key, title in (
        ("ADD_TO_VISIO", "Add to Visio"),
        ("DO_NOT_ADD_UNREACHABLE", "Do not add"),
        ("ENABLE_LLDP", "Enable LLDP"),
        ("VISIO_ONLY_REVIEW", "Visio only"),
        ("AUTO_EDIT_READY", "Auto edit ready"),
        ("MANUAL_PORT_ON_VISIO", "Manual port on Visio"),
        ("SWITCH_DIFF_REVIEW", "Switch diff review"),
        ("ALIGNED", "Aligned"),
        ("REVIEW", "Review other"),
    ):
        _write_sheet(wb, title, buckets.get(key) or [], WORKLIST_COLS)
    _write_sheet(wb, "Visio format follow-up", format_followups, FORMAT_FOLLOWUP_COLS)
    _write_sheet(wb, "Port cosmetic follow-up", port_cosmetics, PORT_COSMETIC_WORKLIST_COLS)

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        from datetime import datetime

        alt = path.with_name(f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}")
        wb.save(alt)
        return alt


def write_alignment_logs(stem: Path, result: dict, meta: dict | None = None) -> tuple[Path, Path]:
    meta = meta or {}
    if "alignment_buckets" not in result:
        enrich_compare_result(result)
    format_followups = list(result.get("format_followups") or [])
    port_cosmetics = list(result.get("port_cosmetic_followups") or [])
    payload = {
        "generated_at": meta.get("stamp"),
        "purpose": "Alignment record: what differs between Visio and DNAC/LLDP/NCE",
        "counts": result.get("alignment_counts") or {},
        "format_followup_count": len(format_followups),
        "port_cosmetic_count": len(port_cosmetics),
        "notes": meta.get("notes") or [],
        "format_followups": [
            {
                "format_followup_tag": r.get("format_followup_tag"),
                "format_layout": r.get("format_layout"),
                "format_page_norm": r.get("format_page_norm"),
                "format_followup_reason": r.get("format_followup_reason"),
                "visio_ap_name": r.get("visio_ap_name") or r.get("nearest_visio_ap_name"),
                "dnac_ap_name": r.get("dnac_ap_name"),
                "visio_page": r.get("visio_page"),
                "visio_source_file": r.get("visio_source_file"),
                "ap_shape_id": r.get("ap_shape_id"),
            }
            for r in format_followups
        ],
        "port_cosmetic_followups": [
            {
                "port_cosmetic_tag": r.get("port_cosmetic_tag"),
                "visio_port": r.get("visio_port"),
                "port_cosmetic_suggested": r.get("port_cosmetic_suggested"),
                "port_cosmetic_reason": r.get("port_cosmetic_reason"),
                "dnac_port": r.get("dnac_port"),
                "visio_ap_name": r.get("visio_ap_name") or r.get("nearest_visio_ap_name"),
                "dnac_ap_name": r.get("dnac_ap_name"),
                "visio_page": r.get("visio_page"),
                "visio_source_file": r.get("visio_source_file"),
            }
            for r in port_cosmetics
        ],
        "buckets": {
            name: [
                {
                    "alignment_bucket": r.get("alignment_bucket"),
                    "dnac_ap_name": r.get("dnac_ap_name"),
                    "visio_ap_name": r.get("visio_ap_name") or r.get("nearest_visio_ap_name"),
                    "controller_status": r.get("controller_status"),
                    "controller_status_source": r.get("controller_status_source"),
                    "human_action": r.get("human_action"),
                    "suggested_visio_site": r.get("suggested_visio_site"),
                    "suggested_visio_page": r.get("suggested_visio_page"),
                    "dnac_switch": r.get("dnac_switch"),
                    "dnac_port": r.get("dnac_port"),
                    "visio_source_file": r.get("visio_source_file"),
                    "visio_page": r.get("visio_page"),
                    "format_followup_tag": r.get("format_followup_tag"),
                    "format_layout": r.get("format_layout"),
                    "format_page_norm": r.get("format_page_norm"),
                    "port_cosmetic_tag": r.get("port_cosmetic_tag"),
                }
                for r in rows
            ]
            for name, rows in (result.get("alignment_buckets") or {}).items()
        },
    }
    stem = Path(stem)
    stem.parent.mkdir(parents=True, exist_ok=True)
    json_path = stem.with_suffix(".json")
    txt_path = stem.with_suffix(".txt")
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    lines = [
        f"Alignment worklist — {meta.get('stamp') or ''}",
        "Visio vs DNAC / LLDP / NCE",
        "",
        "Counts:",
    ]
    for name, count in sorted((result.get("alignment_counts") or {}).items()):
        plain = _BUCKET_PLAIN.get(name, (name, ""))[0]
        lines.append(f"  {name}: {count}  ({plain})")
    lines.append(f"  VISIO_FORMAT_FOLLOWUP: {len(format_followups)}")
    lines.append(f"  PORT_COSMETIC_SPACING: {len(port_cosmetics)}")
    lines.append("")
    if format_followups:
        lines.append(f"## VISIO_FORMAT_FOLLOWUP ({len(format_followups)})")
        for r in format_followups[:500]:
            ap = r.get("visio_ap_name") or r.get("dnac_ap_name") or "?"
            lines.append(
                f"- {ap} | {r.get('visio_page')} | {r.get('format_layout')} "
                f"vs norm {r.get('format_page_norm')}: {r.get('format_followup_reason')}"
            )
        lines.append("")
    if port_cosmetics:
        lines.append(f"## PORT_COSMETIC_SPACING ({len(port_cosmetics)})")
        for r in port_cosmetics[:500]:
            ap = r.get("visio_ap_name") or r.get("dnac_ap_name") or "?"
            lines.append(
                f"- {ap} | {r.get('visio_page')} | {r.get('visio_port')!r} → "
                f"{r.get('port_cosmetic_suggested')!r}"
            )
        lines.append("")
    for name in (
        "ADD_TO_VISIO",
        "DO_NOT_ADD_UNREACHABLE",
        "ENABLE_LLDP",
        "VISIO_ONLY_REVIEW",
        "AUTO_EDIT_READY",
        "MANUAL_PORT_ON_VISIO",
    ):
        rows = (result.get("alignment_buckets") or {}).get(name) or []
        if not rows:
            continue
        lines.append(f"## {name} ({len(rows)})")
        for r in rows[:500]:
            ap = r.get("dnac_ap_name") or r.get("visio_ap_name") or "?"
            lines.append(f"- {ap}: {r.get('human_action')}")
        if len(rows) > 500:
            lines.append(f"  ... and {len(rows) - 500} more")
        lines.append("")
    txt_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return json_path, txt_path
