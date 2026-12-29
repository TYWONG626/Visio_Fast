# -*- coding: utf-8 -*-
"""Step 04 — Catalog AP/port Visio edits (fast path, simple Actions Excel).

Default behaviour matches the earlier ~30‑minute step‑04 style:
  - DNAC / LLDP / NCE AP name + interface port corrections only
  - Actions Excel sheets: Summary, All APs, Good no change, Modified, Not modified
  - No page-layout / port-cosmetic annotation sheets (those belong in step 05)
  - AP path standardization is OFF unless ``--with-standardize`` is passed

Outputs default under ``Results/`` (04_Visio_Update_* filenames).
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from common import display_name

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
RESULTS = ROOT / "Results"

DEFAULT_ACTIONS_XLSX = RESULTS / "04_Visio_Update_Actions.xlsx"
DEFAULT_LOG_STEM = RESULTS / "04_Visio_Update_log"
VISIO_UPDATE_ACTIONS_NAMES = (
    "04_Visio_Update_Actions.xlsx",
    "04_1_Visio_Update_Actions.xlsx",
)
VISIO_UPDATE_LOG_STEMS = ("04_Visio_Update_log", "04_1_Visio_Update_log")


def resolve_visio_update_log_json(results_dir: Path) -> Path | None:
    for stem in VISIO_UPDATE_LOG_STEMS:
        path = results_dir / f"{stem}.json"
        if path.is_file():
            return path
        alts = sorted(results_dir.glob(f"{stem}*.json"))
        if alts:
            return alts[-1]
    return None


def resolve_visio_update_actions_xlsx(results_dir: Path) -> Path | None:
    for name in VISIO_UPDATE_ACTIONS_NAMES:
        path = results_dir / name
        if path.is_file():
            return path
    return None
DEFAULT_COMPARE_XLSX = RESULTS / "03_Catalog_vs_Visio_Compare.xlsx"

BOLD = Font(bold=True)
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")
FILL_EXACT = PatternFill("solid", fgColor="C6EFCE")
FILL_PARTIAL = PatternFill("solid", fgColor="FFEB9C")
FILL_DIFF = PatternFill("solid", fgColor="FFC7CE")
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")

_FILE_FILTER = ""
_SITE_FILTERS: frozenset[str] = frozenset()
_SITE_EXCLUDES: frozenset[str] = frozenset()
_WITH_STANDARDIZE = False
_FIX_CATEGORIES: set[str] = set()
_COMPARE_XLSX_FOR_03: Path | None = None

# Lean columns — no format/cosmetic follow-up fields
SIMPLE_COLS = [
    "action_bucket",
    "match",
    "final_sheet",
    "dnac_ap_name",
    "visio_ap_name",
    "dnac_switch",
    "visio_switch",
    "dnac_port",
    "visio_port",
    "port_status",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "skip_reason",
    "will_edit_ap",
    "will_edit_port",
    "will_edit_ip",
    "link_review_tag",
    "port_swap_ambiguous",
    "visio_pair_method",
    "visio_ip",
    "trusted_ip",
    "visio_ip_shape_id",
    "visio_page",
    "visio_source_file",
    "ap_shape_id",
    "interface_shape_id",
    "visio_changes",
]


def _load_sep():
    import importlib.util

    path = HERE / "fix_ap_separators_core.py"
    spec = importlib.util.spec_from_file_location("fix_ap_separators_core", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["fix_ap_separators_core"] = mod
    spec.loader.exec_module(mod)
    return mod


def _standardized_ap_name(name: str) -> tuple[str, bool]:
    """Return (suggested, changed) when high-confidence; else (original, False)."""
    sep = _load_sep()
    sug = sep.standardize_ap_separators(name or "")
    if sug.get("confidence") != "high":
        return (name or "").strip(), False
    suggested = (sug.get("suggested") or "").strip()
    if not suggested:
        return (name or "").strip(), False
    return suggested, bool(sug.get("changed")) or suggested != (name or "").strip()


def _ap_edit_target(K, row: dict) -> tuple[str, bool]:
    """Target Visio AP hostname and whether a write is needed."""
    visio = display_name(
        row.get("visio_ap_name") or row.get("nearest_visio_ap_name") or ""
    )
    dnac = display_name(row.get("dnac_ap_name") or "")

    dnac_std, _ = _standardized_ap_name(dnac) if dnac else ("", False)
    vis_std, vis_changed = _standardized_ap_name(visio) if visio else ("", False)

    if dnac and K.normalize_name(visio) != K.normalize_name(dnac):
        target = dnac_std or dnac
        return target, True
    # Logical match but raw separators differ (_ vs /) → catalog as-is
    if dnac and K.normalize_name(visio) == K.normalize_name(dnac) and dnac != visio:
        return dnac, True
    if vis_changed:
        return vis_std, True
    if dnac_std and dnac and dnac_std != dnac:
        return dnac_std, K.normalize_name(dnac_std) != K.normalize_name(visio)
    return visio, False


def merge_ap_standardize_buckets(K, buckets: dict) -> dict:
    """Add or adjust AP name edits for path/description standardization."""
    good = list(buckets.get("good") or [])
    apply = list(buckets.get("apply") or [])
    skipped = list(buckets.get("skipped") or [])

    new_good: list[dict] = []
    new_apply: list[dict] = []

    def row_key(r: dict) -> tuple:
        return (
            (r.get("visio_source_file") or "").replace("\\", "/").lower(),
            str(r.get("ap_shape_id") or ""),
        )

    seen_apply = {row_key(r) for r in apply}

    def enrich(row: dict, *, from_good: bool) -> tuple[dict, bool]:
        if not row.get("paired"):
            return row, False
        if not row.get("ap_shape_id") or not row.get("visio_source_file"):
            return row, False

        visio = display_name(
            row.get("visio_ap_name") or row.get("nearest_visio_ap_name") or ""
        )
        target, needs = _ap_edit_target(K, row)
        if not needs or not target:
            return row, False
        if target == visio:
            return row, False
        if K.normalize_name(target) == K.normalize_name(visio) and target == visio:
            return row, False

        out = dict(row)
        if visio:
            out["visio_ap_name"] = visio
        out["will_edit_ap"] = True
        out["recommend_visio_ap_name"] = f"{K.REC_AP_PREFIX}{target}"
        note = (out.get("skip_reason") or "").strip()
        tag = "AP name standardized (Site/Floor/.../APx-)"
        out["skip_reason"] = f"{note}; {tag}" if note else tag
        if from_good:
            out["will_edit_port"] = False
        return out, True

    for row in apply:
        enriched, _ = enrich(row, from_good=False)
        new_apply.append(enriched)

    for row in good:
        enriched, moved = enrich(row, from_good=True)
        if moved and row_key(enriched) not in seen_apply:
            new_apply.append(enriched)
            seen_apply.add(row_key(enriched))
        else:
            new_good.append(row)

    return {"good": new_good, "apply": new_apply, "skipped": skipped}


def filter_apply_by_sites(
    rows: list[dict],
    sites: frozenset[str],
    excludes: frozenset[str] | None = None,
) -> list[dict]:
    from visio_site_scope import filter_apply_by_sites as _filter

    return _filter(rows, sites, excludes)


def filter_apply_by_file(rows: list[dict], file_filter: str) -> list[dict]:
    if not file_filter:
        return rows
    needle = file_filter.replace("\\", "/").lower()
    name_only = Path(file_filter).name.lower()
    out = []
    for r in rows:
        src = (r.get("visio_source_file") or "").replace("\\", "/").lower()
        if needle in src or src.endswith(name_only) or Path(src).name.lower() == name_only:
            out.append(r)
    return out


def _cell_value(row: dict, name: str):
    value = row.get(name, "")
    if name == "visio_changes" and isinstance(value, list):
        return json.dumps(value, ensure_ascii=False)
    if isinstance(value, bool):
        return "yes" if value else "no"
    return value


def _write_rows(ws, title: str, rows: list[dict], cols: list[str]) -> None:
    ws["A1"] = title
    ws["A1"].font = BOLD
    for i, col in enumerate(cols, 1):
        cell = ws.cell(3, i, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(rows, 4):
        for ci, col in enumerate(cols, 1):
            ws.cell(ri, ci, _cell_value(row, col))
    for i, col in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(42, len(col) + 2))
    ws.freeze_panes = "A4"
    if rows:
        ws.auto_filter.ref = f"A3:{get_column_letter(len(cols))}{3 + len(rows)}"


def _03_ready_split(compare_xlsx) -> dict[str, int]:
    """Count 03 Pending and visio_fix_ready rows for the 04 Summary."""
    path = Path(str(compare_xlsx or ""))
    empty = {
        "pending": 0,
        "ready": 0,
        "ready_not_pending": 0,
        "pending_not_ready": 0,
    }
    if not path.is_file():
        return empty
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if "All APs" not in wb.sheetnames:
            return empty
        rows = wb["All APs"].iter_rows(values_only=True)
        header = None
        for raw in rows:
            vals = [str(c).strip() if c is not None else "" for c in raw]
            if "dnac_ap_name" in vals and "bucket" in vals:
                header = vals
                break
        if not header:
            return empty
        i_bucket = header.index("bucket")
        i_ready = header.index("visio_fix_ready") if "visio_fix_ready" in header else None
        pending = ready = ready_not_pending = pending_not_ready = 0
        for raw in rows:
            bucket = str(raw[i_bucket] or "").strip() if i_bucket < len(raw) else ""
            ready_flag = ""
            if i_ready is not None and i_ready < len(raw):
                ready_flag = str(raw[i_ready] or "").strip().lower()
            is_ready = ready_flag in {"yes", "y", "true", "1"}
            is_pending = bucket == "Pending to modify in Visio"
            if is_pending:
                pending += 1
                if not is_ready:
                    pending_not_ready += 1
            if is_ready:
                ready += 1
                if not is_pending:
                    ready_not_pending += 1
        return {
            "pending": pending,
            "ready": ready,
            "ready_not_pending": ready_not_pending,
            "pending_not_ready": pending_not_ready,
        }
    finally:
        wb.close()


def write_actions_workbook_simple(
    path: Path,
    good: list[dict],
    modified: list[dict],
    skipped: list[dict],
    meta: dict,
) -> Path:
    """Prior-style Actions Excel: Summary + All APs + Good + Modified + Not modified."""
    for r in good:
        r["action_bucket"] = "good_no_change"
    for r in modified:
        r["action_bucket"] = "modified_in_visio"
    for r in skipped:
        r["action_bucket"] = "not_modified"

    pool = list(good) + list(modified) + list(skipped)
    meta = dict(meta or {})
    meta["format_followup_count"] = 0
    meta["port_cosmetic_count"] = 0
    meta["format_followups"] = []
    meta["port_cosmetic_followups"] = []

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "04 Visio update actions — what was applied vs skipped"
    ws["A1"].font = BOLD
    ws["A2"] = (
        "Catalog AP name, IP, and port edits. "
        "Human follow-ups (spacing, add-to-map, LLDP, unreachable) are in step 05."
    )
    ws["A2"].fill = FILL_NOTE
    ws.merge_cells("A2:D2")
    ws["A3"] = f"CDN folder: {meta.get('cdn_test', '')}"
    ws["A4"] = f"Compare: {meta.get('compare_xlsx', '')}"
    ws["A5"] = f"Log: {meta.get('log_json', '')}"

    ws["A7"] = "Counts"
    ws["A7"].font = BOLD
    ws["A8"] = "Good (already correct — no Visio edit)"
    ws["B8"] = len(good)
    ws["B8"].fill = FILL_EXACT
    ws["A9"] = "Modified in Visio (auto text write)"
    ws["B9"] = len(modified)
    ws["B9"].fill = FILL_PARTIAL
    ws["A10"] = "Not modified (needs human / blocked)"
    ws["B10"] = len(skipped)
    ws["B10"].fill = FILL_DIFF
    ws["A11"] = "All APs (good + modified + not modified)"
    ws["B11"] = len(pool)
    ws["C11"] = "Catalog action list. 03 All APs also includes Visio-only rows."

    split = _03_ready_split(meta.get("compare_xlsx"))
    ws["A12"] = "03 Pending to modify in Visio"
    ws["B12"] = split.get("pending", "")
    ws["A13"] = "03 visio_fix_ready"
    ws["B13"] = split.get("ready", "")
    ws["A14"] = "03 visio_fix_ready, bucket is not Pending"
    ws["B14"] = split.get("ready_not_pending", "")
    ws["A15"] = "03 Pending, step 04 will not write"
    ws["B15"] = split.get("pending_not_ready", "")
    weak_skipped = sum(
        1
        for row in skipped
        if "port link weak" in str(row.get("skip_reason") or "").casefold()
    )
    ws["A16"] = "Not modified because the Visio port link is weak"
    ws["B16"] = weak_skipped

    ws["A18"] = "What to do next"
    ws["A18"].font = BOLD
    ws["A19"] = "1. Spot-check Modified in Visio."
    ws["A20"] = "2. Review Not modified for human decisions."
    ws["A21"] = "3. Run step 05 for spacing / incomplete labels / add-to-map / LLDP."

    ws["A23"] = "Notes"
    ws["A23"].font = BOLD
    for i, note in enumerate(meta.get("notes") or [], start=24):
        ws.cell(i, 1, note)
    ws.column_dimensions["A"].width = 88
    ws.column_dimensions["B"].width = 14

    _write_rows(
        wb.create_sheet("All APs"),
        "Every action row (filter action_bucket)",
        pool,
        SIMPLE_COLS,
    )
    _write_rows(
        wb.create_sheet("Good no change"),
        "Already OK — nothing written to Visio",
        good,
        SIMPLE_COLS,
    )
    _write_rows(
        wb.create_sheet("Modified in Visio"),
        "Successfully edited in work/CDN/Vn",
        modified,
        SIMPLE_COLS,
    )
    _write_rows(
        wb.create_sheet("Not modified"),
        "Blocked / unpaired / needs human",
        skipped,
        SIMPLE_COLS,
    )

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        from datetime import datetime

        alt = path.with_name(
            f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}"
        )
        wb.save(alt)
        return alt


def main(argv: list[str] | None = None) -> int:
    global _FILE_FILTER, _SITE_FILTERS, _SITE_EXCLUDES, _WITH_STANDARDIZE, _FIX_CATEGORIES, _COMPARE_XLSX_FOR_03

    from visio_site_scope import (
        peel_site_shorthand_flags,
        resolve_site_scope,
    )

    raw_argv = list(argv) if argv is not None else sys.argv[1:]
    argv_clean, site_shorthand, exclude_shorthand = peel_site_shorthand_flags(raw_argv)

    pre = argparse.ArgumentParser(add_help=False)
    pre.add_argument(
        "--file",
        default="",
        help="Limit Visio apply rows to one drawing (filename or path substring)",
    )
    pre.add_argument(
        "--site",
        action="append",
        default=[],
        metavar="CODE",
        help="Limit apply to site folder(s), e.g. SSP (repeatable). Or use --SSP shorthand.",
    )
    pre.add_argument(
        "--exclude",
        action="append",
        default=[],
        metavar="CODE",
        help="Skip site folder(s). Or use --no-SSP shorthand. Repeatable.",
    )
    pre.add_argument(
        "--all-sites",
        action="store_true",
        help="Apply all sites (default when no --site / --SSP / --no-SSP flags)",
    )
    pre.add_argument(
        "--with-standardize",
        action="store_true",
        help=(
            "Also standardize AP path separators (Site/Floor/.../APx-). "
            "Off by default — keeps runtime closer to the prior ~30 min step 04."
        ),
    )
    pre.add_argument(
        "--soft",
        action="store_true",
        help=(
            "Also apply soft Path A near-miss renames/ports. "
            "Phase 2 soft=true writes the 03 planned Visio text. "
            "Phase 2 soft=false leaves those rows for a person."
        ),
    )
    pre.add_argument(
        "--results-dir",
        default=str(RESULTS),
        help="Folder for 04 Actions / logs / compare (default: Results/)",
    )
    pre.add_argument(
        "--ap-name",
        action="store_true",
        help="Apply only AP name fixes flagged in 03 (visio_problem_types).",
    )
    pre.add_argument(
        "--ap-ip",
        action="store_true",
        help="Apply only IP fixes flagged in 03.",
    )
    pre.add_argument(
        "--ap-port",
        action="store_true",
        help="Apply only interface port fixes flagged in 03.",
    )
    pre.add_argument(
        "--path-separators",
        action="store_true",
        help="Apply only _ vs / path separator fixes flagged in 03.",
    )
    pre.add_argument(
        "--all",
        action="store_true",
        help="Apply all fix types flagged in 03: name, IP, port, path separators.",
    )
    pre_args, rest = pre.parse_known_args(argv_clean)

    _FILE_FILTER = (pre_args.file or "").strip()
    _SITE_FILTERS, _SITE_EXCLUDES = resolve_site_scope(
        list(pre_args.site or []) + site_shorthand,
        list(pre_args.exclude or []) + exclude_shorthand,
        all_sites=bool(pre_args.all_sites),
    )
    _WITH_STANDARDIZE = bool(pre_args.with_standardize)
    _FIX_CATEGORIES = set()
    if pre_args.all:
        pre_args.ap_name = True
        pre_args.ap_ip = True
        pre_args.ap_port = True
        pre_args.path_separators = True
    if pre_args.ap_name:
        _FIX_CATEGORIES.add("ap_name")
    if pre_args.ap_ip:
        _FIX_CATEGORIES.add("ap_ip")
    if pre_args.ap_port:
        _FIX_CATEGORIES.add("ap_port")
    if pre_args.path_separators or _WITH_STANDARDIZE:
        _FIX_CATEGORIES.add("path_separators")
    # Keep --soft in rest so apply_visio_core.main also sees it; set early for classify wrap.
    _SOFT = bool(pre_args.soft)
    if _SOFT and "--soft" not in rest:
        rest = ["--soft", *rest]
    results_dir = Path(pre_args.results_dir)
    results_dir.mkdir(parents=True, exist_ok=True)

    actions_xlsx = results_dir / "04_Visio_Update_Actions.xlsx"
    log_stem = results_dir / "04_Visio_Update_log"
    compare_xlsx = results_dir / "03_Catalog_vs_Visio_Compare.xlsx"
    _COMPARE_XLSX_FOR_03 = compare_xlsx
    # Prefer catalog/inventory already in Results; fall back to output/
    catalog = results_dir / "01_AP_Source_Catalog.xlsx"
    if not catalog.is_file():
        catalog = ROOT / "output" / "01_AP_Source_Catalog.xlsx"
    visio_xlsx = results_dir / "02a_Visio_Inventory.xlsx"
    if not visio_xlsx.is_file():
        visio_xlsx = ROOT / "output" / "02a_Visio_Inventory.xlsx"

    import apply_visio_core as av

    av._APPLY_SOFT = _SOFT
    orig_classify = av.classify_for_correct

    def _skip_msg(row: dict, note: str) -> dict:
        out = dict(row)
        out["will_edit_ap"] = False
        out["will_edit_port"] = False
        out["will_edit_ip"] = False
        prev = str(out.get("skip_reason") or "").strip()
        out["skip_reason"] = f"{prev}; {note}".strip("; ") if prev else note
        return out

    def _drain_apply(buckets: dict, note: str) -> dict:
        skipped = list(buckets.get("skipped") or [])
        for row in buckets.get("apply") or []:
            skipped.append(_skip_msg(row, note))
        buckets["apply"] = []
        buckets["skipped"] = skipped
        return buckets

    def _mask_apply_categories(buckets: dict, categories: set[str]) -> dict:
        """Keep a selected row, but write only the requested name/IP/port fields."""
        if not categories or "all" in categories:
            return buckets
        allow_name = bool(categories & {"ap_name", "path_separators"})
        allow_port = "ap_port" in categories
        allow_ip = "ap_ip" in categories
        kept: list[dict] = []
        skipped = list(buckets.get("skipped") or [])
        for row in buckets.get("apply") or []:
            out = dict(row)
            if not allow_name:
                out["will_edit_ap"] = False
            if not allow_port:
                out["will_edit_port"] = False
            if not allow_ip:
                out["will_edit_ip"] = False
            if out.get("will_edit_ap") or out.get("will_edit_port") or out.get("will_edit_ip"):
                kept.append(out)
            else:
                skipped.append(
                    _skip_msg(out, "selected Apply category has no remaining text edit")
                )
        buckets["apply"] = kept
        buckets["skipped"] = skipped
        return buckets

    def classify_wrapped(all_results, K):
        buckets = orig_classify(all_results, K)
        if _WITH_STANDARDIZE:
            buckets = merge_ap_standardize_buckets(K, buckets)
            buckets = av._filter_cross_vendor_applies(buckets)
        gate_path = getattr(av, "COMPARE_GATE_XLSX", None) or _COMPARE_XLSX_FOR_03
        if gate_path and not gate_path.is_file():
            from visio_fix_03 import resolve_03_gate_workbook

            gate_path = resolve_03_gate_workbook(results_dir) or gate_path
        if gate_path and gate_path.is_file():
            from visio_fix_03 import filter_buckets_by_03, load_03_fix_index

            fix_index = load_03_fix_index(gate_path)
            if _FIX_CATEGORIES:
                buckets = filter_buckets_by_03(buckets, fix_index, _FIX_CATEGORIES)
                buckets = _mask_apply_categories(buckets, _FIX_CATEGORIES)
            else:
                from visio_fix_03 import row_glued_ip_ready

                kept = []
                skipped = list(buckets.get("skipped") or [])
                for row in buckets.get("apply") or []:
                    if row.get("will_edit_ip") and row_glued_ip_ready(row, fix_index):
                        kept.append(row)
                    else:
                        skipped.append(
                            _skip_msg(
                                row,
                                "pass --ap-name / --ap-ip / --ap-port / --path-separators to apply",
                            )
                        )
                buckets["apply"] = kept
                buckets["skipped"] = skipped
        elif _FIX_CATEGORIES:
            buckets = _drain_apply(
                buckets, "missing 03 compare workbook for category apply"
            )
        else:
            buckets = _drain_apply(
                buckets,
                "pass --ap-name / --ap-ip / --ap-port / --path-separators to apply",
            )
        if _FILE_FILTER:
            buckets["apply"] = filter_apply_by_file(buckets["apply"], _FILE_FILTER)
        if _SITE_FILTERS or _SITE_EXCLUDES:
            buckets["apply"] = filter_apply_by_sites(
                buckets["apply"], _SITE_FILTERS, _SITE_EXCLUDES
            )
        return buckets

    av.classify_for_correct = classify_wrapped

    # Prefer Results paths for compare / actions / logs / inputs
    extra = list(rest)
    if "--skip-link" not in extra:
        extra = ["--skip-link", *extra]

    def _has(flag: str) -> bool:
        return any(a == flag or a.startswith(flag + "=") for a in extra)

    if not _has("--out-actions"):
        extra.extend(["--out-actions", str(actions_xlsx)])
    if not _has("--log-stem"):
        extra.extend(["--log-stem", str(log_stem)])
    if not _has("--out-compare"):
        extra.extend(["--out-compare", str(compare_xlsx)])
    if not _has("--final"):
        extra.extend(["--final", str(catalog)])
    if not _has("--visio-xlsx"):
        extra.extend(["--visio-xlsx", str(visio_xlsx)])
    if compare_xlsx.is_file() and not _has("--reuse-03"):
        extra.append("--reuse-03")
        print(f"  Reuse 03 workbook: {compare_xlsx.name} (skip second pairing)")
    # Same vendor-aware pairing as step 03 (02b confirmed Cisco/Huawei).
    vendor_xlsx = results_dir / "02b_Visio_AP_Vendor.xlsx"
    if not vendor_xlsx.is_file():
        vendor_xlsx = ROOT / "output" / "02b_Visio_AP_Vendor.xlsx"
    if vendor_xlsx.is_file() and not _has("--visio-vendor") and not _has(
        "--legacy-name-pair"
    ):
        extra.extend(["--visio-vendor", str(vendor_xlsx)])

    print("04.1 Update Visio (catalog AP + port; simple Actions Excel)")
    if vendor_xlsx.is_file() and not _has("--legacy-name-pair"):
        print(f"  Visio vendor: {vendor_xlsx.name} (vendor-aware pairing)")
    if _WITH_STANDARDIZE:
        print("  AP path standardize: ON (--with-standardize)")
    else:
        print("  AP path standardize: OFF (faster; prior step-04 style)")
    if _SOFT:
        print("  Soft Path A apply: ON (--soft); step 04 writes the 03 planned Visio text")
    else:
        print("  Soft Path A apply: OFF (review-only; pass --soft to write)")
    if _FILE_FILTER:
        print(f"  File filter: {_FILE_FILTER}")
    if _SITE_FILTERS and _SITE_EXCLUDES:
        print(
            "  Site filter: "
            + ", ".join(sorted(_SITE_FILTERS))
            + "; except "
            + ", ".join(sorted(_SITE_EXCLUDES))
        )
    elif _SITE_EXCLUDES:
        print(f"  Site filter: all except {', '.join(sorted(_SITE_EXCLUDES))}")
    elif _SITE_FILTERS:
        print(f"  Site filter: {', '.join(sorted(_SITE_FILTERS))}")
    else:
        print("  Site filter: all sites")
    if _FIX_CATEGORIES:
        print(f"  03 fix categories: {', '.join(sorted(_FIX_CATEGORIES))}")
    else:
        print("  03 fix categories: (none) — no Visio text writes unless you pass --ap-name etc.")
    gate_hint = getattr(av, "COMPARE_GATE_XLSX", None) or _COMPARE_XLSX_FOR_03
    print(f"  03 workbook gate: {gate_hint}")
    print(f"  Results dir: {results_dir}")

    # Patch KeepStyle Actions writer (module name used by apply_visio_core)
    orig_load = av._load_module

    def _load_module_patched(path, name):
        mod = orig_load(path, name)
        try:
            p = Path(path)
        except TypeError:
            p = Path(str(path))
        if p.name.lower() == "modify_logic.py" or name in {
            "correct_visio_keepstyle",
            "modify_logic",
        }:
            mod.write_actions_workbook = write_actions_workbook_simple
        return mod

    av._load_module = _load_module_patched

    try:
        return int(av.main(extra) or 0)
    finally:
        av.classify_for_correct = orig_classify
        av._load_module = orig_load
        av._APPLY_SOFT = False


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
