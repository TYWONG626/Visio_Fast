# -*- coding: utf-8 -*-
"""Controller status snapshots and day-over-day reachability diffs (Test)."""

from __future__ import annotations

import json
import re
import shutil
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import classify_reach_state, normalize_ip, normalize_mac  # noqa: E402

SCHEMA_V1 = "status_snapshot.v1"
SCHEMA_V2 = "status_snapshot.v2"
SCHEMA = SCHEMA_V2
NS_STATUS_CHANGED = "Controller status changed since last snapshot"

_VISIO_DATE_RE = re.compile(
    r"(?i)visio\s+(\d{1,2})-(\d{1,2})-(\d{4})"
)


def _s(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_date_arg(text: str) -> str:
    """Return YYYY-MM-DD from YYYY-MM-DD or D/M/YYYY or D-M-YYYY."""
    text = _s(text)
    if not text:
        return ""
    if re.match(r"^\d{4}-\d{2}-\d{2}$", text):
        return text
    for sep in ("/", "-", "."):
        if sep in text:
            parts = [p.strip() for p in text.split(sep)]
            if len(parts) == 3 and len(parts[0]) <= 2:
                d, m, y = int(parts[0]), int(parts[1]), int(parts[2])
                return f"{y:04d}-{m:02d}-{d:02d}"
            if len(parts) == 3 and len(parts[0]) == 4:
                return f"{int(parts[0]):04d}-{int(parts[1]):02d}-{int(parts[2]):02d}"
    return text


def parse_visio_date_from_folder(folder: Path | str) -> str:
    """Date-only from a folder name like ``Visio 1-11-2026``."""
    path = Path(folder)
    name = path.name
    m = _VISIO_DATE_RE.search(name)
    if not m:
        return ""
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return f"{y:04d}-{mo:02d}-{d:02d}"


def default_drawings_root(root: Path) -> Path:
    """Latest ``Visio D-M-YYYY`` bundle under ``drawings/`` (same rule as pipeline)."""
    drawings = root / "drawings"
    if not drawings.is_dir():
        return Path()
    lib = root / "lib"
    if str(lib) not in sys.path:
        sys.path.insert(0, str(lib))
    try:
        from visio_drawings_root import resolve_visio_drawings_folder

        folder, _note = resolve_visio_drawings_folder(drawings)
        return folder
    except (FileNotFoundError, ImportError):
        return Path()


def _fast_project_root(results_dir: Path) -> Path:
    probe = results_dir.resolve()
    for _ in range(8):
        if (probe / "run_full_pipeline.py").is_file():
            return probe
        if probe.parent == probe:
            break
        probe = probe.parent
    if results_dir.name.lower() == "results":
        return results_dir.parent
    return results_dir


def _migrate_status_snapshots_if_needed(legacy: Path, target: Path) -> None:
    if not legacy.is_dir():
        return
    if (target / "index.json").is_file():
        return
    if not (legacy / "index.json").is_file() and not any(legacy.iterdir()):
        return
    target.mkdir(parents=True, exist_ok=True)
    for item in legacy.iterdir():
        dest = target / item.name
        if dest.exists():
            continue
        if item.is_dir():
            shutil.copytree(item, dest)
        else:
            shutil.copy2(item, dest)


def snapshots_root(results_dir: Path) -> Path:
    """Day-over-day 05 report history under ``Fast/Record/status_snapshots``."""
    fast_root = _fast_project_root(results_dir)
    root = fast_root / "Record" / "status_snapshots"
    root.mkdir(parents=True, exist_ok=True)
    _migrate_status_snapshots_if_needed(results_dir / "status_snapshots", root)
    return root


def snapshot_run_day(run: dict | None) -> str:
    """Folder calendar day for an indexed run (``run_day``; legacy index uses ``controller_date``)."""
    if not run:
        return ""
    return _s(run.get("run_day")) or _s(run.get("controller_date"))


def _identity_key(ap_name: str, mac: str, trusted_ip: str) -> str:
    mac_n = normalize_mac(mac)
    if mac_n:
        return f"mac:{mac_n}"
    ip_n = normalize_ip(trusted_ip)
    name = _s(ap_name).casefold()
    if name and ip_n:
        return f"name:{name}|ip:{ip_n}"
    if name:
        return f"name:{name}"
    return ""


def _visio_row_label(row: dict) -> str:
    """Stable drawing label when catalog name is missing (Visio-only rows)."""
    return _s(
        row.get("Visio name after")
        or row.get("Visio name before")
        or row.get("Visio AP name")
    )


def _visio_row_ips(row: dict) -> tuple[str, str]:
    vb = normalize_ip(_s(row.get("Visio IP before")))
    va = normalize_ip(_s(row.get("Visio IP after")))
    return vb, va


def _reach_bucket(status: str) -> str:
    return classify_reach_state(status)


def _source_packet(
    *,
    present: bool,
    status_raw: str,
    neighbor_valid: bool,
    trusted_port: str,
) -> dict[str, Any]:
    return {
        "present": present,
        "status_raw": _s(status_raw),
        "reach": _reach_bucket(status_raw),
        "neighbor_valid": bool(neighbor_valid),
        "has_port": bool(_s(trusted_port)),
    }


def catalog_to_packets(cat: dict) -> dict[str, dict]:
    def yes(flag: str) -> bool:
        return _s(cat.get(flag)).lower() in {"yes", "y", "1", "true"}

    uplink = _s(cat.get("uplink_source")).upper()
    trusted_port = _s(cat.get("trusted_port"))
    dnac_nb = _s(cat.get("DNAC_neighbor_valid")).lower() in {"yes", "y", "1", "true"}
    lldp_nb = _s(cat.get("LLDP_neighbor_valid")).lower() in {"yes", "y", "1", "true"}
    return {
        "DNAC": _source_packet(
            present=yes("in_DNAC"),
            status_raw=_s(cat.get("DNAC_status") or cat.get("reachability")),
            neighbor_valid=dnac_nb or (uplink == "DNAC" and bool(trusted_port)),
            trusted_port=trusted_port if uplink == "DNAC" else "",
        ),
        "NCE": _source_packet(
            present=yes("in_NCE"),
            status_raw=_s(cat.get("NCE_status") or cat.get("reachability")),
            neighbor_valid=False,
            trusted_port="",
        ),
        "LLDP": _source_packet(
            present=yes("in_LLDP"),
            status_raw=_s(cat.get("LLDP_status")),
            neighbor_valid=lldp_nb or (uplink == "LLDP" and bool(trusted_port)),
            trusted_port=trusted_port if uplink == "LLDP" else "",
        ),
    }


def row_from_catalog(cat: dict) -> dict:
    return {
        "identity_key": _identity_key(
            _s(cat.get("ap_name")),
            _s(cat.get("mac") or cat.get("NCE_mac") or cat.get("DNAC_mac")),
            _s(cat.get("ip") or cat.get("trusted_ip") or cat.get("NCE_ip")),
        ),
        "ap_name": _s(cat.get("ap_name")),
        "trusted_ip": normalize_ip(
            _s(cat.get("trusted_ip") or cat.get("ip") or cat.get("NCE_ip"))
        ),
        "dnac_ip": normalize_ip(_s(cat.get("DNAC_ip") or cat.get("dnac_ip"))),
        "nce_ip": normalize_ip(_s(cat.get("NCE_ip") or cat.get("nce_ip"))),
        "lldp_ip": normalize_ip(_s(cat.get("LLDP_ip") or cat.get("lldp_ip"))),
        "sources": catalog_to_packets(cat),
    }


def build_snapshot_records(catalog_rows: list[dict]) -> dict[str, dict]:
    out: dict[str, dict] = {}
    for cat in catalog_rows:
        if not _s(cat.get("ap_name")):
            continue
        rec = row_from_catalog(cat)
        key = rec.get("identity_key")
        if key:
            out[key] = rec
    return out


def report_row_identity_key(row: dict) -> str:
    """Match key for prior 05 snapshots (catalog, then Visio-only drawing identity)."""
    key = _identity_key(
        _s(row.get("Catalog AP name")),
        _s(row.get("MAC")),
        _s(row.get("Trusted IP") or row.get("IP")),
    )
    if key:
        return key
    visio = _visio_row_label(row)
    if not visio:
        return ""
    visio_fold = visio.casefold()
    trusted = normalize_ip(_s(row.get("Trusted IP") or row.get("IP")))
    vb, va = _visio_row_ips(row)
    visio_ip = va or vb or trusted
    if visio_ip:
        return f"visio:{visio_fold}|ip:{visio_ip}"
    return f"visio:{visio_fold}"


def _norm_codes(codes) -> tuple[str, ...]:
    out = sorted({_s(c) for c in (codes or []) if _s(c)})
    return tuple(out)


DIFF_VS_PRIOR_SCHEMA = "narrow_v1"

# **Diff vs previous** / snapshot ``report_records``: name, port, IP, MAC, status only.
_DIFF_VS_PRIOR_FIELDS = (
    "catalog_ap_name",
    "visio_name_before",
    "visio_name_after",
    "port_before",
    "port_after",
    "neighbor_port",
    "trusted_ip",
    "dnac_ip",
    "nce_ip",
    "lldp_ip",
    "visio_ip_before",
    "visio_ip_after",
    "mac",
    "controller_status",
    "controller_conflict",
)

_NARROW_DIFF_LABELS: dict[str, str] = {
    "catalog_ap_name": "Catalog AP name",
    "visio_name_before": "Visio name before",
    "visio_name_after": "Visio name after",
    "port_before": "Interface port before",
    "port_after": "Interface port after",
    "neighbor_port": "Neighbor port",
    "trusted_ip": "Trusted IP",
    "dnac_ip": "DNAC IP",
    "nce_ip": "NCE IP",
    "lldp_ip": "LLDP IP",
    "visio_ip_before": "Visio IP before",
    "visio_ip_after": "Visio IP after",
    "mac": "MAC",
    "controller_status": "Controller status",
    "controller_conflict": "Controller status conflict",
}

_OPTIONAL_NARROW_IP_FIELDS = frozenset(
    {"dnac_ip", "nce_ip", "lldp_ip", "visio_ip_before", "visio_ip_after"}
)


def diff_vs_prior_fingerprint(row: dict) -> dict[str, Any]:
    """Per-AP fields stored for **Diff vs previous** (current vs latest prior 05)."""
    return {
        "diff_schema": DIFF_VS_PRIOR_SCHEMA,
        "identity_key": report_row_identity_key(row),
        "catalog_ap_name": _s(row.get("Catalog AP name")),
        "visio_name_before": _s(row.get("Visio name before")),
        "visio_name_after": _s(row.get("Visio name after")),
        "port_before": _s(row.get("Interface port before")),
        "port_after": _s(row.get("Interface port after")),
        "neighbor_port": _s(row.get("Neighbor port")),
        "trusted_ip": normalize_ip(_s(row.get("Trusted IP") or row.get("IP"))),
        "dnac_ip": normalize_ip(_s(row.get("DNAC IP"))),
        "nce_ip": normalize_ip(_s(row.get("NCE IP"))),
        "lldp_ip": normalize_ip(_s(row.get("LLDP IP"))),
        "visio_ip_before": normalize_ip(_s(row.get("Visio IP before"))),
        "visio_ip_after": normalize_ip(_s(row.get("Visio IP after"))),
        "mac": normalize_mac(_s(row.get("MAC"))),
        "controller_status": _s(row.get("Controller status")),
        "controller_conflict": _s(row.get("Controller status conflict")),
    }


def report_fingerprint(row: dict) -> dict[str, Any]:
    """Legacy full fingerprint (older snapshots / internal); prefer ``diff_vs_prior_fingerprint``."""
    return {
        "identity_key": report_row_identity_key(row),
        "status": _s(row.get("Status")),
        "next_step": _s(row.get("Next step")),
        "needs": bool(row.get("_needs")),
        "controller_status": _s(row.get("Controller status")),
        "controller_conflict": _s(row.get("Controller status conflict")),
        "trusted_ip": _s(row.get("Trusted IP") or row.get("IP")),
        "mac": normalize_mac(_s(row.get("MAC"))),
        "visio_name_before": _s(row.get("Visio name before")),
        "visio_name_after": _s(row.get("Visio name after")),
        "port_before": _s(row.get("Interface port before")),
        "port_after": _s(row.get("Interface port after")),
        "problems_detected": _s(row.get("Problems detected")),
        "shared_ip_with": _s(row.get("Shared IP with")),
        "where": _s(row.get("Where this AP is")),
        "issue_codes": list(_norm_codes(row.get("_issue_codes"))),
        "confidence": _s(row.get("Confidence")),
        "status_vs_previous": _s(row.get("Status vs previous")),
        "status_change_detail": _s(row.get("Status change detail")),
        "diff_vs_previous": _s(row.get("Diff vs previous")),
    }


def build_report_fingerprints(report_rows: list[dict]) -> dict[str, dict]:
    out: dict[str, dict] = {}
    for row in report_rows:
        fp = diff_vs_prior_fingerprint(row)
        key = _s(fp.get("identity_key"))
        if not key:
            continue
        out[key] = fp
        visio = _visio_row_label(row).casefold()
        if visio and key.startswith("visio:"):
            alias = f"visio:{visio}"
            if alias != key and alias not in out:
                out[alias] = fp
    return out


_LEGACY_WIDE_FP_FIELDS = frozenset(
    {
        "visio_name_before",
        "visio_name_after",
        "port_before",
        "port_after",
        "trusted_ip",
        "mac",
        "controller_status",
        "controller_conflict",
    }
)


def _coerce_prev_narrow_fp(fp: dict) -> dict:
    if _s(fp.get("diff_schema")) == DIFF_VS_PRIOR_SCHEMA:
        return fp
    trusted = fp.get("trusted_ip")
    out = {
        "_coerced_from_wide": True,
        "visio_name_before": _s(fp.get("visio_name_before")),
        "visio_name_after": _s(fp.get("visio_name_after")),
        "port_before": _s(fp.get("port_before")),
        "port_after": _s(fp.get("port_after")),
        "trusted_ip": normalize_ip(_s(trusted)),
        "mac": normalize_mac(_s(fp.get("mac"))),
        "controller_status": _s(fp.get("controller_status")),
        "controller_conflict": _s(fp.get("controller_conflict")),
    }
    if _s(fp.get("catalog_ap_name")):
        out["catalog_ap_name"] = _s(fp.get("catalog_ap_name"))
    for optional in _OPTIONAL_NARROW_IP_FIELDS:
        if optional in fp:
            out[optional] = _s(fp.get(optional))
    if _s(fp.get("neighbor_port")):
        out["neighbor_port"] = _s(fp.get("neighbor_port"))
    return out


def _visio_labels_match(prev: dict, row: dict) -> bool:
    visio = _visio_row_label(row).casefold()
    if not visio:
        return False
    for field in ("visio_name_before", "visio_name_after"):
        if _s(prev.get(field)).casefold() == visio:
            return True
    return False


def lookup_prior_report_fp(
    baseline_report: dict[str, dict], row: dict
) -> dict | None:
    """Prior fingerprint for this row (primary key, Visio alias, legacy name match)."""
    baseline_report = baseline_report or {}
    key = report_row_identity_key(row)
    if key:
        hit = baseline_report.get(key)
        if hit:
            return hit
        visio = _visio_row_label(row).casefold()
        if visio:
            for alias in (
                f"visio:{visio}",
                f"name:{visio}",
            ):
                hit = baseline_report.get(alias)
                if hit:
                    return hit
    visio = _visio_row_label(row).casefold()
    if not visio:
        return None
    for fp in baseline_report.values():
        if _visio_labels_match(fp, row):
            return fp
    return None


def _normalize_narrow_field(field: str, value) -> str:
    text = _s(value)
    if field == "mac":
        return normalize_mac(text)
    if field in _OPTIONAL_NARROW_IP_FIELDS or field == "trusted_ip":
        return normalize_ip(text)
    return text


def _narrow_delta(prev: dict, cur: dict) -> list[str]:
    """Changed narrow fields; skip fields the prior snapshot never stored."""
    changed: list[str] = []
    coerced = bool(prev.get("_coerced_from_wide"))
    native_narrow = _s(prev.get("diff_schema")) == DIFF_VS_PRIOR_SCHEMA
    for field in _DIFF_VS_PRIOR_FIELDS:
        if coerced:
            if field not in prev and field not in _LEGACY_WIDE_FP_FIELDS:
                continue
        elif not native_narrow and field not in prev:
            continue
        if (
            native_narrow
            and field in _OPTIONAL_NARROW_IP_FIELDS
            and field not in prev
            and field not in cur
        ):
            continue
        if field not in prev and field not in cur:
            continue
        pv = _normalize_narrow_field(field, prev.get(field, ""))
        cv = _normalize_narrow_field(field, cur.get(field, ""))
        if pv != cv:
            changed.append(field)
    return changed


def _format_narrow_diff_detail(
    prev: dict, cur: dict, fields: list[str]
) -> str:
    parts: list[str] = []
    for field in fields:
        label = _NARROW_DIFF_LABELS.get(field, field)
        pb = _s(prev.get(field)) or "(blank)"
        ca = _s(cur.get(field)) or "(blank)"
        parts.append(f"{label}: {pb} → {ca}")
    return "; ".join(parts)


_FINGERPRINT_FIELDS = (
    "status",
    "next_step",
    "needs",
    "controller_status",
    "controller_conflict",
    "trusted_ip",
    "mac",
    "visio_name_before",
    "visio_name_after",
    "port_before",
    "port_after",
    "problems_detected",
    "shared_ip_with",
    "where",
    "issue_codes",
    "confidence",
    "status_vs_previous",
    "status_change_detail",
    "diff_vs_previous",
)

# Report-diff only — ignore prior-run workflow artifacts and self-referential columns.
_REPORT_DIFF_META_FIELDS = frozenset(
    {
        "confidence",
        "problems_detected",
        "status_vs_previous",
        "status_change_detail",
        "diff_vs_previous",
    }
)

_REPORT_DIFF_DEVICE_FIELDS = frozenset(
    {
        "controller_status",
        "controller_conflict",
        "trusted_ip",
        "mac",
        "visio_name_before",
        "visio_name_after",
        "port_before",
        "port_after",
        "shared_ip_with",
        "where",
    }
)


def _issue_code_ignorable_for_diff(code: str) -> bool:
    folded = _s(code).casefold()
    if not folded:
        return True
    if "substantive change vs prior" in folded:
        return True
    if "contradicts prior" in folded:
        return True
    if folded.startswith("review prior 05"):
        return True
    return False


def _filter_issue_codes_for_diff(codes) -> tuple[str, ...]:
    out = sorted(
        {_s(c) for c in (codes or []) if _s(c) and not _issue_code_ignorable_for_diff(c)}
    )
    return tuple(out)


def _needs_regression_vs_prior(prev: dict, cur: dict) -> bool:
    return bool(cur.get("needs")) and not bool(prev.get("needs"))


def _material_report_fingerprint_delta(prev: dict, cur: dict) -> list[str]:
    """Fields that should count as a real device/workflow regression vs prior 05."""
    delta = _fingerprint_delta(prev, cur)
    if not delta:
        return []

    material: list[str] = []
    for field in delta:
        if field in _REPORT_DIFF_META_FIELDS:
            continue
        if field in _REPORT_DIFF_DEVICE_FIELDS:
            material.append(field)
            continue
        if field == "needs":
            if _needs_regression_vs_prior(prev, cur):
                material.append(field)
            continue
        if field == "issue_codes":
            if _filter_issue_codes_for_diff(prev.get("issue_codes")) != _filter_issue_codes_for_diff(
                cur.get("issue_codes")
            ):
                if cur.get("needs") or _needs_regression_vs_prior(prev, cur):
                    material.append(field)
            continue
        if field in {"status", "next_step"}:
            if _needs_regression_vs_prior(prev, cur):
                material.append(field)
            continue
    return material

_EXCEL_FIELD_LABELS: dict[str, str] = {
    "status": "Status",
    "next_step": "Next step",
    "needs": "Needs a person",
    "controller_status": "Controller status",
    "controller_conflict": "Controller status conflict",
    "trusted_ip": "Trusted IP",
    "mac": "MAC",
    "visio_name_before": "Visio name before",
    "visio_name_after": "Visio name after",
    "port_before": "Interface port before",
    "port_after": "Interface port after",
    "problems_detected": "Problems detected",
    "shared_ip_with": "Shared IP with",
    "where": "Where this AP is",
    "issue_codes": "Issue codes",
    "confidence": "Confidence",
    "status_vs_previous": "Status vs previous",
    "status_change_detail": "Status change detail",
    "diff_vs_previous": "Diff vs previous",
}


def _fingerprint_delta(prev: dict, cur: dict) -> list[str]:
    changed: list[str] = []
    for field in _FINGERPRINT_FIELDS:
        if (prev.get(field) if field != "issue_codes" else tuple(prev.get(field) or [])) != (
            cur.get(field) if field != "issue_codes" else tuple(cur.get(field) or [])
        ):
            changed.append(field)
    return changed


def _finished_status(status: str) -> bool:
    s = _s(status).casefold()
    return s.startswith("finished")


def classify_report_diff(prev: dict | None, row: dict) -> tuple[str, str]:
    """Return (Diff vs previous, detail) — name, port, IP, MAC, status only vs prior run."""
    if not prev:
        label = _visio_row_label(row) or _s(row.get("Catalog AP name"))
        hint = f" ({label})" if label else ""
        return "New row", f"No matching AP in prior 05 snapshot{hint}"

    prev_n = _coerce_prev_narrow_fp(prev)
    cur_n = diff_vs_prior_fingerprint(row)
    delta = _narrow_delta(prev_n, cur_n)
    if not delta:
        return "No change", ""

    detail = _format_narrow_diff_detail(prev_n, cur_n, delta)
    return "Changed", detail


def format_compared_to_snapshot(baseline_meta: dict) -> str:
    if not baseline_meta:
        return "(no prior snapshot)"
    return prior_05_1_run_display(baseline_meta)


def apply_report_diff_to_rows(
    rows: list[dict],
    baseline_report: dict[str, dict] | None,
    baseline_meta: dict,
    *,
    report_run_at: str,
    stale_warning: str,
) -> dict[str, int]:
    """Report-level diff vs baseline snapshot (v2 fingerprints). Returns counts by class."""
    baseline_report = baseline_report or {}
    counts: dict[str, int] = {}

    if not baseline_meta:
        for row in rows:
            row["Report run at"] = report_run_at
            row["Compared to snapshot"] = "(no prior snapshot)"
            row["Stale source warning"] = stale_warning
            row["Diff vs previous"] = "--"
            row["Diff vs previous detail"] = ""
        return counts

    compared = format_compared_to_snapshot(baseline_meta)
    if not baseline_report:
        for row in rows:
            row["Report run at"] = report_run_at
            row["Compared to snapshot"] = compared
            row["Stale source warning"] = stale_warning
            row["Diff vs previous"] = "No report baseline"
            row["Diff vs previous detail"] = (
                "Prior snapshot has reachability only (v1); run 05 once to seed v2"
            )
        counts["No report baseline"] = len(rows)
        return counts

    for row in rows:
        row["Report run at"] = report_run_at
        row["Compared to snapshot"] = compared
        row["Stale source warning"] = stale_warning
        row["Diff vs previous"] = ""
        row["Diff vs previous detail"] = ""

        prev = lookup_prior_report_fp(baseline_report, row)
        diff, detail = classify_report_diff(prev, row)
        row["Diff vs previous"] = diff
        row["Diff vs previous detail"] = detail
        counts[diff] = counts.get(diff, 0) + 1

        if diff == "Changed" and _s(row.get("Shared IP with")):
            codes = list(row.get("_issue_codes") or [])
            tag = "Needs a person — shared IP; row changed vs prior 05"
            if tag not in codes:
                codes.append(tag)
            row["_issue_codes"] = codes
            if not row.get("_needs"):
                row["_needs"] = True
                row["Still needs a person"] = "Yes"
                if not _s(row.get("Status")).startswith("Needs"):
                    row["Status"] = "Needs a person"
    return counts


def prior_05_1_run_label(meta: dict) -> str:
    """Short handle like ``V2--101048`` for Excel compare text."""
    ver = _s(meta.get("cdn_version"))
    stamp = _s(meta.get("run_stamp"))
    hhmm = stamp.split("_")[-1] if "_" in stamp else ""
    if ver and hhmm:
        return f"{ver}--{hhmm}"
    rel = _s(meta.get("path")).replace("\\", "/")
    if rel:
        stem = Path(rel).stem
        if stem:
            return stem
    return ver or stamp or "prior"


def prior_05_1_run_display(meta: dict) -> str:
    day = snapshot_run_day(meta)
    label = prior_05_1_run_label(meta)
    return f"{day} · {label}" if day else label


def _resolve_snapshot_json(picked: dict, snap_root: Path) -> Path:
    rel = _s(picked.get("path")).replace("\\", "/")
    candidates: list[Path] = []
    if rel:
        candidates.append(snap_root / rel)
        candidates.append(snap_root / Path(rel).name)
    stem = Path(rel).name if rel else ""
    run_day = snapshot_run_day(picked)
    if stem and run_day:
        candidates.append(snap_root / run_day / stem)
    for p in candidates:
        if p.is_file():
            return p
    return candidates[0] if candidates else Path()


def _resolve_snapshot_xlsx(picked: dict, snap_root: Path, json_path: Path) -> Path:
    xlsx_rel = _s(picked.get("report_xlsx")).replace("\\", "/")
    candidates: list[Path] = []
    if xlsx_rel:
        candidates.append(snap_root / xlsx_rel)
        candidates.append(snap_root / Path(xlsx_rel).name)
    run_day = snapshot_run_day(picked)
    stem = Path(xlsx_rel or json_path.name).stem if (xlsx_rel or json_path.name) else ""
    if stem and run_day:
        candidates.append(snap_root / run_day / f"{stem}.xlsx")
    if json_path.is_file():
        candidates.append(json_path.with_suffix(".xlsx"))
    for p in candidates:
        if p.is_file():
            return p
    return Path()


def load_latest_prior_snapshot(
    results_dir: Path,
) -> tuple[dict[str, dict], dict[str, dict], dict]:
    """Latest indexed snapshot before this run (catalog + report fingerprints).

    Same source as **Prior 05 run** / **Compared to snapshot** after the policy
    change: nearest archived run in ``index.json``, not previous calendar day only.
  """
    snap_root = snapshots_root(results_dir)
    runs = load_index(snap_root)
    if not runs:
        return {}, {}, {}
    picked = runs[-1]
    json_path = _resolve_snapshot_json(picked, snap_root)
    catalog_recs: dict[str, dict] = {}
    report_recs: dict[str, dict] = {}
    if json_path.is_file():
        try:
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            catalog_recs = dict(payload.get("records") or {})
            report_recs = dict(payload.get("report_records") or {})
        except (json.JSONDecodeError, OSError):
            catalog_recs = {}
            report_recs = {}
    xlsx_path = _resolve_snapshot_xlsx(picked, snap_root, json_path)
    if not report_recs and xlsx_path.is_file():
        report_recs = load_report_records_from_xlsx(xlsx_path)
    elif report_recs and xlsx_path.is_file():
        report_recs = _merge_report_records_from_xlsx(report_recs, xlsx_path)
    return catalog_recs, report_recs, picked


def load_latest_prior_report_run(
    results_dir: Path,
) -> tuple[dict[str, dict], dict]:
    """Most recent indexed 05 snapshot before this run (any calendar day)."""
    _catalog, report_recs, picked = load_latest_prior_snapshot(results_dir)
    return report_recs, picked


def load_report_records_from_xlsx(xlsx_path: Path) -> dict[str, dict]:
    """Build fingerprints from a saved 05 ``All APs`` sheet."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        return {}
    if not xlsx_path.is_file():
        return {}
    try:
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    except OSError:
        return {}
    if "All APs" not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb["All APs"]
    rows = ws.iter_rows(min_row=1, values_only=True)
    header = [ _s(c) for c in next(rows, []) ]
    if not header:
        wb.close()
        return {}
    idx = {name: i for i, name in enumerate(header) if name}

    def cell(row, name: str) -> str:
        i = idx.get(name)
        if i is None or i >= len(row):
            return ""
        return _s(row[i])

    pseudo_rows: list[dict] = []
    for row in rows:
        if not row:
            continue
        pseudo_rows.append(
            {
                "Catalog AP name": cell(row, "Catalog AP name"),
                "MAC": cell(row, "MAC"),
                "Trusted IP": cell(row, "Trusted IP") or cell(row, "IP after") or cell(row, "IP"),
                "IP": cell(row, "IP") or cell(row, "IP after"),
                "DNAC IP": cell(row, "DNAC IP"),
                "NCE IP": cell(row, "NCE IP"),
                "LLDP IP": cell(row, "LLDP IP"),
                "Visio IP before": cell(row, "Visio IP before") or cell(row, "IP before"),
                "Visio IP after": cell(row, "Visio IP after") or cell(row, "IP after"),
                "Neighbor port": cell(row, "Neighbor port"),
                "Controller status": cell(row, "Controller status"),
                "Controller status conflict": cell(row, "Controller status conflict"),
                "Visio name before": cell(row, "Visio name before"),
                "Visio name after": cell(row, "Visio name after"),
                "Interface port before": cell(row, "Interface port before") or cell(row, "Port before"),
                "Interface port after": cell(row, "Interface port after") or cell(row, "Port after"),
            }
        )
    wb.close()
    return build_report_fingerprints(pseudo_rows)


def _merge_report_records_from_xlsx(
    report_recs: dict[str, dict], xlsx_path: Path
) -> dict[str, dict]:
    """Add rows present in archived Excel but missing from JSON (e.g. legacy Visio-only)."""
    merged = dict(report_recs or {})
    from_xlsx = load_report_records_from_xlsx(xlsx_path)
    for key, fp in from_xlsx.items():
        if key not in merged:
            merged[key] = fp
        else:
            cur = merged[key]
            if not _s(cur.get("visio_name_before")) and _s(fp.get("visio_name_before")):
                merged[key] = fp
    return merged


def _human_changed_fields(delta: list[str]) -> str:
    labels: list[str] = []
    for field in delta:
        if field == "needs":
            labels.append("Needs a person flag")
            continue
        if field == "issue_codes":
            labels.append("Issue codes")
            continue
        labels.append(_EXCEL_FIELD_LABELS.get(field, field.replace("_", " ").title()))
    return ", ".join(labels)


def format_change_vs_prior_05_1(
    prev: dict | None, row: dict, *, prior_ref: str
) -> tuple[str, str]:
    """Return (summary, detail) for ``Change vs prior 05`` column."""
    if not prev:
        return (
            f"New row compared with {prior_ref}",
            "No matching identity in the prior 05 report",
        )
    prev_n = _coerce_prev_narrow_fp(prev)
    cur_n = diff_vs_prior_fingerprint(row)
    delta = _narrow_delta(prev_n, cur_n)
    if not delta:
        return "No change", ""
    detail = _format_narrow_diff_detail(prev_n, cur_n, delta)
    return f"Changed compared with {prior_ref}", detail


def apply_change_vs_prior_05_1(
    rows: list[dict],
    prior_report: dict[str, dict] | None,
    prior_meta: dict,
) -> dict[str, int]:
    """Compare to the latest prior indexed 05 run (Excel snapshot)."""
    counts: dict[str, int] = {}
    prior_report = prior_report or {}
    if not prior_meta:
        for row in rows:
            row["Prior 05 run"] = "--"
            row["Change vs prior 05"] = "--"
            row["Change vs prior 05 detail"] = ""
        return counts

    prior_ref = f"05 {prior_05_1_run_label(prior_meta)}"
    prior_disp = prior_05_1_run_display(prior_meta)
    for row in rows:
        row["Prior 05 run"] = prior_disp
        prev = lookup_prior_report_fp(prior_report, row)
        summary, detail = format_change_vs_prior_05_1(
            prev, row, prior_ref=prior_ref
        )
        row["Change vs prior 05"] = summary
        row["Change vs prior 05 detail"] = detail
        bucket = "No change" if summary == "No change" else "Changed"
        if summary.startswith("New row"):
            bucket = "New row"
        counts[bucket] = counts.get(bucket, 0) + 1
    return counts


def _neighbor_only_change(prev: dict, cur: dict) -> bool:
    if prev.get("reach") != cur.get("reach"):
        return False
    if _s(prev.get("status_raw")).casefold() != _s(cur.get("status_raw")).casefold():
        if prev.get("reach") == cur.get("reach") and prev.get("reach") != "unknown":
            return False
    return (
        prev.get("neighbor_valid") != cur.get("neighbor_valid")
        or prev.get("has_port") != cur.get("has_port")
    )


def diff_sources(
    prev_sources: dict[str, dict], cur_sources: dict[str, dict]
) -> list[dict]:
    changes: list[dict] = []
    for src in ("DNAC", "NCE", "LLDP"):
        prev = prev_sources.get(src) or {}
        cur = cur_sources.get(src) or {}
        if not cur.get("present") or not prev.get("present"):
            continue
        if _neighbor_only_change(prev, cur):
            continue
        prev_r, cur_r = prev.get("reach"), cur.get("reach")
        prev_t, cur_t = _s(prev.get("status_raw")), _s(cur.get("status_raw"))
        if prev_r == cur_r and prev_t.casefold() == cur_t.casefold():
            continue
        if prev_r == cur_r == "unknown" and prev_t == cur_t:
            continue
        label_before = prev_t or prev_r or "(blank)"
        label_after = cur_t or cur_r or "(blank)"
        changes.append(
            {
                "source": src,
                "before": label_before,
                "after": label_after,
                "before_reach": prev_r,
                "after_reach": cur_r,
            }
        )
    return changes


def format_change_summary(changes: list[dict], baseline_date: str) -> tuple[str, str]:
    if not changes:
        return "", ""
    parts = []
    for ch in changes:
        parts.append(f"{ch['source']}: {ch['before']} → {ch['after']}")
    detail = "; ".join(parts)
    since = f" (baseline {baseline_date})" if baseline_date else ""
    summary = f"Changed since last snapshot{since}"
    return summary, detail


def format_catalog_vs_prior_run(
    prior_rec: dict | None, cur_rec: dict | None
) -> tuple[str, str]:
    """Human-readable DNAC/NCE/LLDP + name + IP diff vs prior 05 catalog snapshot."""
    if not prior_rec and not cur_rec:
        return "--", ""
    if not prior_rec:
        return "New vs prior run — not in prior catalog snapshot", ""
    if not cur_rec:
        return "Removed vs prior run — not in current catalog", ""

    parts: list[str] = []
    prev_name = _s(prior_rec.get("ap_name"))
    cur_name = _s(cur_rec.get("ap_name"))
    if prev_name and cur_name and prev_name != cur_name:
        parts.append(f"AP name differs: {prev_name} → {cur_name}")

    for label, key in (
        ("Trusted IP", "trusted_ip"),
        ("DNAC IP", "dnac_ip"),
        ("NCE IP", "nce_ip"),
        ("LLDP IP", "lldp_ip"),
    ):
        if key not in prior_rec:
            continue
        pv = _s(prior_rec.get(key))
        cv = _s(cur_rec.get(key))
        if pv and cv and pv != cv:
            parts.append(f"{label} differs: {pv} → {cv}")
        elif pv and not cv:
            parts.append(f"{label} differs: {pv} → (blank)")
        elif cv and not pv:
            parts.append(f"{label} differs: (blank) → {cv}")

    for ch in diff_sources(
        prior_rec.get("sources") or {},
        cur_rec.get("sources") or {},
    ):
        src = ch["source"]
        parts.append(
            f"{src} status differs: {ch['before']} → {ch['after']}"
        )

    if not parts:
        return "No catalog change vs prior run", ""
    summary = "Catalog changed vs prior run"
    return summary, "; ".join(parts)


def apply_catalog_vs_prior_05_1(
    rows: list[dict],
    catalog_rows: list[dict],
    prior_catalog: dict[str, dict] | None,
    prior_meta: dict,
) -> dict[str, int]:
    """Set **Catalog vs prior 05** from prior snapshot catalog records."""
    prior_catalog = prior_catalog or {}
    counts: dict[str, int] = {}
    index = _catalog_index(catalog_rows)
    if not prior_meta:
        for row in rows:
            row["Catalog vs prior 05"] = "--"
            row["Catalog vs prior 05 detail"] = ""
        return counts

    for row in rows:
        cat = _match_catalog(row, index)
        cur_rec = row_from_catalog(cat) if cat else None
        key = (
            (cur_rec or {}).get("identity_key")
            or report_row_identity_key(row)
        )
        prior_rec = prior_catalog.get(key) if key else None
        if not prior_rec and key:
            for pk, pr in prior_catalog.items():
                if _s(pr.get("ap_name")) == _s(row.get("Catalog AP name")):
                    prior_rec = pr
                    break
        summary, detail = format_catalog_vs_prior_run(prior_rec, cur_rec)
        row["Catalog vs prior 05"] = summary or "--"
        row["Catalog vs prior 05 detail"] = detail
        bucket = (
            "No change"
            if summary == "No catalog change vs prior run"
            else "Changed"
            if summary
            else "--"
        )
        if summary.startswith("New vs"):
            bucket = "New"
        counts[bucket] = counts.get(bucket, 0) + 1
    return counts


_REOPEN_SUBSTANTIVE_FP_FIELDS = frozenset(
    {
        "trusted_ip",
        "mac",
        "controller_status",
        "controller_conflict",
        "port_before",
        "port_after",
        "visio_name_before",
        "visio_name_after",
        "shared_ip_with",
        "where",
    }
)


def report_row_has_substantive_device_change(
    prev_fp: dict | None, row: dict
) -> bool:
    if not prev_fp:
        return False
    prev_n = _coerce_prev_narrow_fp(prev_fp)
    cur_n = diff_vs_prior_fingerprint(row)
    return bool(_narrow_delta(prev_n, cur_n))


def catalog_vs_prior_is_substantive(row: dict) -> bool:
    summary = _s(row.get("Catalog vs prior 05"))
    if summary in {
        "",
        "--",
        "No catalog change vs prior run",
    }:
        return False
    if summary.startswith("New vs prior"):
        return False
    return bool(_s(row.get("Catalog vs prior 05 detail")))


def prior_report_diff_is_material(prev: dict | None, row: dict) -> bool:
    """True when prior 05 comparison should lower confidence or block closing."""
    if not prev:
        return False
    if catalog_vs_prior_is_substantive(row):
        return True
    return report_row_has_substantive_device_change(prev, row)


def refine_substantive_diff_after_catalog(
    rows: list[dict],
    prior_report: dict[str, dict] | None,
) -> int:
    """No-op: narrow **Diff vs previous** no longer uses workflow downgrade."""
    return 0


def format_next_step(changes: list[dict]) -> str:
    if not changes:
        return ""
    bits = [f"{c['source']}: {c['before']} → {c['after']}" for c in changes[:3]]
    extra = f" (+{len(changes) - 3} more)" if len(changes) > 3 else ""
    return f"{NS_STATUS_CHANGED} — {'; '.join(bits)}{extra}"


def _substantive_change(changes: list[dict]) -> bool:
    for ch in changes:
        br, ar = ch.get("before_reach"), ch.get("after_reach")
        if br != ar and "unknown" not in (br, ar):
            if {br, ar} & {"up", "down"}:
                return True
        if br == ar and _s(ch.get("before")) != _s(ch.get("after")):
            if br in {"up", "down"}:
                return True
    return False


def load_index(snap_root: Path) -> list[dict]:
    index_path = snap_root / "index.json"
    if not index_path.is_file():
        return []
    try:
        data = json.loads(index_path.read_text(encoding="utf-8"))
        return list(data.get("runs") or [])
    except (json.JSONDecodeError, OSError):
        return []


def save_index(snap_root: Path, runs: list[dict]) -> None:
    snap_root.mkdir(parents=True, exist_ok=True)
    (snap_root / "index.json").write_text(
        json.dumps({"schema": "status_snapshot_index.v1", "runs": runs}, indent=2),
        encoding="utf-8",
    )


def load_baseline_snapshot(
    results_dir: Path, run_date: str
) -> tuple[dict[str, dict] | None, dict[str, dict], dict]:
    """Previous calendar day (latest run), else newest older snapshot.

    ``run_date`` is this 05 run’s calendar day (wall clock), not controller export day.
    Returns (catalog ``records``, ``report_records``, index meta for that run).
    v1 snapshots have empty ``report_records``.
    """
    snap_root = snapshots_root(results_dir)
    runs = load_index(snap_root)
    if not runs:
        return None, {}, {}

    cur = parse_date_arg(run_date) or datetime.now().strftime("%Y-%m-%d")
    try:
        cur_d = datetime.strptime(cur, "%Y-%m-%d").date()
    except ValueError:
        cur_d = datetime.now().date()

    prev_day = (cur_d - timedelta(days=1)).isoformat()
    picked = None
    for run in reversed(runs):
        rd = snapshot_run_day(run)
        if rd == prev_day:
            picked = run
            break
    if not picked:
        for run in reversed(runs):
            rd = snapshot_run_day(run)
            if rd and rd < cur:
                picked = run
                break
    if not picked:
        return None, {}, {}

    rel = _s(picked.get("path")).replace("\\", "/")
    path = snap_root / rel if rel else Path()
    if not path.is_file():
        path = snap_root / Path(rel).name
    if not path.is_file():
        return None, {}, picked
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
        catalog_recs = dict(payload.get("records") or {})
        report_recs = dict(payload.get("report_records") or {})
        return catalog_recs, report_recs, picked
    except (json.JSONDecodeError, OSError):
        return None, {}, picked


def save_snapshot(
    results_dir: Path,
    *,
    run_date: str,
    controller_date: str,
    visio_date: str,
    cdn_version: str,
    run_stamp: str,
    catalog_rows: list[dict],
    report_rows: list[dict] | None = None,
    meta: dict | None = None,
) -> Path:
    snap_root = snapshots_root(results_dir)
    folder_day = parse_date_arg(run_date) or datetime.now().strftime("%Y-%m-%d")
    export_day = parse_date_arg(controller_date) or folder_day
    day_dir = snap_root / folder_day
    day_dir.mkdir(parents=True, exist_ok=True)
    safe_ver = re.sub(r"[^\w.-]+", "_", _s(cdn_version) or "custom")
    hhmmss = run_stamp.split("_")[-1] if "_" in run_stamp else datetime.now().strftime("%H%M%S")
    fname = f"{safe_ver}--{hhmmss}.json"
    out_path = day_dir / fname
    records = build_snapshot_records(catalog_rows)
    report_records = (
        build_report_fingerprints(report_rows) if report_rows is not None else {}
    )
    payload = {
        "schema": SCHEMA_V2 if report_rows is not None else SCHEMA_V1,
        "run_day": folder_day,
        "controller_date": export_day,
        "visio_drawing_date": parse_date_arg(visio_date) or visio_date,
        "cdn_version": cdn_version,
        "run_stamp": run_stamp,
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "meta": meta or {},
        "records": records,
        "report_records": report_records,
    }
    out_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    runs = load_index(snap_root)
    runs.append(
        {
            "run_day": folder_day,
            "controller_date": export_day,
            "visio_drawing_date": payload["visio_drawing_date"],
            "cdn_version": cdn_version,
            "run_stamp": run_stamp,
            "path": str(out_path.relative_to(snap_root)),
        }
    )
    save_index(snap_root, runs)
    return out_path


def snapshot_report_xlsx_path(snapshot_json: Path) -> Path:
    """Paired 05 Excel beside a snapshot JSON (same ``Vn--HHMMSS`` stem)."""
    return snapshot_json.with_suffix(".xlsx")


def attach_snapshot_report(
    results_dir: Path,
    snapshot_json: Path,
    excel_source: Path,
) -> Path:
    """Copy the 05 workbook next to the snapshot JSON and register it in index/meta."""
    snap_root = snapshots_root(results_dir)
    dest = snapshot_report_xlsx_path(snapshot_json)
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(excel_source, dest)

    rel_json = _s(snapshot_json.relative_to(snap_root)).replace("\\", "/")
    rel_xlsx = _s(dest.relative_to(snap_root)).replace("\\", "/")

    run_stamp = ""
    try:
        payload = json.loads(snapshot_json.read_text(encoding="utf-8"))
        run_stamp = _s(payload.get("run_stamp"))
        meta = dict(payload.get("meta") or {})
        meta["report_xlsx"] = rel_xlsx
        payload["meta"] = meta
        payload["report_xlsx"] = rel_xlsx
        snapshot_json.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    except (json.JSONDecodeError, OSError):
        pass

    runs = load_index(snap_root)
    for run in reversed(runs):
        rp = _s(run.get("path")).replace("\\", "/")
        if rp == rel_json or (_s(run.get("run_stamp")) == run_stamp and run_stamp):
            run["report_xlsx"] = rel_xlsx
            break
    else:
        if runs:
            runs[-1]["report_xlsx"] = rel_xlsx
    save_index(snap_root, runs)
    return dest


def _catalog_index(catalog_rows: list[dict]) -> dict[str, dict]:
    by_name: dict[str, dict] = {}
    by_key: dict[str, dict] = {}
    for cat in catalog_rows:
        name = _s(cat.get("ap_name")).casefold()
        if name:
            by_name[name] = cat
        rec = row_from_catalog(cat)
        k = rec.get("identity_key")
        if k:
            by_key[k] = cat
    return {"by_name": by_name, "by_key": by_key}


def _match_catalog(row: dict, index: dict[str, dict]) -> dict | None:
    key = _identity_key(
        _s(row.get("Catalog AP name")),
        _s(row.get("MAC")),
        _s(row.get("Trusted IP") or row.get("IP")),
    )
    if key and key in index["by_key"]:
        return index["by_key"][key]
    name = _s(row.get("Catalog AP name")).casefold()
    if name and name in index["by_name"]:
        return index["by_name"][name]
    return None


CODE_STATUS_CHANGED = "Needs a person — controller status changed since last snapshot"


def apply_timeline_to_rows(
    rows: list[dict],
    catalog_rows: list[dict],
    baseline_records: dict[str, dict] | None,
    baseline_meta: dict,
    *,
    visio_date: str,
) -> int:
    """Add Visio date columns and status-change next steps. Returns count with changes."""
    vis_d = parse_date_arg(visio_date) or datetime.now().strftime("%Y-%m-%d")
    base_date = snapshot_run_day(baseline_meta)
    index = _catalog_index(catalog_rows)
    n_changed = 0

    for row in rows:
        row["Visio drawing date"] = vis_d
        row["Status vs previous"] = ""
        row["Status change detail"] = ""
        row["_status_timeline_changes"] = []

        cat = _match_catalog(row, index)
        if not cat or not baseline_records:
            row["Status vs previous"] = "--" if not baseline_records else "No baseline match"
            continue

        cur_rec = row_from_catalog(cat)
        key = cur_rec.get("identity_key")
        prev_rec = baseline_records.get(key) if key else None
        if not prev_rec:
            row["Status vs previous"] = "No prior row for this identity"
            continue

        changes = diff_sources(
            prev_rec.get("sources") or {},
            cur_rec.get("sources") or {},
        )
        if not changes:
            row["Status vs previous"] = "No change"
            continue

        summary, detail = format_change_summary(changes, base_date)
        row["Status vs previous"] = summary
        row["Status change detail"] = detail
        row["_status_timeline_changes"] = changes
        n_changed += 1

        if not _substantive_change(changes):
            continue

        ns = format_next_step(changes)
        codes = list(row.get("_issue_codes") or [])
        if CODE_STATUS_CHANGED not in codes:
            codes.insert(0, CODE_STATUS_CHANGED)
        row["_issue_codes"] = codes

        if row.get("_needs") or _s(row.get("Status")).startswith("Needs a person"):
            row["Next step"] = ns
            row["Detail reasons"] = _detail_append(
                row.get("Detail reasons"), "Status changed since last snapshot"
            )
            extra = (
                f"Since {base_date or 'prior snapshot'}: {detail}. "
                "Confirm migration, outage, or stale export before closing Visio or deleting in a controller."
            )
            what = _s(row.get("What to do"))
            if extra not in what:
                row["What to do"] = (what + "\n" + extra).strip() if what else extra
                row["What the person should do"] = row["What to do"]
        elif _s(row.get("Next step")).startswith("None"):
            row["Next step"] = ns
            row["_needs"] = True
            row["Still needs a person"] = "Yes"
            row["Status"] = "Needs a person"

    return n_changed


def _detail_append(existing: str, phrase: str) -> str:
    text = _s(existing)
    if phrase.lower() in text.lower():
        return text
    return (text + "; " + phrase).strip("; ") if text else phrase


def focus_action_for_status_change(row: dict) -> str:
    detail = _s(row.get("Status change detail"))
    if not detail:
        return ""
    return f"Confirm why controllers changed ({detail}); fix DNAC/NCE/LLDP or Visio only after on-site check"