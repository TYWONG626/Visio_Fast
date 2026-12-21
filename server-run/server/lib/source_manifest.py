# -*- coding: utf-8 -*-
"""Controller export manifest — paths and parsed dates for DNAC / NCE / LLDP."""

from __future__ import annotations

import json
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

_SCHEMA = "source_manifest.v2"

_DEVICES_DNAC_DM = re.compile(
    r"(?i)devices[-_](\d{1,2})[-_](\d{1,2})[-_](\d{4})"
)
_DEVICES_DNAC_YMD = re.compile(
    r"(?i)devices[-_](\d{4})[-_](\d{2})[-_](\d{2})"
)
_NCE_DT = re.compile(
    r"(\d{4})[_-](\d{2})[_-](\d{2})[_-](\d{2})[_-](\d{2})[_-](\d{2})"
)
_NCE_MDY_SUFFIX = re.compile(
    r"(?i)(?:^|[-_])(\d{1,2})[-_](\d{1,2})[-_](\d{4})(?:\.[^.]+)?$"
)
_LLDP_JOB = re.compile(r"(?i)LLDP_job_(\d+)")


def _s(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _iso_date(y: int, m: int, d: int) -> str:
    try:
        return date(y, m, d).isoformat()
    except ValueError:
        return ""


def _mdy_from_pair(a: int, b: int, y: int) -> str:
    """``Devices-11-16-2026`` → month-day-year; fall back to day-month if needed."""
    for mo, d in ((a, b), (b, a)):
        iso = _iso_date(y, mo, d)
        if iso:
            return iso
    return ""


def parse_dnac_filename(path: Path) -> dict[str, str]:
    name = path.name
    m = _DEVICES_DNAC_YMD.search(name)
    if m:
        return {
            "export_date": _iso_date(int(m.group(1)), int(m.group(2)), int(m.group(3))),
            "parsed_from": "filename",
        }
    m = _DEVICES_DNAC_DM.search(name)
    if m:
        iso = _mdy_from_pair(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if iso:
            return {"export_date": iso, "parsed_from": "filename"}
    return {"export_date": "", "parsed_from": ""}


def parse_nce_filename(path: Path) -> dict[str, str]:
    m = _NCE_DT.search(path.name)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        hh, mm, ss = int(m.group(4)), int(m.group(5)), int(m.group(6))
        return {
            "export_date": _iso_date(y, mo, d),
            "export_time": f"{hh:02d}:{mm:02d}:{ss:02d}",
            "parsed_from": "filename",
        }
    m = _NCE_MDY_SUFFIX.search(path.name)
    if m:
        iso = _mdy_from_pair(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if iso:
            return {
                "export_date": iso,
                "export_time": "",
                "parsed_from": "filename_mdy",
            }
    return {"export_date": "", "export_time": "", "parsed_from": ""}


_LLDP_YMD = re.compile(
    r"(?i)(\d{4})[-_](\d{2})[-_](\d{2})(?:\.[^.]+)?$"
)
_LLDP_MDY = re.compile(
    r"(?i)(?:^|[-_])(\d{1,2})[-_](\d{1,2})[-_](\d{4})(?:\.[^.]+)?$"
)


def parse_lldp_filename(path: Path) -> dict[str, str]:
    """Date stamped on ``LLDP_job_217-10-23-2026.xlsx`` when the JSON is not uploaded."""
    name = path.name
    m = _LLDP_YMD.search(name)
    if m:
        iso = _iso_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if iso:
            return {"export_date": iso, "parsed_from": "filename"}
    m = _LLDP_MDY.search(name)
    if m:
        iso = _mdy_from_pair(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if iso:
            return {"export_date": iso, "parsed_from": "filename"}
    return {"export_date": "", "parsed_from": ""}


def lldp_job_id_from_path(path: Path) -> int | None:
    m = _LLDP_JOB.search(path.name)
    if not m:
        return None
    try:
        return int(m.group(1))
    except ValueError:
        return None


def resolve_lldp_json(lldp_xlsx: Path) -> Path | None:
    job = lldp_job_id_from_path(lldp_xlsx)
    if job is None:
        return None
    parent = lldp_xlsx.parent
    for name in (f"lldp-job-{job}.json", f"lldp_job_{job}.json", f"LLDP_job_{job}.json"):
        candidate = parent / name
        if candidate.is_file():
            return candidate
    for child in parent.glob("*.json"):
        if f"-{job}" in child.name or f"_{job}" in child.name:
            return child
    return None


def read_lldp_json_fields(json_path: Path) -> dict[str, str]:
    out: dict[str, str] = {
        "json_path": str(json_path),
        "exported_at": "",
        "collection_job_id": "",
    }
    try:
        payload = json.loads(json_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return out
    out["exported_at"] = _s(payload.get("exported_at"))
    out["collection_job_id"] = _s(
        payload.get("collection_job_id") or payload.get("lldp_document", {}).get("collector_job_id")
    )
    return out


def _date_from_iso_z(iso_z: str) -> str:
    text = _s(iso_z)
    if not text:
        return ""
    try:
        if text.endswith("Z"):
            text = text[:-1] + "+00:00"
        dt = datetime.fromisoformat(text.replace("Z", "+00:00"))
        return dt.date().isoformat()
    except ValueError:
        return ""


def build_source_manifest(
    dnac: Path | None,
    nce: Path | None,
    lldp: Path | None,
    *,
    built_at: str | None = None,
    by_date_resolution: dict[str, Any] | None = None,
) -> dict[str, Any]:
    built_at = built_at or datetime.now().isoformat(timespec="seconds")
    dnac_info: dict[str, Any] = {}
    nce_info: dict[str, Any] = {}
    lldp_info: dict[str, Any] = {}

    if dnac and dnac.is_file():
        dnac_parsed = parse_dnac_filename(dnac)
        dnac_info = {
            "path": str(dnac.resolve()),
            "file_name": dnac.name,
            **dnac_parsed,
            "file_mtime": datetime.fromtimestamp(dnac.stat().st_mtime).isoformat(timespec="seconds"),
        }
    if nce and nce.is_file():
        nce_parsed = parse_nce_filename(nce)
        nce_info = {
            "path": str(nce.resolve()),
            "file_name": nce.name,
            **nce_parsed,
            "file_mtime": datetime.fromtimestamp(nce.stat().st_mtime).isoformat(timespec="seconds"),
        }
    if lldp and lldp.is_file():
        job = lldp_job_id_from_path(lldp)
        json_path = resolve_lldp_json(lldp)
        if json_path is None and by_date_resolution:
            alt = _s((by_date_resolution.get("LLDP") or {}).get("json_path"))
            if alt:
                json_path = Path(alt) if Path(alt).is_file() else None
        json_fields = read_lldp_json_fields(json_path) if json_path else {}
        export_date = _date_from_iso_z(json_fields.get("exported_at", ""))
        parsed_from = "json" if export_date else ""
        if not export_date:
            from_name = parse_lldp_filename(lldp)
            export_date = from_name.get("export_date", "")
            parsed_from = from_name.get("parsed_from", "")
        if not parsed_from and job:
            parsed_from = "filename_job_only"
        lldp_info = {
            "path": str(lldp.resolve()),
            "file_name": lldp.name,
            "job_id": job,
            "export_date": export_date,
            "exported_at": json_fields.get("exported_at", ""),
            "json_path": json_fields.get("json_path", ""),
            "collection_job_id": json_fields.get("collection_job_id", ""),
            "parsed_from": parsed_from,
            "file_mtime": datetime.fromtimestamp(lldp.stat().st_mtime).isoformat(timespec="seconds"),
        }

    if by_date_resolution:
        for src, block in (
            ("DNAC", dnac_info),
            ("NCE", nce_info),
            ("LLDP", lldp_info),
        ):
            extra = by_date_resolution.get(src) or {}
            if _s(extra.get("by_date_folder")):
                block["by_date_folder"] = extra["by_date_folder"]

    export_dates = manifest_effective_export_dates(
        {
            "DNAC": dnac_info,
            "NCE": nce_info,
            "LLDP": lldp_info,
        }
    )
    eff_values = [d for d in export_dates.values() if d]
    mixed = len(set(eff_values)) > 1
    primary_export_day = _s(export_dates.get("DNAC")) or (
        min(eff_values) if eff_values else ""
    )
    controller_day = primary_export_day

    return {
        "schema": _SCHEMA,
        "built_at": built_at,
        "controller_day": controller_day,
        "primary_export_day": primary_export_day,
        "mixed_export_sources": mixed,
        "export_dates": export_dates,
        "DNAC": dnac_info,
        "NCE": nce_info,
        "LLDP": lldp_info,
        "by_date_resolution_notes": list(
            (by_date_resolution or {}).get("notes") or []
        ),
    }


def effective_export_date_block(block: dict[str, Any] | None) -> str:
    """Parsed export day, else ``by_date`` folder name."""
    if not block:
        return ""
    d = _s(block.get("export_date"))
    if d:
        return d
    folder = _s(block.get("by_date_folder"))
    if re.match(r"^\d{4}-\d{2}-\d{2}$", folder):
        return folder
    return ""


def manifest_effective_export_dates(manifest: dict[str, Any] | None) -> dict[str, str]:
    if not manifest:
        return {"DNAC": "", "NCE": "", "LLDP": ""}
    out: dict[str, str] = {}
    for key in ("DNAC", "NCE", "LLDP"):
        block = manifest.get(key)
        if isinstance(block, dict) and _s(block.get("path")):
            out[key] = effective_export_date_block(block)
        else:
            top = _s((manifest.get("export_dates") or {}).get(key))
            out[key] = top
    return out


def default_controller_export_day(manifest: dict[str, Any] | None) -> str:
    if not manifest:
        return ""
    primary = _s(manifest.get("primary_export_day") or manifest.get("controller_day"))
    if primary:
        return primary
    eff = manifest_effective_export_dates(manifest)
    vals = [d for d in eff.values() if d]
    return _s(eff.get("DNAC")) or (min(vals) if vals else "")


def _sources_from_row(row: dict) -> set[str]:
    """DNAC / NCE / LLDP that contribute to this row’s controller story."""
    out: set[str] = set()
    for raw in (_s(row.get("Status from")), _s(row.get("Where this AP is"))):
        if not raw:
            continue
        for token in re.split(r"[^A-Za-z]+", raw.upper()):
            if token in {"DNAC", "NCE", "LLDP"}:
                out.add(token)
    if _s(row.get("DNAC IP")):
        out.add("DNAC")
    if _s(row.get("NCE IP")):
        out.add("NCE")
    if _s(row.get("LLDP IP")):
        out.add("LLDP")
    return out


def _format_controller_export_day(sources: set[str], dates: dict[str, str]) -> str:
    """Labelled export ages for sources on this row."""
    active = []
    for src in ("DNAC", "NCE", "LLDP"):
        if src not in sources:
            continue
        d = _s(dates.get(src))
        if d:
            active.append((src, d))
    if not active:
        return ""
    if len(active) == 1:
        src, d = active[0]
        return f"{src} {d}"
    return "; ".join(f"{src} {d}" for src, d in active)


def _format_controller_snapshot_date(sources: set[str], dates: dict[str, str]) -> str:
    """Per-source export ages: ``2026-11-16 (DNAC), 2026-10-16 (LLDP)``."""
    parts: list[str] = []
    for src in ("DNAC", "NCE", "LLDP"):
        if src not in sources:
            continue
        d = _s(dates.get(src))
        if d:
            parts.append(f"{d} ({src})")
    return ", ".join(parts)


def apply_export_day_columns(
    rows: list[dict],
    manifest: dict[str, Any] | None,
    *,
    snapshot_run_day: str = "",
) -> None:
    if not manifest:
        return
    dates = manifest_effective_export_dates(manifest)
    for row in rows:
        sources = _sources_from_row(row)
        row["05_1 run day"] = _s(snapshot_run_day)
        if not sources:
            row["Controller export day"] = ""
            row["Controller snapshot date"] = ""
            row["Mixed export sources"] = "No"
            row["DNAC export day"] = ""
            row["NCE export day"] = ""
            row["LLDP export day"] = ""
            continue
        row["Controller export day"] = _format_controller_export_day(sources, dates)
        row["Controller snapshot date"] = _format_controller_snapshot_date(sources, dates)
        row_dates = [
            _s(dates.get(s))
            for s in ("DNAC", "NCE", "LLDP")
            if s in sources and _s(dates.get(s))
        ]
        if len(sources) == 1 or len(row_dates) <= 1:
            row["Mixed export sources"] = "No"
        else:
            row["Mixed export sources"] = "Yes" if len(set(row_dates)) > 1 else "No"
        row["DNAC export day"] = _s(dates.get("DNAC")) if "DNAC" in sources else ""
        row["NCE export day"] = _s(dates.get("NCE")) if "NCE" in sources else ""
        row["LLDP export day"] = _s(dates.get("LLDP")) if "LLDP" in sources else ""


def write_source_manifest(target_dir: Path, manifest: dict[str, Any]) -> Path:
    target_dir.mkdir(parents=True, exist_ok=True)
    out = target_dir / "source_manifest.json"
    out.write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    return out


def load_source_manifest(results_dir: Path) -> dict[str, Any] | None:
    path = results_dir / "source_manifest.json"
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None


def _parse_controller_day(controller_date: str) -> str:
    text = _s(controller_date)
    if re.match(r"^\d{4}-\d{2}-\d{2}$", text):
        return text
    for sep in ("/", "-", "."):
        if sep in text:
            parts = [p.strip() for p in text.split(sep)]
            if len(parts) == 3 and len(parts[0]) <= 2:
                d, m, y = int(parts[0]), int(parts[1]), int(parts[2])
                return _iso_date(y, m, d)
    return text


def stale_source_warnings(
    manifest: dict[str, Any] | None,
    controller_date: str,
) -> str:
    """Human-readable stale / mixed-age export warnings for the whole run."""
    if not manifest:
        return ""
    ctrl = _parse_controller_day(controller_date)
    if not ctrl:
        return ""

    warnings: list[str] = []
    dnac_d = effective_export_date_block(manifest.get("DNAC"))
    nce_d = effective_export_date_block(manifest.get("NCE"))
    lldp_d = effective_export_date_block(manifest.get("LLDP"))
    lldp_at = _s((manifest.get("LLDP") or {}).get("exported_at"))

    if lldp_d and lldp_d < ctrl:
        extra = f" (JSON exported_at {lldp_at})" if lldp_at else ""
        warnings.append(f"LLDP export {lldp_d} is older than controller day {ctrl}{extra}")
    elif not lldp_d and (manifest.get("LLDP") or {}).get("path"):
        warnings.append(
            "LLDP date unknown — pair LLDP_job_*.xlsx with lldp-job-*.json for exported_at"
        )

    if manifest.get("mixed_export_sources"):
        warnings.append(
            "Mixed export ages — DNAC/NCE/LLDP from different by_date folders (see export day columns)"
        )
    if dnac_d and nce_d and dnac_d != nce_d:
        warnings.append(f"DNAC ({dnac_d}) and NCE ({nce_d}) are not the same calendar day")

    return "; ".join(warnings)