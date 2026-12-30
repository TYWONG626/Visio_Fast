# -*- coding: utf-8 -*-
"""Resolve DNAC / NCE / LLDP from ``data/by_date`` (newest day first, per-source fallback)."""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any

_DATE_DIR = re.compile(r"^\d{4}-\d{2}-\d{2}$")

DNAC_GLOBS = ("*.csv",)
NCE_GLOBS = ("*.csv", "*.xlsx")
LLDP_GLOBS = ("LLDP_job_*.xlsx",)


@dataclass
class ResolvedSource:
    label: str
    path: Path | None
    by_date_folder: str
    note: str = ""


@dataclass
class ResolveResult:
    dnac: ResolvedSource
    nce: ResolvedSource
    lldp: ResolvedSource
    notes: list[str] = field(default_factory=list)


def _s(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def list_by_date_dirs(by_date_root: Path) -> list[tuple[date, Path]]:
    if not by_date_root.is_dir():
        return []
    out: list[tuple[date, Path]] = []
    for child in by_date_root.iterdir():
        if not child.is_dir():
            continue
        if not _DATE_DIR.match(child.name):
            continue
        try:
            y, m, d = (int(p) for p in child.name.split("-"))
            out.append((date(y, m, d), child))
        except ValueError:
            continue
    out.sort(key=lambda item: item[0], reverse=True)
    return out


def _newest_matching(folder: Path, patterns: tuple[str, ...]) -> Path | None:
    if not folder.is_dir():
        return None
    cands: list[Path] = []
    for pat in patterns:
        cands.extend(folder.glob(pat))
    cands = [p for p in cands if p.is_file()]
    if not cands:
        return None
    return max(cands, key=lambda p: p.stat().st_mtime)


def _valid_dnac(path: Path) -> bool:
    if not path.is_file() or path.stat().st_size < 40:
        return False
    try:
        with path.open(newline="", encoding="utf-8-sig") as fh:
            reader = csv.reader(fh)
            header = next(reader, None)
            if not header:
                return False
            for _ in range(3):
                if next(reader, None):
                    return True
        return False
    except OSError:
        return False


def _valid_nce(path: Path) -> bool:
    if not path.is_file() or path.stat().st_size < 40:
        return False
    suffix = path.suffix.casefold()
    if suffix == ".csv":
        return _valid_dnac(path)
    if suffix in {".xlsx", ".xlsm"}:
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, read_only=True, data_only=True)
            sheet = wb.active
            n = 0
            for row in sheet.iter_rows(min_row=2, max_row=12, values_only=True):
                if any(cell is not None and str(cell).strip() for cell in row):
                    n += 1
            wb.close()
            return n >= 1
        except Exception:
            return False
    return False


def _valid_lldp(path: Path) -> bool:
    if not path.is_file() or path.stat().st_size < 40:
        return False
    try:
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
        sheet = wb["Neighbors"] if "Neighbors" in wb.sheetnames else wb.active
        n = 0
        for row in sheet.iter_rows(min_row=2, max_row=20, values_only=True):
            if any(cell is not None and str(cell).strip() for cell in row):
                n += 1
        wb.close()
        return n >= 1
    except Exception:
        return False


def _pick_source(
    day_dirs: list[tuple[date, Path]],
    subfolder: str,
    patterns: tuple[str, ...],
    label: str,
    validator,
) -> ResolvedSource:
    for day, root in day_dirs:
        folder = root / subfolder
        path = _newest_matching(folder, patterns)
        if path is None:
            continue
        if not validator(path):
            continue
        return ResolvedSource(
            label=label,
            path=path,
            by_date_folder=root.name,
            note=f"{label} from {root.name}/{subfolder}/{path.name}",
        )
    return ResolvedSource(
        label=label,
        path=None,
        by_date_folder="",
        note=f"No valid {label} under {subfolder}/ in by_date",
    )


def resolve_controller_inputs(by_date_root: Path) -> ResolveResult:
    """Newest ``by_date`` day first; walk older until each source has a non-empty file."""
    day_dirs = list_by_date_dirs(by_date_root)
    notes: list[str] = []
    if not day_dirs:
        notes.append(f"No dated folders under {by_date_root}")
        empty = ResolvedSource("", None, "", "missing")
        return ResolveResult(empty, empty, empty, notes)

    dnac = _pick_source(day_dirs, "DNAC", DNAC_GLOBS, "DNAC", _valid_dnac)
    nce = _pick_source(day_dirs, "NCE", NCE_GLOBS, "NCE", _valid_nce)
    lldp = _pick_source(day_dirs, "LLDP", LLDP_GLOBS, "LLDP", _valid_lldp)
    for item in (dnac, nce, lldp):
        if item.note:
            notes.append(item.note)
    return ResolveResult(dnac, nce, lldp, notes)