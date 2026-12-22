# -*- coding: utf-8 -*-
"""Limit step 04 Visio apply to one or more site folders (SSP, LGM, …)."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable

# ALL_CAPS shorthand only, e.g. --SSP --ST1 (not --soft / --no-apply).
_SITE_SHORTHAND = re.compile(r"^--([A-Z][A-Z0-9_-]{1,14})$")
# ``--no-SSP`` skips that site. ``--NO-SSP`` stays an include named NO-SSP.
_EXCLUDE_SHORTHAND = re.compile(r"^--no-([A-Z][A-Z0-9_-]{1,14})$")


def peel_site_shorthand_flags(argv: list[str]) -> tuple[list[str], list[str], list[str]]:
    """Remove site tokens from *argv*.

    Returns ``(remaining, include codes, exclude codes)``.
    ``--SSP`` is an include. ``--no-SSP`` is an exclude.
    """
    sites: list[str] = []
    excluded: list[str] = []
    out: list[str] = []
    for arg in argv:
        skip = _EXCLUDE_SHORTHAND.match(arg)
        if skip:
            excluded.append(skip.group(1))
            continue
        m = _SITE_SHORTHAND.match(arg)
        if m:
            sites.append(m.group(1))
            continue
        out.append(arg)
    return out, sites, excluded


def normalize_site_list(values: Iterable[str] | None) -> frozenset[str]:
    if not values:
        return frozenset()
    return frozenset(_c(v) for v in values if _c(v))


def _c(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def drawing_path_segments(row: dict) -> list[str]:
    """Folder names in ``visio_source_file`` (excluding the .vsdx filename)."""
    src = _c(row.get("visio_source_file") or row.get("source_file")).replace("\\", "/")
    if not src:
        return []
    out: list[str] = []
    for part in Path(src).parts:
        if part.lower().endswith((".vsdx", ".vsd")):
            continue
        out.append(part)
    return out


def row_matches_sites(row: dict, sites: frozenset[str]) -> bool:
    """Match when a path segment equals the site code the user typed (case-insensitive).

    Examples: ``--GBG`` matches ``.../GBG/BPS/...`` and ``.../GBG/...``.
    ``--BPS`` matches only rows under a folder named exactly ``BPS``.
  ``--CSW`` does **not** match ``CSW (Cheung Sha Wan office)`` — use
    ``--site "CSW (Cheung Sha Wan office)"`` with the exact folder name.
    """
    if not sites:
        return True
    segments = drawing_path_segments(row)
    seg_fold = {s.casefold(): s for s in segments}
    for code in sites:
        if code.casefold() in seg_fold:
            return True
    return False


def resolve_site_scope(
    includes: Iterable[str] | None,
    excludes: Iterable[str] | None = None,
    *,
    all_sites: bool = False,
) -> tuple[frozenset[str], frozenset[str]]:
    """Return ``(include, exclude)`` folder names for step 04.

    Include empty and exclude empty means every site. Exclude alone means
    every site except those folders. The same folder on both lists is an error.
    ``--all-sites`` with an exclude is an error.
    """
    inc = normalize_site_list(includes)
    exc = normalize_site_list(excludes)
    if all_sites and (inc or exc):
        raise SystemExit(
            "--all-sites edits every site. Remove --site, --SSP, --no-SSP, and --exclude."
        )
    if all_sites:
        return frozenset(), frozenset()
    inc_fold = {code.casefold(): code for code in inc}
    exc_fold = {code.casefold(): code for code in exc}
    overlap = sorted(set(inc_fold) & set(exc_fold))
    if overlap:
        shown = ", ".join(inc_fold[key] for key in overlap)
        raise SystemExit(
            f"Site listed both to edit and to skip: {shown}. "
            "Remove it from --site/--SSP or from --no-SSP/--exclude."
        )
    return inc, exc


def hold_site_folders_from_02a(xlsx_path: Path) -> list[str]:
    """Site folder names that 02a marked as more than one unmarked drawing."""
    if not xlsx_path.is_file():
        return []
    try:
        from openpyxl import load_workbook
    except Exception:
        return []
    try:
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    except Exception:
        return []
    found: list[str] = []
    seen: set[str] = set()
    try:
        if "Read notes" not in wb.sheetnames:
            return []
        for row in wb["Read notes"].iter_rows(min_col=1, max_col=1, values_only=True):
            text = str(row[0] or "").strip()
            marker = "more than one unmarked drawing"
            if marker not in text.casefold():
                continue
            left = text.split(":", 1)[0].strip()
            folder = left.replace("/", "\\").rstrip("\\").split("\\")[-1].strip()
            key = folder.casefold()
            if folder and key not in seen:
                seen.add(key)
                found.append(folder)
        return found
    finally:
        wb.close()


def apply_hold_site_scope(
    includes: frozenset[str],
    excludes: frozenset[str],
    hold_folders: Iterable[str] | None,
) -> frozenset[str]:
    """Skip hold folders on Apply. Refuse when the caller asked to edit one."""
    hold = normalize_site_list(hold_folders)
    if not hold:
        return excludes
    hold_fold = {name.casefold() for name in hold}
    blocked = sorted(code for code in includes if code.casefold() in hold_fold)
    if blocked:
        shown = ", ".join(blocked)
        raise SystemExit(
            f"Hold phase 2 for {shown}. "
            "That site folder still has more than one unmarked drawing. "
            "Mark or remove the older drawing and run phase 1 again."
        )
    merged = set(excludes)
    merged.update(hold)
    return frozenset(merged)


def filter_apply_by_sites(
    rows: list[dict],
    sites: frozenset[str],
    excludes: frozenset[str] | None = None,
) -> list[dict]:
    """Keep rows in *sites*, then drop rows under *excludes*.

    An empty include set means every site. ``--no-BPS`` drops only a folder
    named BPS, including ``GBG/BPS``. ``--no-GBG`` drops every drawing under GBG.
    """
    skipped = excludes or frozenset()
    kept = rows
    if sites:
        kept = [row for row in kept if row_matches_sites(row, sites)]
    if skipped:
        kept = [row for row in kept if not row_matches_sites(row, skipped)]
    return kept