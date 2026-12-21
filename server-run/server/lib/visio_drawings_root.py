# -*- coding: utf-8 -*-
"""Pick one Visio drawing tree: latest ``Visio D-M-YYYY`` bundle by default."""

from __future__ import annotations

import re
from datetime import date
from pathlib import Path

_VISIO_BUNDLE_RE = re.compile(
    r"(?i)^Visio\s+(\d{1,2})-(\d{1,2})-(\d{4})\s*$"
)


def parse_bundle_folder_date(name: str) -> date | None:
    m = _VISIO_BUNDLE_RE.match((name or "").strip())
    if not m:
        return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def is_dated_visio_bundle(path: Path) -> bool:
    return parse_bundle_folder_date(path.name) is not None


def list_dated_bundles(drawings_root: Path) -> list[tuple[date, Path]]:
    if not drawings_root.is_dir():
        return []
    out: list[tuple[date, Path]] = []
    for child in drawings_root.iterdir():
        if not child.is_dir():
            continue
        d = parse_bundle_folder_date(child.name)
        if d is not None:
            out.append((d, child))
    out.sort(key=lambda item: item[0])
    return out


def _has_site_level_drawings(folder: Path) -> bool:
    """True when folder looks like a site tree (SSP/*.vsdx), not only bundle wrappers."""
    if is_dated_visio_bundle(folder):
        return True
    for child in folder.iterdir():
        if child.is_dir() and not is_dated_visio_bundle(child):
            if any(child.rglob("*.vsdx")) or any(child.rglob("*.vsd")):
                return True
    if any(folder.glob("*.vsdx")) or any(folder.glob("*.vsd")):
        return True
    return False


def resolve_visio_drawings_folder(
    folder: Path,
    *,
    allow_all_bundles: bool = False,
) -> tuple[Path, str]:
    """Return the folder to scan for Visio extract / CDN snapshot.

    - Path is already ``Visio D-M-YYYY`` → use as-is (explicit older/newer bundle).
    - Path is ``drawings`` (or any parent) with several dated bundles → **latest**
      unless ``allow_all_bundles``.
    - Otherwise use ``folder`` unchanged (legacy flat ``drawings/SSP/...``).
    """
    folder = folder.resolve()
    if not folder.is_dir():
        raise FileNotFoundError(f"Drawings folder not found: {folder}")

    if is_dated_visio_bundle(folder):
        d = parse_bundle_folder_date(folder.name)
        return folder, f"explicit Visio bundle ({d.isoformat()})"

    bundles = list_dated_bundles(folder)
    if len(bundles) >= 2 and allow_all_bundles:
        names = ", ".join(b.name for _, b in bundles)
        return folder, f"all Visio bundles under {folder.name} ({names})"
    if len(bundles) >= 2 and not allow_all_bundles:
        chosen_date, chosen = bundles[-1]
        skipped = ", ".join(b.name for _, b in bundles[:-1])
        return (
            chosen,
            f"latest Visio bundle {chosen.name} ({chosen_date.isoformat()}); "
            f"skipped older: {skipped}",
        )
    if len(bundles) == 1:
        chosen_date, chosen = bundles[0]
        return chosen, f"only Visio bundle {chosen.name} ({chosen_date.isoformat()})"

    if not _has_site_level_drawings(folder):
        raise FileNotFoundError(
            f"No Visio files or dated bundles under {folder}"
        )
    return folder, "flat drawings tree (no Visio D-M-YYYY subfolders)"


def resolve_or_default(
    folder: Path | None,
    default_root: Path,
    *,
    allow_all_bundles: bool = False,
) -> tuple[Path, str]:
    base = (folder if folder is not None else default_root).resolve()
    return resolve_visio_drawings_folder(
        base, allow_all_bundles=allow_all_bundles
    )