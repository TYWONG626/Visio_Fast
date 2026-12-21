# -*- coding: utf-8 -*-
# =============================================================================
# PORTABLE PATHS — edit DEFAULT_FOLDER / --folder if you move this Test folder
# =============================================================================
"""Visio_AP_Vendor — Visio-only AP vendor (Cisco / Huawei) Excel exporter.

Uses Visio.py for drawing discovery + AP name extraction, then classifies vendor
from page legends / AP model SKUs only (no LLDP).

Legend detection includes:
  - words Cisco / Huawei with AP context
  - Cisco SKUs without the word Cisco (C9130AXI-S AP, 2802I, 9130 AP, …)
  - Huawei SKUs (8771-X7T, AirEngine, 6761, …)
  - switch chassis as soft lean only (C9200, C3650, S5755, …) — not confirmed

Vendor categories
-----------------
  Cisco / Huawei
      Confirmed: page shows only that vendor's AP legend/SKU.
  likely Cisco / likely Huawei
      No AP legend; Cisco/Huawei switch on page, or single-vendor file lean.
  ambiguous
      Page has BOTH Cisco and Huawei AP legends — not labeled Cisco/Huawei.
  unknown
      No usable Visio AP/switch vendor signal.

Usage
-----
  python Visio_AP_Vendor.py
  python Visio_AP_Vendor.py --folder "CDN(all have vsdx)" --out Visio_AP_Vendor.xlsx
"""

from __future__ import annotations

import argparse
import importlib.util
import os
import re
import sys
from collections import Counter
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
DEFAULT_FOLDER = ROOT / "drawings"
DEFAULT_OUT = ROOT / "output" / "02b_Visio_AP_Vendor.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
FILL_CISCO = PatternFill("solid", fgColor="C6EFCE")
FILL_HUAWEI = PatternFill("solid", fgColor="BDD7EE")
FILL_LIKELY = PatternFill("solid", fgColor="FFEB9C")
FILL_AMBIG = PatternFill("solid", fgColor="F4B183")
FILL_UNKNOWN = PatternFill("solid", fgColor="D9D9D9")

# Explicit vendor words
CISCO_WORD_AP_RE = re.compile(
    r"(?i)\bcisco\b.*\b(ap|wi-?fi|aironet|2802|3802|91\d{2})\b"
    r"|\bcisco\s*ap\b"
)
HUAWEI_WORD_AP_RE = re.compile(
    r"(?i)\bhuawei\b.*\b(ap|wi-?fi|airengine|8771|6761|5761)\b"
    r"|\bhuawei\s+(?:ap\s*)?\d{4}"
)

# Cisco AP SKUs even WITHOUT the word "Cisco" (common Visio legends)
# e.g. C9130AXI-S AP, 2802I, 9130 AP, AP9166D1, C9124AX AP
CISCO_AP_MODEL_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"C91(?:15|20|24|30|36|62|64|66|76)[A-Z0-9\-]*"
    r"|C2802[A-Z0-9\-]*"
    r"|AIR-(?:AP|CAP|LAP)[A-Z0-9\-]*"
    r"|AP\s*28(?:02)[IE]?"
    r"|AP\s*38(?:02)[IE]?"
    r"|AP\s*91(?:15|20|24|30|36|66|76)[A-Z0-9\-]*"
    r"|28(?:02)[IE]?\b"  # 2802 / 2802I / 2802E
    r"|38(?:02)[IE]?\b"
    r"|91(?:15|20|24|30|36|66|76)(?:AXI|AXE|AX|I|E|D1)?[A-Z0-9\-]*"
    r"|9176[IEDd]*\b"
    r")(?:\s*AP)?"
)

# Huawei AP SKUs even WITHOUT the word "Huawei"
HUAWEI_AP_MODEL_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"AirEngine\s*\d{4}[A-Z0-9\-]*"
    r"|8771(?:-[A-Z0-9]+)?"
    r"|6761(?:-[A-Z0-9]+)?"
    r"|5761(?:-[A-Z0-9]+)?"
    r")"
)

SWITCH_NOT_AP_RE = re.compile(
    r"(?i)cloudengine|catalyst|s57\d{2}|s67\d{2}|s12\d{3}|6807|9510|9606|"
    r"\bc2811\b|\bswitch\b|dr\s*switch"
)

# Switch chassis on the page (soft AP-vendor hint when no AP SKU legend)
# Do NOT include C91xx — those are Cisco AP SKUs.
CISCO_SWITCH_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"C(?:9200|9300|9400|9500|9600|3650|3850|2960|3750|3560|4500|6500|6800)[A-Z0-9\-]*"
    r"|9200L?[A-Z0-9\-]*"
    r"|9300L?[A-Z0-9\-]*"
    r"|2960[A-Z0-9\-]*"
    r"|catalyst\s*\d{4}"
    r"|ISR\d{4}"
    r")"
)
HUAWEI_SWITCH_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"huawei\s+s\d{4}"
    r"|cloudengine\s*s?\d+"
    r"|S(?:57|67|12|53|93)\d{2}[A-Z0-9\-]*"
    r")"
)
MODEL_CISCO_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"C91(?:15|20|24|30|36|62|64|66|76)[A-Z0-9\-]*"
    r"|C2802[A-Z0-9\-]*"
    r"|AIR-(?:AP|CAP|LAP)[A-Z0-9\-]*"
    r"|AP\s*28(?:02)[IE]?"
    r"|AP\s*38(?:02)[IE]?"
    r"|AP\s*91\d{2}[A-Z0-9\-]*"
    r"|28(?:02)[IE]?"
    r"|38(?:02)[IE]?"
    r"|91(?:15|20|24|30|36|66|76)[A-Z0-9\-]*"
    r"|9176[IEDd]*"
    r")"
)
MODEL_HUAWEI_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"AirEngine\s*\d{4}[A-Z0-9\-]*"
    r"|8771(?:-[A-Z0-9]+)?"
    r"|6761(?:-[A-Z0-9]+)?"
    r"|5761(?:-[A-Z0-9]+)?"
    r")"
)

COLUMNS = [
    "source_file",
    "page",
    "page_index",
    "shape_id",
    "ap_name",
    "ap_text",
    "vendor",
    "vendor_confidence",
    "vendor_model_guess",
    "page_legend",
    "page_ap_count",
    "cisco_legend_hits",
    "huawei_legend_hits",
    "evidence",
]


def _load_visio():
    path = HERE / "visio_extract_core.py"
    if not path.is_file():
        raise SystemExit(f"Visio.py not found beside this script: {path}")
    spec = importlib.util.spec_from_file_location("visio_ap_vendor_base", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["visio_ap_vendor_base"] = mod
    spec.loader.exec_module(mod)
    return mod


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def _is_cisco_ap_legend(text: str) -> bool:
    """True for Cisco AP legend / model labels (word Cisco OR known Cisco AP SKU)."""
    t = (text or "").strip()
    if not t:
        return False
    # Ignore pure switch / router lines even if they contain digits
    if SWITCH_NOT_AP_RE.search(t) and not (
        CISCO_AP_MODEL_RE.search(t) or re.search(r"(?i)wi-?fi|\bap\b|aironet", t)
    ):
        return False
    if CISCO_WORD_AP_RE.search(t):
        return True
    if CISCO_AP_MODEL_RE.search(t):
        return True
    return False


def _is_huawei_ap_legend(text: str) -> bool:
    """True for Huawei AP legend / model labels (word Huawei OR known Huawei AP SKU)."""
    t = (text or "").strip()
    if not t:
        return False
    # Pure switch legends (S5755 / S12700) are NOT AP vendors
    if re.search(r"(?i)huawei\s+s\d", t) and not re.search(
        r"(?i)wi-?fi|\bap\b|airengine|8771|6761|5761", t
    ):
        return False
    if SWITCH_NOT_AP_RE.search(t) and not (
        HUAWEI_AP_MODEL_RE.search(t) or re.search(r"(?i)wi-?fi|\bap\b|airengine", t)
    ):
        return False
    if HUAWEI_WORD_AP_RE.search(t):
        return True
    if HUAWEI_AP_MODEL_RE.search(t):
        return True
    return False


def _extract_model(text: str, vendor: str) -> str:
    t = text or ""
    if vendor == "Cisco":
        m = MODEL_CISCO_RE.search(t) or CISCO_AP_MODEL_RE.search(t)
        return _clean(m.group(0)) if m else ""
    if vendor == "Huawei":
        m = MODEL_HUAWEI_RE.search(t) or HUAWEI_AP_MODEL_RE.search(t)
        return _clean(m.group(0)) if m else ""
    return ""


def detect_page_legends(shapes: list[dict]) -> dict:
    """Return Cisco/Huawei AP legend hits on a page."""
    cisco_hits: list[str] = []
    huawei_hits: list[str] = []
    for shape in shapes:
        text = (shape.get("text") or "").strip()
        if not text:
            continue
        flat = _clean(text)
        if _is_cisco_ap_legend(flat):
            cisco_hits.append(flat[:80])
        if _is_huawei_ap_legend(flat):
            huawei_hits.append(flat[:80])
    cisco_hits = list(dict.fromkeys(cisco_hits))
    huawei_hits = list(dict.fromkeys(huawei_hits))
    has_c = bool(cisco_hits)
    has_h = bool(huawei_hits)
    if has_c and has_h:
        legend = "both"
    elif has_c:
        legend = "cisco_only"
    elif has_h:
        legend = "huawei_only"
    else:
        legend = "none"
    models = []
    for hit in cisco_hits:
        m = _extract_model(hit, "Cisco")
        if m:
            models.append(f"Cisco:{m}")
    for hit in huawei_hits:
        m = _extract_model(hit, "Huawei")
        if m:
            models.append(f"Huawei:{m}")
    return {
        "legend": legend,
        "cisco_hits": cisco_hits,
        "huawei_hits": huawei_hits,
        "models": models,
    }


def find_page_aps(visio, shapes: list[dict]) -> list[dict]:
    """Confirmed AP hostname shapes on a page (via Visio.py full_ap_names)."""
    aps: list[dict] = []
    seen: set[str] = set()
    for shape in shapes:
        text = shape.get("text") or ""
        if not text.strip():
            continue
        names = visio.full_ap_names(text)
        for name in names:
            key = visio.normalize_name(name)
            if not key or key in seen:
                continue
            # Skip decom/page plates only — do not drop live hostnames containing
            # words like Backup (retired_reason on paths uses "backup" as old tag).
            if hasattr(visio, "retired_reason") and visio.retired_reason(text):
                if not any(
                    visio._is_valid_confirmed_ap_name(n) for n in names
                ):
                    continue
            seen.add(key)
            aps.append(
                {
                    "ap_name": visio.display_name(name),
                    "ap_text": _clean(text)[:200],
                    "shape_id": str(shape.get("id") or ""),
                }
            )
    return aps


def file_majority_vendor(page_legends: list[str]) -> str:
    """Lean from other pages only when the file is single-vendor.

    Mixed Cisco+Huawei drawings (e.g. SSP) must NOT invent a file lean —
    that was wrongly marking unlabeled pages as likely Huawei.
    """
    c = sum(1 for x in page_legends if x == "cisco_only")
    h = sum(1 for x in page_legends if x == "huawei_only")
    if c and h:
        return ""
    if c and not h:
        return "Cisco"
    if h and not c:
        return "Huawei"
    return ""


def detect_page_switch_lean(shapes: list[dict]) -> tuple[str, str]:
    """Soft vendor from switch chassis text on the page (not AP legends).

    Returns (lean, evidence_snippet). lean is Cisco / Huawei / ''.
    """
    cisco: list[str] = []
    huawei: list[str] = []
    for shape in shapes:
        text = _clean(shape.get("text") or "")
        if not text:
            continue
        # Skip lines that are clearly AP SKUs so C9130 isn't treated as a switch
        if CISCO_AP_MODEL_RE.search(text) or HUAWEI_AP_MODEL_RE.search(text):
            continue
        if CISCO_SWITCH_RE.search(text):
            cisco.append(text[:60])
        if HUAWEI_SWITCH_RE.search(text):
            huawei.append(text[:60])
    cisco = list(dict.fromkeys(cisco))
    huawei = list(dict.fromkeys(huawei))
    if cisco and not huawei:
        return "Cisco", "; ".join(cisco[:3])
    if huawei and not cisco:
        return "Huawei", "; ".join(huawei[:3])
    return "", ""


def classify_ap(
    *,
    page_legend: str,
    page_ap_count: int,
    file_lean: str,
    switch_lean: str,
    switch_evidence: str,
    legend_models: list[str],
    cisco_hits: list[str],
    huawei_hits: list[str],
) -> dict:
    """Assign vendor category for one AP on a page."""
    hits = "; ".join(cisco_hits + huawei_hits)

    # Mixed legends — never plain Cisco/Huawei
    if page_legend == "both":
        return {
            "vendor": "ambiguous",
            "vendor_confidence": "not_confirmed",
            "vendor_model_guess": "; ".join(legend_models),
            "evidence": f"page has both Cisco and Huawei AP legends ({hits})",
        }

    # Single-vendor legend → confirmed (especially clear when page has only 1 AP)
    if page_legend == "cisco_only":
        conf = "confirmed"
        evidence = f"page Cisco-only AP legend ({hits})"
        if page_ap_count == 1:
            evidence = f"single AP on page + Cisco AP legend ({hits})"
        model = next((m.split(":", 1)[1] for m in legend_models if m.startswith("Cisco:")), "")
        return {
            "vendor": "Cisco",
            "vendor_confidence": conf,
            "vendor_model_guess": model,
            "evidence": evidence,
        }
    if page_legend == "huawei_only":
        conf = "confirmed"
        evidence = f"page Huawei-only AP legend ({hits})"
        if page_ap_count == 1:
            evidence = f"single AP on page + Huawei AP legend ({hits})"
        model = next((m.split(":", 1)[1] for m in legend_models if m.startswith("Huawei:")), "")
        return {
            "vendor": "Huawei",
            "vendor_confidence": conf,
            "vendor_model_guess": model,
            "evidence": evidence,
        }

    # No AP legend → page switch chassis first (stronger than mixed-file lean)
    if switch_lean == "Cisco":
        return {
            "vendor": "likely Cisco",
            "vendor_confidence": "likely",
            "vendor_model_guess": "",
            "evidence": f"no page AP legend; Cisco switch on page ({switch_evidence})",
        }
    if switch_lean == "Huawei":
        return {
            "vendor": "likely Huawei",
            "vendor_confidence": "likely",
            "vendor_model_guess": "",
            "evidence": f"no page AP legend; Huawei switch on page ({switch_evidence})",
        }

    # Then single-vendor file lean only
    if file_lean == "Cisco":
        return {
            "vendor": "likely Cisco",
            "vendor_confidence": "likely",
            "vendor_model_guess": "",
            "evidence": "no page AP legend; other pages in this file are Cisco-only",
        }
    if file_lean == "Huawei":
        return {
            "vendor": "likely Huawei",
            "vendor_confidence": "likely",
            "vendor_model_guess": "",
            "evidence": "no page AP legend; other pages in this file are Huawei-only",
        }
    return {
        "vendor": "unknown",
        "vendor_confidence": "none",
        "vendor_model_guess": "",
        "evidence": "no AP vendor legend on page and no clear switch/file lean",
    }


def _vendor_worker_count(drawing_count: int) -> int:
    if drawing_count <= 1:
        return 1
    raw = (os.environ.get("VISIO_02B_WORKERS") or os.environ.get("VISIO_02A_WORKERS") or "").strip()
    if raw.isdigit():
        return max(1, min(int(raw), drawing_count))
    cpu = os.cpu_count() or 4
    return max(1, min(drawing_count, max(2, min(8, cpu))))


def _read_vendor_drawing(path_str: str) -> dict:
    """Read one drawing in a worker. Classification stays in the parent, in file order."""
    here = Path(__file__).resolve().parent
    if str(here) not in sys.path:
        sys.path.insert(0, str(here))
    import visio_extract_core as visio

    try:
        pages, _reader = visio.read_drawing(Path(path_str))
        return {"ok": True, "path": path_str, "pages": pages, "error": ""}
    except Exception as exc:
        return {"ok": False, "path": path_str, "pages": [], "error": str(exc)}


def collect_vendor_rows(visio, folder: Path) -> tuple[list[dict], list[str]]:
    drawings, notes = visio.current_drawings(folder)
    rows: list[dict] = []
    total = len(drawings)
    workers = _vendor_worker_count(total)
    loaded: list[dict | None] = [None] * total
    if workers == 1:
        for index, drawing in enumerate(drawings):
            print(f"Reading {index + 1}/{total}: {drawing.name}", flush=True)
            loaded[index] = _read_vendor_drawing(str(drawing))
    else:
        print(f"02b reading {total} drawing(s) with {workers} worker(s)", flush=True)
        done_n = 0
        try:
            with ProcessPoolExecutor(max_workers=workers) as pool:
                future_map = {
                    pool.submit(_read_vendor_drawing, str(drawing)): index
                    for index, drawing in enumerate(drawings)
                }
                for fut in as_completed(future_map):
                    index = future_map[fut]
                    loaded[index] = fut.result()
                    done_n += 1
                    print(f"Reading {done_n}/{total}: {Path(loaded[index]['path']).name}", flush=True)
        except Exception as exc:
            print(f"02b parallel read failed ({exc}); reading one file at a time", flush=True)
            loaded = [None] * total
            for index, drawing in enumerate(drawings):
                print(f"Reading {index + 1}/{total}: {drawing.name}", flush=True)
                loaded[index] = _read_vendor_drawing(str(drawing))

    for index, drawing in enumerate(drawings, 1):
        payload = loaded[index - 1] or {"ok": False, "pages": [], "error": "worker returned nothing"}
        if not payload.get("ok"):
            notes.append(f"{drawing}: {payload.get('error') or 'read failed'}")
            continue
        pages = payload.get("pages") or []

        # Skip marked / floor-plan pages like Visio.py
        usable = []
        for page in pages:
            page_name = page.get("name") or ""
            if visio.MARKED.search(page_name):
                notes.append(f"{drawing}: skipped page {page_name}, marked (old)/(decom)/(discom)")
                continue
            if visio.FLOOR_PAGE.search(page_name):
                notes.append(f"{drawing}: skipped page {page_name}, floor plan")
                continue
            usable.append(page)

        page_infos = []
        for page in usable:
            shapes = page.get("shapes") or []
            legend = detect_page_legends(shapes)
            switch_lean, switch_evidence = detect_page_switch_lean(shapes)
            aps = find_page_aps(visio, shapes)
            page_infos.append(
                {
                    "page": page.get("name") or "",
                    "page_index": page.get("index") or "",
                    "legend": legend,
                    "switch_lean": switch_lean,
                    "switch_evidence": switch_evidence,
                    "aps": aps,
                }
            )

        lean = file_majority_vendor([p["legend"]["legend"] for p in page_infos])

        for info in page_infos:
            legend = info["legend"]
            aps = info["aps"]
            n_aps = len(aps)
            for ap in aps:
                cls = classify_ap(
                    page_legend=legend["legend"],
                    page_ap_count=n_aps,
                    file_lean=lean,
                    switch_lean=info["switch_lean"],
                    switch_evidence=info["switch_evidence"],
                    legend_models=legend["models"],
                    cisco_hits=legend["cisco_hits"],
                    huawei_hits=legend["huawei_hits"],
                )
                rows.append(
                    {
                        "source_file": str(drawing),
                        "page": info["page"],
                        "page_index": info["page_index"],
                        "shape_id": ap["shape_id"],
                        "ap_name": ap["ap_name"],
                        "ap_text": ap["ap_text"],
                        "vendor": cls["vendor"],
                        "vendor_confidence": cls["vendor_confidence"],
                        "vendor_model_guess": cls["vendor_model_guess"],
                        "page_legend": legend["legend"],
                        "page_ap_count": n_aps,
                        "cisco_legend_hits": "; ".join(legend["cisco_hits"]),
                        "huawei_legend_hits": "; ".join(legend["huawei_hits"]),
                        "evidence": cls["evidence"],
                    }
                )
    return rows, notes


def _vendor_fill(vendor: str):
    v = (vendor or "").lower()
    if v == "cisco":
        return FILL_CISCO
    if v == "huawei":
        return FILL_HUAWEI
    if v.startswith("likely"):
        return FILL_LIKELY
    if v == "ambiguous":
        return FILL_AMBIG
    return FILL_UNKNOWN


def write_excel(path: Path, rows: list[dict], notes: list[str], meta: dict) -> Path:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "Visio-only AP vendor (legend-based; no LLDP)"
    summary["A1"].font = BOLD
    summary["A2"] = f"Folder: {meta.get('folder', '')}"
    summary["A3"] = f"APs: {len(rows)}"
    counts = Counter(r.get("vendor") for r in rows)
    summary["A5"] = "Vendor counts"
    summary["A5"].font = BOLD
    r = 6
    for key in (
        "Cisco",
        "Huawei",
        "likely Cisco",
        "likely Huawei",
        "ambiguous",
        "unknown",
    ):
        summary.cell(r, 1, key)
        summary.cell(r, 2, counts.get(key, 0))
        summary.cell(r, 1).fill = _vendor_fill(key)
        r += 1
    summary["A13"] = (
        "Confirmed Cisco/Huawei = single-vendor AP legend/SKU on the page "
        "(e.g. C9130AXI-S AP, 2802I, Huawei 8771). "
        "ambiguous = both Cisco and Huawei AP legends on the same page. "
        "likely* = no AP legend; inferred from Cisco/Huawei switch chassis on the "
        "page, or from other pages only when the whole file is single-vendor. "
        "unknown = no Visio AP/switch vendor signal."
    )
    summary.merge_cells("A13:F13")
    summary.column_dimensions["A"].width = 28
    summary.column_dimensions["B"].width = 12

    ws = wb.create_sheet("AP vendors", 0)
    for col, name in enumerate(COLUMNS, 1):
        cell = ws.cell(1, col, name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for row_i, row in enumerate(rows, 2):
        for col, name in enumerate(COLUMNS, 1):
            ws.cell(row_i, col, row.get(name, ""))
        ws.cell(row_i, COLUMNS.index("vendor") + 1).fill = _vendor_fill(
            str(row.get("vendor") or "")
        )
    widths = {
        "source_file": 56,
        "page": 36,
        "ap_name": 40,
        "ap_text": 40,
        "vendor": 16,
        "vendor_confidence": 16,
        "vendor_model_guess": 16,
        "page_legend": 14,
        "cisco_legend_hits": 36,
        "huawei_legend_hits": 36,
        "evidence": 56,
    }
    for col, name in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(col)].width = widths.get(name, 12)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(1, len(rows) + 1)}"
    ws.freeze_panes = "A2"

    # Page legend overview
    pages_sheet = wb.create_sheet("Page legends")
    page_cols = [
        "source_file",
        "page",
        "page_legend",
        "page_ap_count",
        "cisco_hits",
        "huawei_hits",
        "models",
    ]
    for col, name in enumerate(page_cols, 1):
        cell = pages_sheet.cell(1, col, name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    # rebuild unique pages from rows
    seen = set()
    ri = 2
    for row in rows:
        key = (row["source_file"], row["page"])
        if key in seen:
            continue
        seen.add(key)
        pages_sheet.cell(ri, 1, row["source_file"])
        pages_sheet.cell(ri, 2, row["page"])
        pages_sheet.cell(ri, 3, row["page_legend"])
        pages_sheet.cell(ri, 4, row["page_ap_count"])
        pages_sheet.cell(ri, 5, row.get("cisco_legend_hits") or "")
        pages_sheet.cell(ri, 6, row.get("huawei_legend_hits") or "")
        pages_sheet.cell(ri, 7, row.get("vendor_model_guess") or "")
        ri += 1
    for col in range(1, 8):
        pages_sheet.column_dimensions[get_column_letter(col)].width = 28

    note_sheet = wb.create_sheet("Notes")
    note_sheet["A1"] = "Notes"
    note_sheet["A1"].font = BOLD
    for i, note in enumerate(notes[:500], 2):
        note_sheet.cell(i, 1, note)
    note_sheet.column_dimensions["A"].width = 100

    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_new{path.suffix}")
        wb.save(alt)
        print(f"Excel is open; saved as {alt}")
        return alt


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder_pos", nargs="?", default=None)
    parser.add_argument("--folder", default=None)
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args(argv)

    folder = Path(args.folder_pos or args.folder or DEFAULT_FOLDER)
    if not folder.is_absolute():
        folder = HERE / folder
    out = Path(args.out)
    if not out.is_absolute():
        out = HERE / out

    visio = _load_visio()
    print(f"Folder: {folder}")
    print(f"Output: {out}")
    rows, notes = collect_vendor_rows(visio, folder)
    saved = write_excel(
        out,
        rows,
        notes,
        {"folder": str(folder)},
    )
    counts = Counter(r.get("vendor") for r in rows)
    print(f"APs: {len(rows)}")
    for key in (
        "Cisco",
        "Huawei",
        "likely Cisco",
        "likely Huawei",
        "ambiguous",
        "unknown",
    ):
        print(f"  {key}: {counts.get(key, 0)}")
    print(f"Wrote: {saved}")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
