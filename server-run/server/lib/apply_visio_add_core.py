# -*- coding: utf-8 -*-
"""04a — Visio update with space-tolerant ports + draw missing (reachable) APs.

Extends the step-04 pipeline:
1. Snapshot drawings → work/CDN/Vn
2. Compare catalog vs Visio + alignment worklist
3. Apply safe AP name / port text edits (port regex allows Visio spaces like TE2/0/ 48)
4. For ADD_TO_VISIO rows (controller reachable): clone a peer AP label on the
   suggested page. Omit bottom reference-location lines. If the page has no
   free slot, rename current page to \"(a)\", create overflow page \"(b)\", and
   place new APs there.

Does not delete shapes. Unreachable catalog APs are never drawn.
"""

from __future__ import annotations

import json
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import apply_visio_core as A  # noqa: E402
from align_worklist import is_controller_reachable  # noqa: E402

BOLD = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")

AP_LINE = re.compile(r"(?i)\bAP\d+\b")
IP_LINE = re.compile(r"\b\d{1,3}(?:\.\d{1,3}){3}\b")
PORT_LINE = re.compile(
    r"(?i)\b(?:TE|GE|GI|TW|TWE|FI|MU|FA|XGE|TenGigabitEthernet|GigabitEthernet)"
    r"\s*\d+(?:\s*/\s*\d+){1,3}"
)
LOC_LINE = re.compile(
    r"(?i)^[A-Z0-9_-]+/\d*[A-Z]*F?/[^/\n]+/.+"
)
MARGIN = 0.15
# Below this free height (inches) we treat the page as full → overflow (b)
MIN_FREE_BOTTOM = 0.35


def _pure(shape) -> str:
    try:
        return (shape.get_pure_text() or "").replace("\r\n", "\n").replace("\r", "\n")
    except Exception:
        return ""


def _page_size(page) -> tuple[float, float]:
    width = height = 11.0
    try:
        width = float(page.page_sheet.page_props.page_width.value)
        height = float(page.page_sheet.page_props.page_height.value)
    except Exception:
        try:
            for cell in page.page_sheet.cells:
                name = (getattr(cell, "name", None) or "").upper()
                if name == "PAGEWIDTH":
                    width = float(cell.value)
                elif name == "PAGEHEIGHT":
                    height = float(cell.value)
        except Exception:
            pass
    return width, height


def _bbox(shape) -> tuple[float, float, float, float]:
    x = float(shape.x_form.pin_x.value)
    y = float(shape.x_form.pin_y.value)
    w = float(shape.x_form.width.value) or 1.0
    h = float(shape.x_form.height.value) or 0.5
    # Visio pin is often center
    return x - w / 2, y - h / 2, w, h


def _is_ap_label(text: str) -> bool:
    t = (text or "").strip()
    if not t or not AP_LINE.search(t):
        return False
    return "/" in t.splitlines()[0]


def _strip_reference_location(text: str) -> list[str]:
    """Keep AP name / IP+port / AP IP lines; drop trailing reference-location lines."""
    lines = []
    for raw in (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = raw.strip("\t ").rstrip()
        if not line:
            continue
        # Drop pure location paths that are not the AP hostname line
        if LOC_LINE.match(line) and not AP_LINE.search(line) and not IP_LINE.search(line):
            continue
        if re.search(r"(?i)\b(ref(erence)?\s*loc|physical\s*loc|floor\s*plan)\b", line):
            continue
        lines.append(line)
    return lines


def build_added_ap_text(
    template_text: str,
    *,
    ap_name: str,
    switch_name: str,
    port: str,
    ap_ip: str,
) -> str:
    """Build label like peers: AP name, (switch IP + port) or port, AP IP. No ref loc."""
    from modify_logic import to_visio_port_style

    tmpl = _strip_reference_location(template_text)
    port_s = to_visio_port_style(port) or (port or "").replace(" ", "")
    switch_ip = ""
    for line in tmpl[1:]:
        m = IP_LINE.search(line)
        if m and PORT_LINE.search(line):
            switch_ip = m.group(0)
            break
        if m and not switch_ip:
            switch_ip = m.group(0)

    lines: list[str] = [ap_name.strip()]
    if switch_ip and port_s:
        lines.append(f"{switch_ip} {port_s}")
    elif switch_name and port_s:
        lines.append(switch_name)
        lines.append(port_s)
    elif port_s:
        lines.append(port_s)
    elif switch_name:
        lines.append(switch_name)
    if ap_ip:
        lines.append(ap_ip.strip())
    out: list[str] = []
    for line in lines:
        p = (line or "").strip()
        if p and p not in out:
            out.append(p)
    return "\n".join(out[:4])


def _ap_shapes_on_page(page) -> list:
    out = []
    for shape in page.shapes:
        if _is_ap_label(_pure(shape)):
            out.append(shape)
    return out


def _overlaps(a, b, pad: float = MARGIN) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return not (
        ax + aw + pad <= bx
        or bx + bw + pad <= ax
        or ay + ah + pad <= by
        or by + bh + pad <= ay
    )


def find_free_slot(page, template_shape) -> tuple[float, float] | None:
    """Return PinX/PinY for a new AP under/ beside existing ones, or None if full."""
    page_w, page_h = _page_size(page)
    tw = float(template_shape.x_form.width.value) or 3.2
    th = float(template_shape.x_form.height.value) or 0.62
    occupied = [_bbox(s) for s in _ap_shapes_on_page(page)]
    if not occupied:
        return 1.5 + tw / 2, page_h - 1.5

    # Prefer stacking below the lowest AP that shares roughly the same column
    tx = float(template_shape.x_form.pin_x.value)
    column = [b for b in occupied if abs((b[0] + b[2] / 2) - tx) < max(1.0, tw)]
    if not column:
        column = occupied
    lowest = min(column, key=lambda b: b[1])  # smallest bottom y in Visio y-up? 
    # Visio: Y increases upward; "below" visually is smaller PinY
    pin_x = lowest[0] + lowest[2] / 2
    pin_y = lowest[1] - th / 2 - MARGIN
    candidate = (pin_x - tw / 2, pin_y - th / 2, tw, th)
    if pin_y - th / 2 > MIN_FREE_BOTTOM and not any(
        _overlaps(candidate, b) for b in occupied
    ):
        return pin_x, pin_y

    # Try a new column to the right of rightmost AP
    rightmost = max(occupied, key=lambda b: b[0] + b[2])
    pin_x = rightmost[0] + rightmost[2] + MARGIN + tw / 2
    pin_y = max(occupied, key=lambda b: b[1] + b[3])[1] + max(occupied, key=lambda b: b[1] + b[3])[3] / 2
    # Align to top of densest column
    top = max(occupied, key=lambda b: b[1] + b[3])
    pin_y = top[1] + top[3] / 2
    if pin_x + tw / 2 < page_w - 0.2:
        candidate = (pin_x - tw / 2, pin_y - th / 2, tw, th)
        if not any(_overlaps(candidate, b) for b in occupied):
            return pin_x, pin_y
    return None


def _base_page_name(name: str) -> str:
    return re.sub(r"\s*\(([a-z])\)\s*$", "", (name or "").strip(), flags=re.I).strip()


def ensure_overflow_page(diagram, src_page) -> object:
    """Rename src to (a) if needed; create empty same-size (b) page after it."""
    from aspose.diagram import Page

    base = _base_page_name(src_page.name)
    if not re.search(r"\(a\)\s*$", str(src_page.name), re.I):
        src_page.name = f"{base} (a)"
    overflow_name = f"{base} (b)"
    for p in diagram.pages:
        if str(p.name).strip().casefold() == overflow_name.casefold():
            return p
    new_page = Page()
    new_page.name = overflow_name
    try:
        new_page.page_sheet.copy(src_page.page_sheet)
    except Exception:
        new_page.copy(src_page)
        # Full copy brings shapes — remove AP labels so (b) starts empty for adds
        for shape in list(new_page.shapes):
            if _is_ap_label(_pure(shape)):
                try:
                    new_page.shapes.remove(shape)
                except Exception:
                    pass
    diagram.pages.add(new_page)
    try:
        # Place (b) right after (a)
        idx_a = None
        for i, p in enumerate(diagram.pages):
            if p is src_page or str(p.name) == str(src_page.name):
                idx_a = i
                break
        if idx_a is not None:
            new_page.move_to(idx_a + 1)
    except Exception:
        pass
    return new_page


def _next_shape_id(page) -> int:
    ids = []
    for s in page.shapes:
        try:
            ids.append(int(s.id))
        except Exception:
            pass
    return (max(ids) + 1) if ids else 1000


def _nearby_icon(page, template_shape, max_dist: float = 1.25):
    """Find a small non-AP-text shape near the template (AP icon), if separate."""
    tx = float(template_shape.x_form.pin_x.value)
    ty = float(template_shape.x_form.pin_y.value)
    best = None
    best_d = max_dist
    for shape in page.shapes:
        if shape is template_shape:
            continue
        try:
            if int(shape.id) == int(template_shape.id):
                continue
        except Exception:
            pass
        text = _pure(shape)
        if _is_ap_label(text):
            continue
        # Prefer little/no text (icon / foreign image)
        if text and len(text.strip()) > 8:
            continue
        try:
            w = float(shape.x_form.width.value)
            h = float(shape.x_form.height.value)
        except Exception:
            continue
        if w > 2.5 or h > 2.5:
            continue
        sx = float(shape.x_form.pin_x.value)
        sy = float(shape.x_form.pin_y.value)
        dist = ((sx - tx) ** 2 + (sy - ty) ** 2) ** 0.5
        if dist < best_d:
            best_d = dist
            best = shape
    return best


def clone_ap_label(page, template_shape, pin_x: float, pin_y: float, new_text: str):
    from aspose.diagram import Shape

    dx = float(pin_x) - float(template_shape.x_form.pin_x.value)
    dy = float(pin_y) - float(template_shape.x_form.pin_y.value)

    # Optional AP icon beside the label
    icon = _nearby_icon(page, template_shape)
    if icon is not None:
        ic = Shape()
        ic.copy(icon)
        ic.id = _next_shape_id(page)
        try:
            ic.x_form.pin_x.value = float(icon.x_form.pin_x.value) + dx
            ic.x_form.pin_y.value = float(icon.x_form.pin_y.value) + dy
        except Exception:
            ic.move(dx, dy)
        page.shapes.add(ic)

    ns = Shape()
    ns.copy(template_shape)
    ns.id = _next_shape_id(page)
    try:
        ns.x_form.pin_x.value = float(pin_x)
        ns.x_form.pin_y.value = float(pin_y)
    except Exception:
        try:
            ns.move_to(float(pin_x), float(pin_y))
        except Exception:
            ns.move(dx, dy)
    page.shapes.add(ns)
    # Write text (omit ref loc already in new_text)
    try:
        ns.replace_text(_pure(ns), new_text)
    except Exception:
        pass
    try:
        from modify_logic import _force_set_whole_text, _pure_text

        if _pure_text(ns) != new_text:
            _force_set_whole_text(ns, new_text)
    except Exception:
        try:
            ns.text.value = new_text
        except Exception:
            pass
    try:
        ns.refresh_data()
    except Exception:
        pass
    # Keep AP name text above the cloned icon (same Z-order rule as 04 edits).
    try:
        if icon is not None:
            icon.send_to_back()
    except Exception:
        pass
    try:
        ns.bring_to_front()
    except Exception:
        try:
            page.bring_to_front(ns)
        except Exception:
            pass
    return ns


def _resolve_page(diagram, page_name: str):
    if not page_name:
        return None
    target = page_name.strip().casefold()
    for p in diagram.pages:
        if (p.name or "").strip().casefold() == target:
            return p
    # allow (a) suffix match on base
    base = _base_page_name(page_name).casefold()
    for p in diagram.pages:
        if _base_page_name(p.name).casefold() == base:
            return p
    return None


def _pick_template(page, prefer_switch: str = ""):
    shapes = _ap_shapes_on_page(page)
    if not shapes:
        return None
    if prefer_switch:
        sw = prefer_switch.casefold()
        for s in shapes:
            if sw and sw in _pure(s).casefold():
                return s
    # Prefer richest multi-line label (name + IP + port)
    def score(s):
        t = _pure(s)
        return (t.count("\n"), 1 if PORT_LINE.search(t) else 0, 1 if IP_LINE.search(t) else 0, len(t))

    return max(shapes, key=score)


def _load_catalog_ips(catalog_path: Path) -> dict[str, str]:
    """Map normalized AP name → IP from 01 catalog Catalog/Presence sheet."""
    from openpyxl import load_workbook
    from modify_logic import normalize_name

    if not catalog_path.is_file():
        return {}
    wb = load_workbook(catalog_path, read_only=True, data_only=True)
    sheet = None
    for name in ("Catalog", "Presence"):
        if name in wb.sheetnames:
            sheet = wb[name]
            break
    if sheet is None:
        wb.close()
        return {}
    rows = sheet.iter_rows(values_only=True)
    header = [str(h or "").strip() for h in next(rows)]
    idx = {h.lower(): i for i, h in enumerate(header)}
    ap_i = idx.get("ap_name")
    ip_i = idx.get("ip") if "ip" in idx else idx.get("ip_candidates")
    out: dict[str, str] = {}
    if ap_i is None:
        wb.close()
        return out
    for row in rows:
        ap = str(row[ap_i] or "").strip()
        if not ap:
            continue
        ip = str(row[ip_i] or "").strip() if ip_i is not None else ""
        key = normalize_name(ap)
        if key and ip:
            out[key] = ip
    wb.close()
    return out


def resolve_add_targets(add_rows: list[dict], visio_aps: list[dict], cdn_work: Path, prod_roots: list[Path]) -> list[dict]:
    """Attach cdn file + page + template hints for each ADD_TO_VISIO row."""
    from modify_logic import resolve_under_cdn

    by_page: dict[tuple[str, str], list[dict]] = {}
    for ap in visio_aps or []:
        src = ap.get("source_file") or ap.get("visio_source_file") or ""
        page = ap.get("page") or ap.get("visio_page") or ""
        if src and page:
            by_page.setdefault((str(src), str(page)), []).append(ap)

    out = []
    for row in add_rows:
        site = (row.get("suggested_visio_site") or "").strip()
        page = (row.get("suggested_visio_page") or "").strip()
        # Find peer Visio AP on suggested page / same site
        peer = None
        if page:
            for (src, pg), aps in by_page.items():
                if pg.casefold() == page.casefold() or page.casefold() in pg.casefold():
                    peer = aps[0]
                    break
        if peer is None and site:
            for (src, pg), aps in by_page.items():
                if site.casefold() in src.casefold() or site.casefold() in pg.casefold():
                    peer = aps[0]
                    break
        if peer is None:
            # Fall back to any Visio AP sharing site token from AP name
            token = (row.get("dnac_ap_name") or "").split("/")[0].strip()
            if token:
                for ap in visio_aps or []:
                    if (ap.get("visio_ap_name") or "").upper().startswith(token.upper()):
                        peer = ap
                        break
        if peer is None:
            out.append({**row, "add_ok": False, "add_skip": "No Visio peer page/file to place AP"})
            continue
        src_file = peer.get("source_file") or peer.get("visio_source_file") or ""
        try:
            cdn_path = resolve_under_cdn(src_file, cdn_work, prod_roots)
        except Exception as exc:
            out.append({**row, "add_ok": False, "add_skip": f"Resolve file failed: {exc}"})
            continue
        out.append(
            {
                **row,
                "add_ok": True,
                "visio_source_file": src_file,
                "cdn_test_file": str(cdn_path),
                "target_page": peer.get("page") or peer.get("visio_page") or page,
                "template_ap_name": peer.get("visio_ap_name") or peer.get("ap_name") or "",
            }
        )
    return out


def apply_add_aps(
    add_rows: list[dict],
    *,
    cdn_work: Path,
    prod_roots: list[Path],
    license_path: Path | None,
    visio_aps: list[dict],
    catalog_path: Path | None = None,
) -> tuple[list[dict], list[dict], list[dict]]:
    """Clone missing reachable APs onto Visio. Returns (added, failed, events)."""
    from aspose.diagram import Diagram, SaveFileFormat
    from modify_logic import _apply_aspose_license, normalize_name

    _apply_aspose_license(license_path)
    ip_map = _load_catalog_ips(catalog_path) if catalog_path else {}
    if ip_map:
        enriched = []
        for row in add_rows:
            r = dict(row)
            if not (r.get("ip") or r.get("ip_candidates")):
                r["ip"] = ip_map.get(normalize_name(r.get("dnac_ap_name") or ""), "")
            enriched.append(r)
        add_rows = enriched
    prepared = resolve_add_targets(add_rows, visio_aps, cdn_work, prod_roots)
    by_file: dict[str, list[dict]] = {}
    failed: list[dict] = []
    for row in prepared:
        if not row.get("add_ok"):
            failed.append({**row, "skip_reason": row.get("add_skip") or "add skipped"})
            continue
        by_file.setdefault(row["cdn_test_file"], []).append(row)

    added: list[dict] = []
    events: list[dict] = []

    for file_path, rows in sorted(by_file.items()):
        path = Path(file_path)
        if not path.is_file():
            for row in rows:
                failed.append({**row, "skip_reason": f"CDN file missing: {path}"})
            continue
        from modify_logic import detach_hardlinked_drawing

        detach_hardlinked_drawing(path)
        try:
            diagram = Diagram(str(path))
        except Exception as exc:
            for row in rows:
                failed.append({**row, "skip_reason": f"Open failed: {exc}"})
            continue

        file_changed = False
        for row in rows:
            page = _resolve_page(diagram, row.get("target_page") or "")
            if page is None:
                failed.append({**row, "skip_reason": f"Page not found: {row.get('target_page')}"})
                continue
            template = _pick_template(page, prefer_switch=row.get("dnac_switch") or "")
            overflow_used = False
            if template is None:
                # try any page in file
                for p in diagram.pages:
                    template = _pick_template(p, prefer_switch=row.get("dnac_switch") or "")
                    if template is not None:
                        page = p
                        break
            if template is None:
                failed.append({**row, "skip_reason": "No template AP label on target page/file"})
                continue

            slot = find_free_slot(page, template)
            if slot is None:
                page = ensure_overflow_page(diagram, page)
                overflow_used = True
                # Place near top-left on empty/overflow page
                _pw, ph = _page_size(page)
                tw = float(template.x_form.width.value) or 3.2
                th = float(template.x_form.height.value) or 0.62
                existing = _ap_shapes_on_page(page)
                if existing:
                    slot = find_free_slot(page, existing[-1]) or (
                        float(existing[-1].x_form.pin_x.value),
                        float(existing[-1].x_form.pin_y.value) - th - MARGIN,
                    )
                else:
                    slot = (1.2 + tw / 2, ph - 1.2 - th / 2)

            pin_x, pin_y = slot
            new_text = build_added_ap_text(
                _pure(template),
                ap_name=row.get("dnac_ap_name") or "",
                switch_name=row.get("dnac_switch") or "",
                port=row.get("dnac_port") or "",
                ap_ip=(row.get("ip") or row.get("ip_candidates") or ""),
            )
            try:
                ns = clone_ap_label(page, template, pin_x, pin_y, new_text)
                file_changed = True
                rec = {
                    **row,
                    "added_shape_id": str(ns.id),
                    "added_page": page.name,
                    "overflow_page": "yes" if overflow_used else "no",
                    "added_text": new_text,
                    "template_text": _pure(template)[:240],
                    "visio_changes": [
                        {
                            "field": "add_ap",
                            "shape_id": str(ns.id),
                            "page": page.name,
                            "new": new_text,
                            "overflow": overflow_used,
                        }
                    ],
                }
                added.append(rec)
                events.append(
                    {
                        "action": "add_ap",
                        "file": str(path),
                        "ap": row.get("dnac_ap_name"),
                        "page": page.name,
                        "shape_id": str(ns.id),
                        "overflow": overflow_used,
                    }
                )
            except Exception as exc:
                failed.append({**row, "skip_reason": f"Add clone failed: {exc}"})
                events.append(
                    {
                        "action": "error",
                        "file": str(path),
                        "ap": row.get("dnac_ap_name"),
                        "error": str(exc),
                    }
                )

        if file_changed:
            diagram.save(str(path), SaveFileFormat.VSDX)
            events.append({"action": "save", "file": str(path)})

    return added, failed, events


def write_add_actions_workbook(
    path: Path,
    added: list[dict],
    failed: list[dict],
    meta: dict,
) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "04a Visio update — text edits + draw missing reachable APs"
    ws["A1"].font = BOLD
    ws["A2"] = f"CDN: {meta.get('cdn_test', '')}"
    ws["A3"] = f"Stamp: {meta.get('stamp', '')}"
    ws["A4"] = (
        "Port replace is space-tolerant (TE2/0/ 48). "
        "Missing reachable APs are cloned from a peer label; reference-location lines omitted. "
        "Full pages create overflow sheet (a)/(b)."
    )
    ws["A4"].fill = FILL_NOTE
    ws["A6"] = "added_to_visio"
    ws["B6"] = len(added)
    ws["A7"] = "add_failed"
    ws["B7"] = len(failed)

    cols = [
        "dnac_ap_name", "controller_status", "dnac_switch", "dnac_port",
        "cdn_test_file", "added_page", "overflow_page", "added_shape_id",
        "added_text", "suggested_visio_site", "suggested_visio_page", "human_action",
    ]
    wa = wb.create_sheet("Added APs")
    for i, c in enumerate(cols, 1):
        cell = wa.cell(1, i, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(added, 2):
        for ci, c in enumerate(cols, 1):
            wa.cell(ri, ci, row.get(c, ""))
    wf = wb.create_sheet("Add failed")
    fcols = cols + ["skip_reason"]
    for i, c in enumerate(fcols, 1):
        cell = wf.cell(1, i, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(failed, 2):
        for ci, c in enumerate(fcols, 1):
            wf.cell(ri, ci, row.get(c, ""))

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}")
        wb.save(alt)
        return alt


def main(argv: list[str] | None = None) -> int:
    """Run 04 pipeline then draw missing reachable APs."""
    parser_argv = list(argv or [])
    # Always skip re-link; 02a Excel is source of truth for inventory
    if "--skip-link" not in parser_argv:
        parser_argv = ["--skip-link", *parser_argv]

    # ---- Phase 1: same as 04 (compare + text edits) via apply_visio_core ----
    # We re-implement orchestration so we can hook ADD after classify.

    import argparse

    from align_worklist import write_alignment_logs, write_alignment_workbook

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--final", default=str(A.DEFAULT_FINAL))
    ap.add_argument("--visio-xlsx", default=str(A.DEFAULT_VISIO_XLSX))
    ap.add_argument("--skip-link", action="store_true")
    ap.add_argument("--cdn", default=str(A.DEFAULT_CDN_WORK))
    ap.add_argument("--skip-snapshot", action="store_true")
    ap.add_argument("--out-compare", default=str(ROOT / "output" / "03_Catalog_vs_Visio_Compare.xlsx"))
    ap.add_argument("--out-actions", default=str(ROOT / "output" / "04a_Visio_Update_Actions.xlsx"))
    ap.add_argument("--out-add-actions", default=str(ROOT / "output" / "04a_Visio_Add_Actions.xlsx"))
    ap.add_argument("--log-stem", default=str(ROOT / "output" / "04a_Visio_Update_log"))
    ap.add_argument("--license", default="")
    ap.add_argument("--no-apply", action="store_true")
    ap.add_argument("--no-add", action="store_true", help="Only text edits; do not clone missing APs")
    args = ap.parse_args(parser_argv)

    final_path = A._abs(Path(args.final))
    visio_xlsx = A._abs(Path(args.visio_xlsx))
    out_compare = A._abs(Path(args.out_compare))
    out_actions = A._abs(Path(args.out_actions))
    out_add = A._abs(Path(args.out_add_actions))
    log_stem = A._abs(Path(args.log_stem))
    license_path = Path(args.license) if args.license else A.DEFAULT_LICENSE
    if not license_path.is_file():
        license_path = None

    if not final_path.is_file():
        raise SystemExit(f"Catalog not found: {final_path}")
    if not A.DEFAULT_VISIO_FOLDER.is_dir():
        raise SystemExit(f"Visio source folder not found: {A.DEFAULT_VISIO_FOLDER}")

    if args.skip_snapshot:
        if (args.cdn or "").strip().lower() in {"", "auto", "next"}:
            raise SystemExit("--skip-snapshot requires an explicit existing --cdn folder")
        cdn_work = A._abs(Path(args.cdn))
        snapshot_created = False
    else:
        cdn_work, snapshot_created = A.resolve_cdn_work(args.cdn, A.DEFAULT_VISIO_FOLDER)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    print("04a Update Visio (ports + draw missing reachable APs)")
    print(f"  CDN: {cdn_work}" + (" (new snapshot)" if snapshot_created else ""))

    soft = A._load_module(A.COMPARE_SOFT_PY, "correct_visio_compare_soft")
    base = soft.B
    visio_aps = base.load_visio_rows(visio_xlsx)
    final_by_sheet = base.load_final_rows(final_path)
    result = soft.compare_all_with_soft_ports(visio_aps, final_by_sheet)
    result["visio_file"] = str(visio_xlsx)
    result["final_file"] = str(final_path)
    stats, compare_written = soft.write_workbook(out_compare, result)
    print(f"Wrote compare: {compare_written}")

    align_meta = {"stamp": stamp, "notes": [f"04a alignment; CDN={cdn_work}"]}
    align_xlsx = ROOT / "output" / "04a_Alignment_Worklist.xlsx"
    align_stem = ROOT / "output" / "04a_Alignment_Worklist"
    align_written = write_alignment_workbook(align_xlsx, result, align_meta)
    align_json, align_txt = write_alignment_logs(align_stem, result, align_meta)
    print(f"Wrote alignment: {align_written}")

    K = A._load_module(A.KEEPSTYLE_PY, "correct_visio_keepstyle")
    A._patch_keepstyle_combined_ap_labels(K)
    buckets = A.classify_for_correct(result["all_results"], K)
    good, apply_rows, skipped = buckets["good"], buckets["apply"], buckets["skipped"]

    for ap in result.get("unpaired_visio") or []:
        skipped.append(
            {
                "dnac_ap_name": "",
                "visio_ap_name": ap.get("visio_ap_name", ""),
                "visio_source_file": ap.get("source_file", ""),
                "paired": False,
                "skip_reason": "Visio-only AP",
            }
        )

    notes = [
        "04a: space-tolerant port replace + clone missing reachable APs.",
        "Inline __OLD_ backups off; use work/CDN/Vn to roll back.",
        "Reference-location lines are omitted on newly drawn APs.",
        "Full page → rename (a) and create (b) for overflow adds.",
    ]
    events: list[dict] = []
    modified: list[dict] = []
    failed: list[dict] = []
    eligible = len(apply_rows)

    if args.no_apply:
        notes.append("--no-apply: no text edits and no AP adds")
        skipped.extend({**r, "skip_reason": (r.get("skip_reason") or "") + "; --no-apply"} for r in apply_rows)
        apply_rows = []
    elif apply_rows:
        prod_roots = [p for p in (cdn_work, A.DEFAULT_VISIO_FOLDER) if p.exists()]
        modified, failed, seed_notes, events = K.apply_visio_edits(
            apply_rows,
            cdn_test=cdn_work,
            prod_roots=prod_roots,
            license_path=license_path,
            stamp=stamp,
            inline_backup=False,
        )
        notes.extend(seed_notes)
        skipped.extend(failed)

    # ---- Phase 2: draw missing reachable APs ----
    add_added: list[dict] = []
    add_failed: list[dict] = []
    add_candidates = [
        r
        for r in (result.get("alignment_buckets") or {}).get("ADD_TO_VISIO") or []
        if is_controller_reachable(r) is True
    ]
    # Enrich IP from catalog Presence fields if present on row
    if not args.no_apply and not args.no_add and add_candidates:
        prod_roots = [p for p in (cdn_work, A.DEFAULT_VISIO_FOLDER) if p.exists()]
        print(f"Add-AP candidates (reachable, missing on Visio): {len(add_candidates)}")
        add_added, add_failed, add_events = apply_add_aps(
            add_candidates,
            cdn_work=cdn_work,
            prod_roots=prod_roots,
            license_path=license_path,
            visio_aps=visio_aps,
            catalog_path=final_path,
        )
        events.extend(add_events)
        notes.append(f"Added {len(add_added)} AP label(s); add-failed {len(add_failed)}")
    elif args.no_add:
        notes.append("--no-add: skipped cloning missing APs")
    else:
        notes.append("No reachable ADD_TO_VISIO rows to draw")

    meta = {
        "stamp": stamp,
        "cdn_test": str(cdn_work),
        "cdn_source": str(A.DEFAULT_VISIO_FOLDER),
        "cdn_snapshot_created": snapshot_created,
        "compare_xlsx": str(compare_written),
        "visio_xlsx": str(visio_xlsx),
        "final_xlsx": str(final_path),
        "notes": notes,
        "counts": {
            "good": len(good),
            "modified": len(modified),
            "not_modified": len(skipped),
            "eligible_text_edits": eligible,
            "added_aps": len(add_added),
            "add_failed": len(add_failed),
            "alignment": result.get("alignment_counts") or {},
        },
        "alignment_xlsx": str(align_written),
    }
    actions_written = K.write_actions_workbook(out_actions, good, modified, skipped, meta)
    meta["actions_xlsx"] = str(actions_written)
    add_written = write_add_actions_workbook(out_add, add_added, add_failed, meta)
    json_path, txt_path = K.write_action_logs(log_stem, events, meta)

    print(f"Wrote actions: {actions_written}")
    print(f"Wrote add actions: {add_written}")
    print(f"Wrote log: {json_path}")
    print(f"Text modified: {len(modified)} | Added APs: {len(add_added)} | Add failed: {len(add_failed)}")
    print(f"CDN version folder: {cdn_work}")
    summary = {
        "compare_xlsx": str(compare_written),
        "actions_xlsx": str(actions_written),
        "add_actions_xlsx": str(add_written),
        "alignment_xlsx": str(align_written),
        "log_json": str(json_path),
        "cdn_version": str(cdn_work),
        "counts": meta["counts"],
    }
    print("DONE:", json.dumps(summary, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
