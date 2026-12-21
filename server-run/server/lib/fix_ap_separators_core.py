# -*- coding: utf-8 -*-
"""04b — Fix AP name path separators (Visio text).

Standard form
-------------
  Site/Floor/Closet-Rack/APx-Description_with_underscores

Rules
-----
  - Path *before* APx: '_' or '/' → '/'; '-' inside Closet-Rack kept (e.g. C1-R1).
  - After APx + number: exactly one '-' before the description.
  - Description (safer rule): keep letters, digits, '_' and '-';
    spaces and other junk separators → '_'; collapse repeated '_'.
  - Auto-fix only when parse confidence is high (known floor token + clear AP#).
  - Does not change ports, switch text, or draw new shapes.

Usage (from scripts/04b_fix_ap_name_separators.py)
----------------------------------------------------
  python scripts\\04b_fix_ap_name_separators.py --file LGM-LAN.vsdx
  python scripts\\04b_fix_ap_name_separators.py --file LGM-LAN.vsdx --apply
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from common import FLOOR_TOKEN_RE, clean, display_name  # noqa: E402

DEFAULT_INVENTORY = ROOT / "output" / "02a_Visio_Inventory.xlsx"
DEFAULT_DRAWINGS = ROOT / "drawings"
DEFAULT_WORK = ROOT / "work" / "CDN"
DEFAULT_OUT = ROOT / "output" / "04b_AP_Separator_Fix.xlsx"
DEFAULT_LOG = ROOT / "output" / "04b_AP_Separator_Fix_log"
DEFAULT_LICENSE = ROOT / "Aspose.License.txt"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILL_OK = PatternFill("solid", fgColor="C6EFCE")
FILL_SKIP = PatternFill("solid", fgColor="FFEB9C")
BOLD = Font(bold=True)

# Hinge: AP + digits. Lookbehind-ish via leading sep or start.
# After the number: end, or a separator (incl. space) starting the description.
AP_HINGE_RE = re.compile(
    r"(?i)(?:^|(?<=[_/\-]))(?P<ap>AP)[-_ ]*(?P<num>\d{1,3})(?=(?:$|[-_/\s]))"
)
RACK_RE = re.compile(r"(?i)^R\d+[A-Z0-9]*$")
CLOSET_RACK_RE = re.compile(r"(?i)^(.+?)[_/\-](R\d+[A-Z0-9]*)$")


def _normalize_ap_description(desc: str) -> str:
    """Safer description cleanup after APx-.

    Keep letters, digits, '_' and '-' (hyphens inside the description stay).
    Spaces and other junk separators → '_'; collapse repeated '_'.
    """
    if not (desc or "").strip():
        return ""
    s = desc.strip()
    s = re.sub(r"\s+", " ", s)
    out: list[str] = []
    for ch in s:
        if ch.isalnum() or ch in "_-":
            out.append(ch)
        else:
            out.append("_")
    s = "".join(out)
    s = re.sub(r"_+", "_", s)
    return s.strip("_")


def _desc_alnum_key(text: str) -> str:
    """Letter/digit skeleton — must stay the same when only separators change."""
    return re.sub(r"[^A-Za-z0-9]+", "", text or "").upper()


def standardize_ap_separators(name: str) -> dict:
    """Return suggestion for Site/Floor/Closet-Rack/APx-desc form.

    Path before APx is separator-normalized; description uses the safer rule
    (keep alnum/_/- ; other separators → _).
    """
    original = display_name(name)
    empty = {
        "original": original,
        "suggested": original,
        "changed": False,
        "confidence": "none",
        "reason": "empty",
        "ap_token": "",
        "desc": "",
        "path": "",
    }
    if not original:
        return empty

    matches = list(AP_HINGE_RE.finditer(original))
    if not matches:
        return {
            **empty,
            "reason": "no AP number token (APx)",
            "confidence": "none",
        }
    if len(matches) > 1:
        return {
            **empty,
            "reason": "multiple AP number tokens — review manually",
            "confidence": "low",
        }

    m = matches[0]
    ap_start = m.start("ap")
    prefix = original[:ap_start].rstrip("_/-")
    num = m.group("num")
    ap_token = f"AP{num}"
    after = original[m.end("num") :]

    # Strip the single separator between APx and description (any of - _ / space)
    if after.startswith("-") or after.startswith("_") or after.startswith("/"):
        desc_raw = after[1:]
    elif after[:1].isspace():
        desc_raw = after.lstrip()
    else:
        desc_raw = after

    desc = _normalize_ap_description(desc_raw)
    # Safety: normalizer must not drop/alter letters or digits
    if desc_raw and _desc_alnum_key(desc_raw) != _desc_alnum_key(desc):
        return {
            **empty,
            "ap_token": ap_token,
            "desc": desc_raw,
            "path": prefix,
            "reason": "safety stop — description letters/digits would change",
            "confidence": "none",
        }

    path_parts = _parse_path_prefix(prefix)
    if path_parts is None:
        return {
            **empty,
            "ap_token": ap_token,
            "desc": desc,
            "path": prefix,
            "reason": "path before APx not confidently Site/Floor/Closet",
            "confidence": "low",
        }

    site, floor, closet = path_parts
    path = f"{site}/{floor}/{closet}" if closet else f"{site}/{floor}"
    suggested = f"{path}/{ap_token}"
    if desc:
        suggested = f"{suggested}-{desc}"

    # Normalize trivial whitespace around seps again
    suggested = display_name(suggested)

    if suggested == original:
        return {
            "original": original,
            "suggested": suggested,
            "changed": False,
            "confidence": "high",
            "reason": "already standard separators",
            "ap_token": ap_token,
            "desc": desc,
            "path": path,
        }

    reasons: list[str] = []
    if "_" in prefix or "/" in prefix:
        reasons.append("path separators")
    if desc != desc_raw:
        reasons.append("description separators")
    if not reasons:
        reasons.append("separators")

    return {
        "original": original,
        "suggested": suggested,
        "changed": True,
        "confidence": "high",
        "reason": "; ".join(reasons) + " normalized",
        "ap_token": ap_token,
        "desc": desc,
        "path": path,
    }


def _parse_path_prefix(prefix: str) -> tuple[str, str, str] | None:
    """Parse Site / Floor / Closet-Rack from prefix. None if not confident."""
    text = clean(prefix).strip("_/-")
    if not text:
        return None

    # Split path tokens on '_' or '/' only — keep '-' inside Closet-Rack (C1-R1).
    bits = [b for b in re.split(r"[_/]+", text) if b]

    if len(bits) < 2:
        return None

    site = bits[0]
    floor_i = None
    for i, bit in enumerate(bits[1:], start=1):
        if FLOOR_TOKEN_RE.match(bit):
            floor_i = i
            break
    if floor_i is None:
        return None

    floor = bits[floor_i].upper()
    closet_bits = bits[floor_i + 1 :]
    closet = _join_closet(closet_bits)
    if not site or not floor:
        return None
    # Majority have closet; allow missing closet (site/floor/APx only)
    return site, floor, closet


def _join_closet(bits: list[str]) -> str:
    if not bits:
        return ""
    if len(bits) == 1:
        one = bits[0]
        m = CLOSET_RACK_RE.match(one)
        if m:
            return f"{m.group(1)}-{m.group(2).upper()}"
        # C1/R1 inside one token already split by / earlier → may be two bits
        return one
    # e.g. C4, R2 → C4-R2
    if len(bits) == 2 and RACK_RE.match(bits[1]):
        return f"{bits[0]}-{bits[1].upper()}"
    # e.g. C1, R3R4 or TE, R1
    if RACK_RE.match(bits[-1]):
        head = "-".join(bits[:-1])
        return f"{head}-{bits[-1].upper()}"
    return "-".join(bits)


def _load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _header_map(row) -> dict[str, int]:
    out: dict[str, int] = {}
    for i, cell in enumerate(row):
        key = clean(cell)
        if key and key not in out:
            out[key] = i
            out[key.lower()] = i
    return out


def _cell(row, idx) -> str:
    if idx is None or idx >= len(row):
        return ""
    return clean(row[idx])


def load_inventory_aps(path: Path) -> list[dict]:
    """Load AP rows from 02a inventory (APs / Links / first sheet)."""
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet = None
    for name in ("APs", "Links", "AP", wb.sheetnames[0]):
        if name in wb.sheetnames:
            sheet = name
            break
    ws = wb[sheet]
    rows = ws.iter_rows(values_only=True)
    header = _header_map(next(rows))

    def col(*names: str) -> int | None:
        for n in names:
            if n in header:
                return header[n]
            if n.lower() in header:
                return header[n.lower()]
        return None

    i_ap = col("ap_name", "visio_ap_name", "text")
    i_file = col("source_file", "visio_source_file", "file")
    i_page = col("page", "visio_page")
    i_shape = col("ap_shape_id", "shape_id")
    i_page_idx = col("page_index")
    i_ap_text = col("ap_text", "text")
    if i_ap is None:
        wb.close()
        raise SystemExit(f"{path}: missing ap_name column (sheet {sheet})")

    out: list[dict] = []
    for row in rows:
        ap = _cell(row, i_ap)
        if not ap:
            continue
        out.append(
            {
                "visio_ap_name": ap,
                "ap_text": _cell(row, i_ap_text) or ap,
                "source_file": _cell(row, i_file),
                "page": _cell(row, i_page),
                "page_index": _cell(row, i_page_idx),
                "ap_shape_id": _cell(row, i_shape),
            }
        )
    wb.close()
    return out


def filter_by_file(rows: list[dict], file_filter: str) -> list[dict]:
    if not file_filter:
        return rows
    needle = file_filter.replace("\\", "/").lower()
    name_only = Path(file_filter).name.lower()
    out = []
    for r in rows:
        src = (r.get("source_file") or "").replace("\\", "/").lower()
        if needle in src or src.endswith(name_only) or Path(src).name.lower() == name_only:
            out.append(r)
    return out


def next_version_dir(base: Path) -> Path:
    base.mkdir(parents=True, exist_ok=True)
    n = 0
    while True:
        dest = base / f"V{n}"
        if not dest.exists():
            return dest
        n += 1


def write_report(path: Path, rows: list[dict], meta: dict) -> Path:
    wb = Workbook()
    s = wb.active
    s.title = "Summary"
    s["A1"] = "04b AP name separator fix — path + safer description"
    s["A1"].font = BOLD
    s["A2"] = f"Built: {meta.get('stamp')}"
    s["A3"] = f"Inventory: {meta.get('inventory')}"
    s["A4"] = f"File filter: {meta.get('file_filter') or '(all)'}"
    s["A5"] = f"Apply: {meta.get('apply')}"
    s["A6"] = f"CDN: {meta.get('cdn') or '(report only)'}"
    s["A8"] = (
        "Standard: Site/Floor/Closet-Rack/APx-Description. "
        "Path '_'→'/'; after APx one '-'; desc keeps alnum/_/- , other seps→'_'. "
        "Only high-confidence rewrites are applied."
    )
    stats = [
        ("Rows scanned", meta.get("scanned", 0)),
        ("High confidence changes", meta.get("will_fix", 0)),
        ("Already standard", meta.get("already_ok", 0)),
        ("Skipped low/none", meta.get("skipped", 0)),
        ("Applied OK", meta.get("applied", 0)),
        ("Apply failed", meta.get("failed", 0)),
    ]
    for i, (k, v) in enumerate(stats, 10):
        s.cell(i, 1, k)
        s.cell(i, 2, v)
    s.column_dimensions["A"].width = 72
    s.column_dimensions["B"].width = 16

    cols = [
        "action",
        "confidence",
        "reason",
        "original",
        "suggested",
        "ap_token",
        "desc",
        "path",
        "source_file",
        "page",
        "ap_shape_id",
        "apply_status",
        "skip_reason",
    ]
    ws = wb.create_sheet("Fixes", 1)
    for i, c in enumerate(cols, 1):
        cell = ws.cell(1, i, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(rows, 2):
        for ci, c in enumerate(cols, 1):
            cell = ws.cell(ri, ci, row.get(c, ""))
            if c == "action" and row.get(c) == "WILL_FIX":
                cell.fill = FILL_OK
            elif c == "action" and row.get(c) in {"SKIP", "ALREADY_OK"}:
                cell.fill = FILL_SKIP
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(48, len(c) + 4))
    ws.freeze_panes = "A2"
    ws.column_dimensions["D"].width = 42
    ws.column_dimensions["E"].width = 42

    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}")
        wb.save(alt)
        print(f"Excel locked; saved {alt.name}")
        return alt


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--inventory",
        default=str(DEFAULT_INVENTORY),
        help="02a Visio inventory Excel (default: output/02a_Visio_Inventory.xlsx)",
    )
    parser.add_argument(
        "--file",
        default="",
        help="Limit to one drawing (filename or path substring), e.g. LGM-LAN.vsdx",
    )
    parser.add_argument(
        "--out",
        default=str(DEFAULT_OUT),
        help="Report Excel path",
    )
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Write Visio text edits (default is report-only)",
    )
    parser.add_argument(
        "--cdn",
        default="auto",
        help='Working CDN folder. Default "auto" = next work/CDN/Vn snapshot of drawings/',
    )
    parser.add_argument(
        "--drawings",
        default=str(DEFAULT_DRAWINGS),
        help="Source drawings tree for snapshot",
    )
    parser.add_argument("--license", default=str(DEFAULT_LICENSE))
    parser.add_argument(
        "--include-low",
        action="store_true",
        help="List low-confidence rows in the report (still never auto-applied)",
    )
    args = parser.parse_args(argv)

    inv = Path(args.inventory)
    if not inv.is_file():
        raise SystemExit(
            f"Inventory not found: {inv}\nRun 02a first, or pass --inventory."
        )

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    aps = load_inventory_aps(inv)
    if args.file:
        aps = filter_by_file(aps, args.file)
        if not aps:
            raise SystemExit(f"No inventory rows matched --file {args.file!r}")

    report_rows: list[dict] = []
    will_fix: list[dict] = []
    already = skipped = 0

    for ap in aps:
        sug = standardize_ap_separators(ap["visio_ap_name"])
        action = "SKIP"
        if sug["changed"] and sug["confidence"] == "high":
            action = "WILL_FIX"
            will_fix.append({**ap, **sug})
        elif not sug["changed"] and sug["confidence"] == "high":
            action = "ALREADY_OK"
            already += 1
        else:
            skipped += 1
            if not args.include_low and sug["confidence"] != "high":
                # still record skips when filtering one file — easier to debug
                if not args.file:
                    continue

        report_rows.append(
            {
                "action": action,
                "confidence": sug["confidence"],
                "reason": sug["reason"],
                "original": sug["original"],
                "suggested": sug["suggested"],
                "ap_token": sug.get("ap_token") or "",
                "desc": sug.get("desc") or "",
                "path": sug.get("path") or "",
                "source_file": ap.get("source_file") or "",
                "page": ap.get("page") or "",
                "ap_shape_id": ap.get("ap_shape_id") or "",
                "apply_status": "",
                "skip_reason": "",
            }
        )

    cdn_work = ""
    applied = failed = 0
    events: list[dict] = []

    if args.apply:
        if not will_fix:
            print("Nothing high-confidence to apply.")
        else:
            drawings = Path(args.drawings)
            if (args.cdn or "").strip().lower() in {"", "auto", "next"}:
                cdn_path = next_version_dir(DEFAULT_WORK)
                if not drawings.is_dir():
                    raise SystemExit(f"Drawings folder not found: {drawings}")
                print(f"Snapshot drawings -> {cdn_path}")
                shutil.copytree(drawings, cdn_path)
            else:
                cdn_path = Path(args.cdn)
                if not cdn_path.is_dir():
                    raise SystemExit(f"--cdn not found: {cdn_path}")
            cdn_work = str(cdn_path)

            K = _load_module("modify_logic_sep", HERE / "modify_logic.py")
            # Same combined-label safety used by step 04 (never rewrite switch boxes).
            try:
                av = _load_module("apply_visio_core_sep", HERE / "apply_visio_core.py")
                if hasattr(av, "_patch_keepstyle_combined_ap_labels"):
                    av._patch_keepstyle_combined_ap_labels(K)
                    print("  KeepStyle combined-AP safety patch: ON")
            except Exception as exc:
                print(f"  warning: KeepStyle patch not applied ({exc})")

            apply_rows = []
            for item in will_fix:
                if not item.get("ap_shape_id"):
                    failed += 1
                    events.append(
                        {
                            "action": "skip",
                            "reason": "missing ap_shape_id",
                            "ap": item["original"],
                        }
                    )
                    continue
                suggested = item["suggested"]
                if not re.search(r"(?i)(?<![A-Za-z0-9])AP\d{1,3}", suggested or ""):
                    failed += 1
                    events.append(
                        {
                            "action": "skip",
                            "reason": "suggested name missing APx token",
                            "ap": item["original"],
                            "suggested": suggested,
                        }
                    )
                    continue
                # Prefer live-style ap_text (may be space-joined 2-line); apply reads
                # the real shape text and refuses shapes with no APx token.
                # Prefix MUST match modify_logic.REC_AP_PREFIX exactly, or
                # extract_recommended_ap() returns "" and KeepStyle wipes the shape.
                page_name = item.get("page") or ""
                apply_rows.append(
                    {
                        "visio_ap_name": item["original"],
                        "ap_text": item.get("ap_text") or item["original"],
                        "visio_source_file": item.get("source_file") or "",
                        # apply_visio_edits / disk-verify read visio_page (shape ids
                        # are reused across pages — wrong page ⇒ false verify fail).
                        "page": page_name,
                        "visio_page": page_name,
                        "page_index": item.get("page_index") or "",
                        "ap_shape_id": item["ap_shape_id"],
                        "will_edit_ap": True,
                        "will_edit_port": False,
                        "recommend_visio_ap_name": (
                            f"Update Visio AP name to match DNAC: {suggested}"
                        ),
                        "recommend_visio_port": "",
                        "dnac_ap_name": suggested,
                    }
                )

            if apply_rows:
                lic = Path(args.license) if args.license else None
                modified, fail_rows, notes, ev = K.apply_visio_edits(
                    apply_rows,
                    cdn_test=cdn_path,
                    prod_roots=[cdn_path, drawings],
                    license_path=lic if lic and lic.is_file() else None,
                    stamp=stamp,
                    inline_backup=True,
                )
                applied = len(modified)
                failed += len(fail_rows)
                events.extend(ev)
                for n in notes:
                    print(f"  note: {n}")

                # Stamp apply_status onto report rows
                mod_keys = {
                    (m.get("visio_ap_name") or m.get("ap_text") or "").strip()
                    for m in modified
                }
                fail_map = {
                    (f.get("visio_ap_name") or "").strip(): f.get("skip_reason") or ""
                    for f in fail_rows
                }
                for r in report_rows:
                    if r["action"] != "WILL_FIX":
                        continue
                    key = r["original"]
                    if key in mod_keys:
                        r["apply_status"] = "applied"
                    elif key in fail_map:
                        r["apply_status"] = "failed"
                        r["skip_reason"] = fail_map[key]
                    else:
                        r["apply_status"] = "not_attempted"

    meta = {
        "stamp": stamp,
        "inventory": str(inv),
        "file_filter": args.file,
        "apply": bool(args.apply),
        "cdn": cdn_work,
        "scanned": len(aps),
        "will_fix": len(will_fix),
        "already_ok": already,
        "skipped": skipped,
        "applied": applied,
        "failed": failed,
    }
    out_path = write_report(Path(args.out), report_rows, meta)
    log_stem = DEFAULT_LOG
    log_stem.parent.mkdir(parents=True, exist_ok=True)
    (log_stem.with_suffix(".json")).write_text(
        json.dumps({"meta": meta, "events": events}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    print("04b Fix AP name separators (path + safer description)")
    print(f"  Scanned:     {len(aps)}")
    print(f"  Will fix:    {len(will_fix)} (high confidence)")
    print(f"  Already OK:  {already}")
    print(f"  Skipped:     {skipped}")
    if args.apply:
        print(f"  Applied:     {applied}")
        print(f"  Failed:      {failed}")
        print(f"  CDN:         {cdn_work}")
    else:
        print("  Apply:       no (report only). Pass --apply to write Visio.")
    print(f"  Report:      {out_path}")
    print("DONE")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
