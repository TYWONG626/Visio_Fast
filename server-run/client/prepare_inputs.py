# -*- coding: utf-8 -*-
"""Turn raw controller drops into dated files, then pick one of each source.

Put the downloads in ``inputs/`` (or ``inputs/inbox/``):

- DNAC: ``Devices-12-03-2026.csv`` (csv is normal; xlsx is accepted and saved as csv)
- NCE:  ``2026_11_25_15_02_57deviceinfo.csv`` (or the same export as xlsx)
- LLDP: ``lldp-job-217.json``

DNAC is only renamed and dated. LLDP JSON is converted with
``data/LLDP/LLDP_JSON_to_Excel.py`` in this client folder. NCE is glued to
that LLDP Excel with ``data/NCE/merge_nce_ap_with_lldp.py``.

Dated copies go to ``inputs/by_date/YYYY-MM-DD/DNAC|NCE|LLDP/``. One file per
source per day; a second run the same day replaces that day's file. If a later
run drops only one source, the other two stay on their older days and are
still used. When several files of the same kind are left in the inbox, the
newest write time wins.

Mixed collection days are expected. The file names carry each source's own
day so step 01 can fill "Controller export collection day".
"""
from __future__ import annotations

import csv
import importlib.util
import json
import shutil
import sys
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent


def _first_existing(paths: list[Path]) -> Path:
    for path in paths:
        if path.exists():
            return path
    return paths[0]


# This client folder carries its own helpers, so a client-only PC can prepare files.
# An older full tree can still use the sibling server folder.
API_LIB = _first_existing(
    [
        HERE / "lib",
        HERE.parent / "Server" / "lib",
        HERE.parent / "server" / "lib",
    ]
)
LLDP_PY = _first_existing(
    [
        HERE / "data" / "LLDP" / "LLDP_JSON_to_Excel.py",
        HERE.parent / "Server" / "data" / "LLDP" / "LLDP_JSON_to_Excel.py",
        HERE.parent / "server" / "data" / "LLDP" / "LLDP_JSON_to_Excel.py",
    ]
)
NCE_PY = _first_existing(
    [
        HERE / "data" / "NCE" / "merge_nce_ap_with_lldp.py",
        HERE.parent / "Server" / "data" / "NCE" / "merge_nce_ap_with_lldp.py",
        HERE.parent / "server" / "data" / "NCE" / "merge_nce_ap_with_lldp.py",
    ]
)

SKIP_DIR_NAMES = {"by_date", "ready", "__pycache__"}


@dataclass
class Prepared:
    dnac: Path
    nce: Path
    lldp: Path
    notes: list[str] = field(default_factory=list)


def _load_module(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None or spec.loader is None:
        raise SystemExit(f"Cannot load {path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _mtime_day(path: Path) -> date:
    return datetime.fromtimestamp(path.stat().st_mtime).date()


def _mdy(day: date) -> str:
    return f"{day.month}-{day.day}-{day.year}"


def _parse_iso_day(text: str) -> date | None:
    text = (text or "").strip()
    if len(text) < 10:
        return None
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def _day_from_parsed(info: dict) -> date | None:
    return _parse_iso_day(str(info.get("export_date") or ""))


def _csv_header(path: Path) -> list[str]:
    try:
        with path.open(newline="", encoding="utf-8-sig") as fh:
            row = next(csv.reader(fh), [])
    except OSError:
        return []
    return [str(c or "").strip().lower() for c in row]


def _xlsx_sheets(path: Path) -> list[str]:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _classify(path: Path) -> str:
    """Return dnac, nce_raw, nce_glued, lldp_json, lldp_xlsx, or skip."""
    name = path.name.lower()
    if name.startswith("~$") or path.suffix.lower() == ".zip":
        return "skip"
    if path.suffix.lower() == ".json":
        if "lldp" in name or "job" in name:
            return "lldp_json"
        return "skip"
    if name.startswith("devices") or "dnac" in name:
        return "dnac"
    if "deviceinfo" in name:
        return "nce_raw"
    if "nce_ap_with_lldp" in name:
        return "nce_glued"
    if name.startswith("lldp_job") or name.startswith("lldp-job"):
        return "lldp_xlsx"
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        sheets = [s.lower() for s in _xlsx_sheets(path)]
        if any("neighbor" in s for s in sheets):
            return "lldp_xlsx"
        if any("nce ap" in s for s in sheets):
            return "nce_glued"
        return "nce_raw"
    if suffix == ".csv":
        header = set(_csv_header(path))
        if "device name" in header and ("device family" in header or "reachability" in header):
            return "dnac"
        if "manage ip address" in header or "esn" in header:
            return "nce_raw"
    return "skip"


def _inbox_files(inputs: Path) -> list[Path]:
    roots = [inputs]
    inbox = inputs / "inbox"
    if inbox.is_dir():
        roots.append(inbox)
    found: list[Path] = []
    for root in roots:
        for path in root.rglob("*"):
            if not path.is_file():
                continue
            if any(part in SKIP_DIR_NAMES for part in path.relative_to(root).parts):
                continue
            found.append(path)
    return found


def _newest(paths: list[Path]) -> Path:
    return max(paths, key=lambda p: (p.stat().st_mtime, p.name))


def _empty_dir(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.iterdir():
        if old.is_file() and not old.name.startswith("~$"):
            old.unlink()


def _xlsx_to_csv(src: Path, dest: Path) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(src, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        with dest.open("w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.writer(fh)
            for row in ws.iter_rows(values_only=True):
                writer.writerow(["" if cell is None else cell for cell in row])
    finally:
        wb.close()


def _publish_dnac(src: Path, day: date, folder: Path) -> Path:
    _empty_dir(folder)
    dest = folder / f"Devices-{_mdy(day)}.csv"
    if src.suffix.lower() == ".csv":
        shutil.copy2(src, dest)
    else:
        _xlsx_to_csv(src, dest)
    return dest


def _lldp_xlsx_meta(path: Path) -> tuple[date | None, str]:
    """Collection day and job id stored on the converted Devices sheet."""
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Devices" not in wb.sheetnames:
            return None, ""
        rows = wb["Devices"].iter_rows(values_only=True)
        header = [str(cell or "").strip().lower() for cell in (next(rows, []) or [])]
        if "collected_at" not in header:
            return None, ""
        at_i = header.index("collected_at")
        job_i = header.index("job_id") if "job_id" in header else None
        days: list[date] = []
        job = ""
        for row in rows:
            if at_i < len(row):
                day = _parse_iso_day(str(row[at_i] or ""))
                if day:
                    days.append(day)
            if job_i is not None and job_i < len(row) and row[job_i] not in (None, ""):
                job = str(row[job_i]).strip()
        if not days:
            return None, job
        return max(days), job
    finally:
        wb.close()


def _lldp_json_meta(path: Path) -> tuple[date | None, str]:
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None, ""
    day = _parse_iso_day(str(payload.get("exported_at") or ""))
    job = str(payload.get("collection_job_id") or "").strip()
    doc = payload.get("lldp_document") or {}
    if not job:
        job = str(doc.get("collector_job_id") or "").strip()
    return day, job


def _write_switch_map(dnac: Path | None, nce: Path | None, dest: Path, lldp_mod) -> Path | None:
    mapping: dict[str, str] = {}
    for path in (dnac, nce):
        if path is None or not path.is_file():
            continue
        try:
            mapping.update(lldp_mod._names_from_table(path))
        except Exception as exc:
            print(f"NOTE: switch names skipped in {path.name}: {exc}")
    if not mapping:
        return None
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Devices"
    ws.append(["Switch name", "Switch IP"])
    for ip, name in sorted(mapping.items()):
        ws.append([name, ip])
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def _convert_lldp_json(src: Path, day: date, job: str, folder: Path, switch_map: Path | None) -> Path:
    if not LLDP_PY.is_file():
        raise SystemExit(f"LLDP converter not found: {LLDP_PY}")
    _empty_dir(folder)
    job_bit = job or "0"
    dest = folder / f"LLDP_job_{job_bit}-{_mdy(day)}.xlsx"
    argv = ["--json", str(src), "--out", str(dest)]
    if switch_map is not None:
        argv += ["--switch-map", str(switch_map)]
    mod = _load_module(LLDP_PY, "lldp_json_to_excel")
    rc = int(mod.main(argv) or 0)
    if rc != 0 or not dest.is_file():
        raise SystemExit(f"LLDP JSON conversion failed for {src.name}")
    shutil.copy2(src, folder / f"lldp-job-{job_bit}.json")
    return dest


def _archive_lldp_xlsx(src: Path, day: date, job: str, folder: Path) -> Path:
    _empty_dir(folder)
    job_bit = job or "0"
    dest = folder / f"LLDP_job_{job_bit}-{_mdy(day)}.xlsx"
    shutil.copy2(src, dest)
    return dest


def _merge_nce(nce_src: Path, lldp_xlsx: Path, day: date, folder: Path) -> Path:
    if not NCE_PY.is_file():
        raise SystemExit(f"NCE merge script not found: {NCE_PY}")
    _empty_dir(folder)
    dest = folder / f"NCE_AP_with_LLDP-{_mdy(day)}.xlsx"
    mod = _load_module(NCE_PY, "merge_nce_ap_with_lldp")
    rc = int(mod.main(["--nce", str(nce_src), "--lldp", str(lldp_xlsx), "--out", str(dest)]) or 0)
    if rc != 0 or not dest.is_file():
        raise SystemExit(f"NCE merge failed for {nce_src.name}")
    return dest


def _ensure_api_lib() -> None:
    needed = (
        API_LIB / "source_manifest.py",
        API_LIB / "resolve_by_date_inputs.py",
        LLDP_PY,
        NCE_PY,
    )
    missing = [str(path) for path in needed if not path.is_file()]
    if missing:
        raise SystemExit(
            "This client folder is missing the prepare helpers:\n  "
            + "\n  ".join(missing)
            + "\nCopy the whole client folder, including lib and data."
        )
    if str(API_LIB) not in sys.path:
        sys.path.insert(0, str(API_LIB))


def prepare(inputs: Path) -> Prepared:
    """Archive whatever is new in ``inputs``, then return the newest of each source."""
    _ensure_api_lib()
    from source_manifest import parse_dnac_filename, parse_lldp_filename, parse_nce_filename
    from resolve_by_date_inputs import resolve_controller_inputs

    inputs = Path(inputs)
    inputs.mkdir(parents=True, exist_ok=True)
    by_date = inputs / "by_date"
    notes: list[str] = []

    groups: dict[str, list[Path]] = {
        "dnac": [],
        "nce_raw": [],
        "nce_glued": [],
        "lldp_json": [],
        "lldp_xlsx": [],
    }
    for path in _inbox_files(inputs):
        kind = _classify(path)
        if kind in groups:
            groups[kind].append(path)

    chosen: dict[str, Path | None] = {}
    for kind, paths in groups.items():
        if not paths:
            chosen[kind] = None
            continue
        best = _newest(paths)
        chosen[kind] = best
        for other in paths:
            if other != best:
                notes.append(f"Ignored older {kind}: {other.name} (using {best.name})")

    lldp_json = chosen["lldp_json"]
    lldp_xlsx = chosen["lldp_xlsx"]
    if lldp_json and lldp_xlsx:
        if lldp_xlsx.stat().st_mtime > lldp_json.stat().st_mtime:
            notes.append(f"Ignored older LLDP JSON {lldp_json.name} (using {lldp_xlsx.name})")
            lldp_json = None
        else:
            notes.append(f"Ignored older LLDP Excel {lldp_xlsx.name} (using {lldp_json.name})")
            lldp_xlsx = None

    nce_raw = chosen["nce_raw"]
    nce_glued = chosen["nce_glued"]
    if nce_raw and nce_glued:
        if nce_glued.stat().st_mtime > nce_raw.stat().st_mtime:
            notes.append(f"Ignored older NCE raw {nce_raw.name} (using {nce_glued.name})")
            nce_raw = None
        else:
            notes.append(f"Ignored older NCE workbook {nce_glued.name} (using {nce_raw.name})")
            nce_glued = None

    lldp_mod = _load_module(LLDP_PY, "lldp_json_to_excel") if lldp_json else None

    if lldp_json:
        src = lldp_json
        day, job = _lldp_json_meta(src)
        day = day or _mtime_day(src)
        switch_from = [p for p in (chosen["dnac"], nce_raw) if p is not None]
        switch_map = None
        if lldp_mod is not None:
            switch_map = _write_switch_map(
                chosen["dnac"],
                nce_raw,
                by_date / "_switch_map.xlsx",
                lldp_mod,
            )
        if not switch_from:
            notes.append("LLDP JSON converted without a new DNAC/NCE file; switch names use the saved map and earlier exports.")
        archived = _convert_lldp_json(src, day, job, by_date / day.isoformat() / "LLDP", switch_map)
        notes.append(f"LLDP JSON {src.name} -> {archived.relative_to(inputs)}")
    elif lldp_xlsx:
        src = lldp_xlsx
        day, job = _lldp_xlsx_meta(src)
        if day is None:
            day = _day_from_parsed(parse_lldp_filename(src)) or _mtime_day(src)
        archived = _archive_lldp_xlsx(src, day, job, by_date / day.isoformat() / "LLDP")
        notes.append(f"LLDP Excel {src.name} -> {archived.relative_to(inputs)}")

    if nce_raw:
        src = nce_raw
        day = _day_from_parsed(parse_nce_filename(src)) or _mtime_day(src)
        resolved_now = resolve_controller_inputs(by_date)
        lldp_path = resolved_now.lldp.path
        if lldp_path is None:
            raise SystemExit(
                "NCE raw export is present, but there is no LLDP Excel to glue it to. "
                "Add the LLDP JSON (or an already converted LLDP Excel) and run again."
            )
        archived = _merge_nce(src, lldp_path, day, by_date / day.isoformat() / "NCE")
        notes.append(f"NCE {src.name} + {lldp_path.name} -> {archived.relative_to(inputs)}")
    elif nce_glued:
        src = nce_glued
        day = _day_from_parsed(parse_nce_filename(src)) or _mtime_day(src)
        folder = by_date / day.isoformat() / "NCE"
        _empty_dir(folder)
        dest = folder / f"NCE_AP_with_LLDP-{_mdy(day)}.xlsx"
        shutil.copy2(src, dest)
        notes.append(f"NCE (already glued) {src.name} -> {dest.relative_to(inputs)}")

    if chosen["dnac"]:
        src = chosen["dnac"]
        assert src is not None
        day = _day_from_parsed(parse_dnac_filename(src)) or _mtime_day(src)
        archived = _publish_dnac(src, day, by_date / day.isoformat() / "DNAC")
        notes.append(f"DNAC {src.name} -> {archived.relative_to(inputs)}")

    resolved = resolve_controller_inputs(by_date)
    missing = [
        label
        for label, item in (("DNAC", resolved.dnac), ("NCE", resolved.nce), ("LLDP", resolved.lldp))
        if item.path is None
    ]
    for note in notes:
        print(note)
    for note in resolved.notes:
        print(note)
    if missing:
        raise SystemExit(
            "Missing "
            + ", ".join(missing)
            + " after prepare. Drop that raw file into inputs and run again. "
            + "A later run may omit a source only after it has been archived once."
        )
    assert resolved.dnac.path and resolved.nce.path and resolved.lldp.path
    print("Using (newest day of each source; mixed days are allowed):")
    print(f"  DNAC {resolved.dnac.path}")
    print(f"  NCE  {resolved.nce.path}")
    print(f"  LLDP {resolved.lldp.path}")
    return Prepared(resolved.dnac.path, resolved.nce.path, resolved.lldp.path, notes)


def main() -> int:
    inputs = HERE / "inputs"
    if len(sys.argv) > 1:
        inputs = Path(sys.argv[1])
    prepare(inputs)
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
