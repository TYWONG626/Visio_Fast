# -*- coding: utf-8 -*-
"""Run the full Fast pipeline (01 → 05) with Excel/logs under Results/.

Recommended production command (skips legacy spacing, runs 05 follow-up report)::

  python run_full_pipeline.py --skip-spacing

Steps
-----
  01          Build AP source catalog (DNAC / NCE / LLDP)
  02a         Extract Visio inventory from drawings/ → 02a_Visio_Inventory.xlsx
              (pre-edit read; later steps do not overwrite this file)
  02b         Classify Visio AP vendor
  03          Compare catalog vs 02a_Visio_Inventory.xlsx + alignment worklist
  04          Apply safe Visio AP/port edits → work/CDN/Vn (fresh snapshot of drawings/)
  05_spacing  Legacy spacing follow-up (optional; skipped by --skip-spacing)
  05          Coverage report from edited CDN + follow-up codes
              Also writes 02a_Visio_Inventory_from_Vn.xlsx from the edited CDN.
              Snapshot history is under ``Record/status_snapshots/``.

All generated workbooks / logs go to::

  <Fast>/Results

Usage
-----
  python run_full_pipeline.py --skip-spacing
  python run_full_pipeline.py --skip-spacing --soft --all
  python run_full_pipeline.py --skip-spacing --soft --all --no-SSP
  python run_full_pipeline.py
  python run_full_pipeline.py --skip-01 --skip-02a --skip-02b
  python run_full_pipeline.py --no-apply
  python run_full_pipeline.py --from 04
  python run_full_pipeline.py --only 05_spacing --version V3
  python run_full_pipeline.py --only 05
  python run_full_pipeline.py --file LGM-LAN.vsdx
  python run_full_pipeline.py --only-04 --ap-name
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SCRIPTS = ROOT / "scripts"
RESULTS = ROOT / "Results"
DRAWINGS = ROOT / "drawings"

_LIB = ROOT / "lib"
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))
try:
    from progress import emit as _progress_emit
except Exception:  # progress lines are best-effort; never block a run
    def _progress_emit(step, message, **kwargs):
        return None

STEPS = [
    "01",
    "02a",
    "02b",
    "03",
    "04",
    "05_spacing",
    "05",
]
# Hidden CLI aliases (mapped in _normalize_legacy_step_args).
_LEGACY_STEP_ALIASES = ("04_1", "05_1")
_STEP_CHOICES = STEPS + [s for s in _LEGACY_STEP_ALIASES if s not in STEPS]

SCRIPT_MAP = {
    "01": SCRIPTS / "01_build_ap_source_catalog.py",
    "02a": SCRIPTS / "02a_extract_visio_inventory.py",
    "02b": SCRIPTS / "02b_classify_visio_ap_vendor.py",
    "03": SCRIPTS / "03_compare_catalog_to_visio.py",
    "04": SCRIPTS / "04_update_visio_drawings.py",
    "05_spacing": SCRIPTS / "05_detect_spacing_problem.py",
    "05": SCRIPTS / "05_visio_followup_report.py",
}


def _run_py(script: Path, argv: list[str]) -> int:
    cmd = [sys.executable, "-u", str(script), *argv]
    print()
    print("=" * 72)
    print(f"RUN: {' '.join(cmd)}")
    print("=" * 72)
    t0 = time.time()
    proc = subprocess.run(cmd, cwd=str(ROOT))
    elapsed = time.time() - t0
    print(f"EXIT {proc.returncode}  ({elapsed / 60:.1f} min)")
    return int(proc.returncode or 0)


def parse_args(argv=None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument(
        "--results-dir",
        default=str(RESULTS),
        help="Where all Excel/logs are written (default: ./Results)",
    )
    p.add_argument(
        "--from",
        dest="from_step",
        choices=_STEP_CHOICES,
        default="01",
        help="Start from this step (default: 01)",
    )
    p.add_argument(
        "--only",
        choices=_STEP_CHOICES,
        default="",
        help="Run only this one step",
    )
    p.add_argument(
        "--only-04",
        action="store_true",
        help="Shorthand for --only 04",
    )
    p.add_argument(
        "--ap-name",
        action="store_true",
        help="04: apply only AP name fixes flagged in 03",
    )
    p.add_argument(
        "--ap-ip",
        action="store_true",
        help="04: apply only IP fixes flagged in 03",
    )
    p.add_argument(
        "--ap-port",
        action="store_true",
        help="04: apply only port fixes flagged in 03",
    )
    p.add_argument(
        "--path-separators",
        action="store_true",
        help="04: apply only _ vs / path fixes flagged in 03",
    )
    p.add_argument(
        "--all",
        action="store_true",
        help="04: apply all catalog-flagged fix types (name, IP, port, path separators)",
    )
    p.add_argument("--skip-01", action="store_true")
    p.add_argument("--skip-02a", action="store_true")
    p.add_argument("--skip-02b", action="store_true")
    p.add_argument("--skip-03", action="store_true")
    p.add_argument("--skip-04", action="store_true")
    p.add_argument(
        "--skip-spacing",
        action="store_true",
        help="Skip legacy 05_spacing and run 05 follow-up report (recommended full run)",
    )
    p.add_argument(
        "--skip-05",
        action="store_true",
        help="Alias for --skip-spacing (backward compatible)",
    )
    p.add_argument(
        "--skip-05-spacing",
        action="store_true",
        dest="skip_05_spacing",
        help="Skip legacy 05_spacing step",
    )
    p.add_argument("--skip-05-report", action="store_true", help="Do not run step 05 report")
    p.add_argument(
        "--only-04_1",
        action="store_true",
        dest="only_04_1",
        help=argparse.SUPPRESS,
    )
    p.add_argument(
        "--only-04-1",
        action="store_true",
        dest="only_04_1",
        help=argparse.SUPPRESS,
    )
    p.add_argument("--skip-04_1", action="store_true", help=argparse.SUPPRESS)
    p.add_argument("--skip-04-1", action="store_true", dest="skip_04_1", help=argparse.SUPPRESS)
    p.add_argument("--skip-05_1", action="store_true", help=argparse.SUPPRESS)
    p.add_argument(
        "--no-apply",
        action="store_true",
        help="Pass through to 04 (snapshot + Actions only; no Visio text write)",
    )
    p.add_argument(
        "--with-standardize",
        action="store_true",
        help="Pass through to 04 (slower AP path standardization)",
    )
    p.add_argument(
        "--soft",
        action="store_true",
        help="Shorthand: --soft-inventory, --trust-soft-port-links (03), plus --soft-apply (04).",
    )
    p.add_argument(
        "--soft-inventory",
        action="store_true",
        help="02a only: promote 3/4 readiness rows on Links (usually already default).",
    )
    p.add_argument(
        "--soft-apply",
        action="store_true",
        help="04 only: write soft Path A near-miss renames/ports.",
    )
    p.add_argument(
        "--trust-soft-port-links",
        action="store_true",
        help="03/05: treat 02a sheet Soft port links as certified Visio ports",
    )
    p.add_argument(
        "--allow-mixed-exports",
        action="store_true",
        help="Continue when DNAC/NCE/LLDP are from different export days (01 manifest).",
    )
    p.add_argument(
        "--file",
        default="",
        help="Pass through to 04 — limit Visio edits to one drawing",
    )
    p.add_argument(
        "--site",
        action="append",
        default=[],
        metavar="CODE",
        help="04: limit apply to site folder(s) (SSP, LGM, …). Repeat for multiple.",
    )
    p.add_argument(
        "--exclude",
        action="append",
        default=[],
        metavar="CODE",
        help="04: skip site folder(s). Repeatable. Or use --no-SSP.",
    )
    p.add_argument(
        "--all-sites",
        action="store_true",
        help="04: all site folders (default when no --site / --SSP / --no-SSP)",
    )
    p.add_argument(
        "--version",
        default="",
        help="Pass through to 05_spacing / 05 — force CDN Vn (default: latest)",
    )
    p.add_argument(
        "--drawings",
        default=str(DRAWINGS),
        help="Visio source folder for 02a/02b/04 (default: ./drawings; latest Visio D-M-YYYY bundle)",
    )
    p.add_argument(
        "--dnac",
        default="",
        help="01: explicit DNAC file path (skips data/DNAC glob and by_date resolver)",
    )
    p.add_argument(
        "--nce",
        default="",
        help="01: explicit NCE file path (skips data/NCE glob and by_date resolver)",
    )
    p.add_argument(
        "--lldp",
        default="",
        help="01: explicit LLDP file path (skips data/LLDP glob and by_date resolver)",
    )
    p.add_argument(
        "--all-visio-bundles",
        action="store_true",
        help="Scan every Visio D-M-YYYY folder under --drawings (legacy; default is latest bundle only).",
    )
    p.add_argument(
        "--no-by-date",
        action="store_true",
        help="Step 01: use data/DNAC,NCE,LLDP instead of data/by_date resolver",
    )
    p.add_argument(
        "--cdn",
        default="",
        help="04: working CDN version folder (default 'auto' = next work/CDN/Vn). "
        "The API passes an explicit per-job path so the edited snapshot lands "
        "inside the job's temp dir and is cleaned up with the job.",
    )
    return p.parse_args(argv)


def _apply_pipeline_flag_aliases(args: argparse.Namespace) -> None:
    if getattr(args, "all", False):
        args.ap_name = True
        args.ap_ip = True
        args.ap_port = True
        args.path_separators = True


def _normalize_legacy_step_args(args: argparse.Namespace) -> None:
    if getattr(args, "only_04_1", False):
        args.only_04 = True
    if getattr(args, "skip_04_1", False):
        args.skip_04 = True
    if args.only == "04_1":
        args.only = "04"
    if args.from_step == "04_1":
        args.from_step = "04"
    if args.only == "05_1":
        args.only = "05"
    if args.from_step == "05_1":
        args.from_step = "05"
    if args.only == "05" and args.skip_05_1:
        args.only = ""
    if args.skip_05:
        args.skip_spacing = True


def main(argv=None) -> int:
    raw = list(argv) if argv is not None else sys.argv[1:]
    lib = ROOT / "lib"
    if str(lib) not in sys.path:
        sys.path.insert(0, str(lib))
    from visio_site_scope import peel_site_shorthand_flags, resolve_site_scope

    cleaned_argv, site_shorthand, exclude_shorthand = peel_site_shorthand_flags(raw)
    args = parse_args(cleaned_argv)
    pipeline_sites, pipeline_excludes = resolve_site_scope(
        list(args.site or []) + site_shorthand,
        list(args.exclude or []) + exclude_shorthand,
        all_sites=bool(args.all_sites),
    )
    _apply_pipeline_flag_aliases(args)
    _normalize_legacy_step_args(args)
    results = Path(args.results_dir)
    if not results.is_absolute():
        results = (ROOT / results).resolve()
    results.mkdir(parents=True, exist_ok=True)

    drawings = Path(args.drawings)
    if not drawings.is_absolute():
        drawings = (ROOT / drawings).resolve()

    from visio_drawings_root import resolve_visio_drawings_folder

    try:
        visio_scan, visio_bundle_note = resolve_visio_drawings_folder(
            drawings, allow_all_bundles=bool(args.all_visio_bundles)
        )
    except FileNotFoundError as exc:
        print(exc)
        return 1

    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print("Fast full pipeline")
    print(f"  Started:     {stamp}")
    print(f"  Results dir: {results}")
    print(f"  Record dir:  {ROOT / 'Record'}")
    print(f"  Drawings:    {drawings}")
    print(f"  Visio scan:  {visio_scan}")
    print(f"  Visio bundle:{visio_bundle_note}")
    print(f"  Scripts:     {SCRIPTS}")
    soft_inv = bool(args.soft or args.soft_inventory)
    soft_apply = bool(args.soft or args.soft_apply)
    if args.skip_spacing or args.skip_05:
        print("  Mode:        --skip-spacing → 01 → 02a → 02b → 03 → 04 → 05")
    if soft_inv:
        print("  02a:         soft-inventory on")
    if soft_apply:
        print("  04:          soft-apply on")

    if args.only_04:
        args.only = "04"
    if args.only:
        planned = [args.only]
    else:
        start_i = STEPS.index(args.from_step)
        planned = list(STEPS[start_i:])

    include_05 = (
        args.only == "05"
        or args.from_step == "05"
        or args.skip_spacing
        or args.skip_05
    )
    skip_spacing = bool(
        args.skip_spacing
        or args.skip_05
        or args.skip_05_spacing
    )
    skip_flags = {
        "01": args.skip_01,
        "02a": args.skip_02a,
        "02b": args.skip_02b,
        "03": args.skip_03,
        "04": args.skip_04,
        "05_spacing": skip_spacing,
        "05": args.skip_05_report or getattr(args, "skip_05_1", False) or not include_05,
    }
    planned = [s for s in planned if not skip_flags.get(s)]
    if not planned:
        print("Nothing to run (all steps skipped).")
        return 0

    print(f"  Steps:       {' → '.join(planned)}")
    pipeline_t0 = time.time()
    codes: dict[str, int] = {}

    for step in planned:
        script = SCRIPT_MAP[step]
        if not script.is_file():
            print(f"Missing script: {script}")
            return 1
        extra: list[str] = []
        if step == "01":
            extra = ["--out", str(results / "01_AP_Source_Catalog.xlsx")]
            if args.no_by_date:
                extra.append("--no-by-date")
            if args.dnac:
                extra.extend(["--dnac", str(args.dnac)])
            if args.nce:
                extra.extend(["--nce", str(args.nce)])
            if args.lldp:
                extra.extend(["--lldp", str(args.lldp)])
        elif step == "02a":
            extra = [
                "--folder",
                str(visio_scan),
                "--out",
                str(results / "02a_Visio_Inventory.xlsx"),
            ]
            if args.all_visio_bundles:
                extra.append("--all-visio-bundles")
            if soft_inv:
                extra.append("--soft")
        elif step == "02b":
            extra = [
                "--folder",
                str(visio_scan),
                "--out",
                str(results / "02b_Visio_AP_Vendor.xlsx"),
            ]
            if args.all_visio_bundles:
                extra.append("--all-visio-bundles")
        elif step == "03":
            extra = ["--results-dir", str(results)]
            if args.allow_mixed_exports:
                extra.append("--allow-mixed-exports")
            if args.soft or args.soft_inventory or args.trust_soft_port_links:
                extra.append("--trust-soft-port-links")
        elif step == "04":
            extra = [
                "--results-dir",
                str(results),
                "--cdn",
                str(args.cdn or "auto"),
                "--visio-folder",
                str(visio_scan),
            ]
            if args.all_visio_bundles:
                extra.append("--all-visio-bundles")
            if args.no_apply:
                extra.append("--no-apply")
            if args.with_standardize:
                extra.append("--with-standardize")
            if soft_apply:
                extra.append("--soft")
            if args.file:
                extra.extend(["--file", args.file])
            if args.all_sites:
                extra.append("--all-sites")
            for site_code in pipeline_sites:
                extra.extend(["--site", site_code])
            for site_code in pipeline_excludes:
                extra.extend(["--exclude", site_code])
            if args.all:
                extra.append("--all")
            else:
                if args.ap_name:
                    extra.append("--ap-name")
                if args.ap_ip:
                    extra.append("--ap-ip")
                if args.ap_port:
                    extra.append("--ap-port")
                if args.path_separators:
                    extra.append("--path-separators")
        elif step == "05_spacing":
            extra = ["--results-dir", str(results)]
            if args.version:
                extra.extend(["--version", args.version])
            if args.skip_04:
                extra.append("--skip-extract")
            extra.append("--use-03-alignment")
        elif step == "05":
            extra = [
                "--results-dir",
                str(results),
                "--use-03-alignment",
                "--visio-drawings",
                str(visio_scan),
            ]
            # Same snapshot step 04 just wrote. "auto" stays on the tool
            # work/CDN, which a local run creates. An API job passes a path
            # inside that job's temp dir.
            cdn_raw = (args.cdn or "").strip()
            if cdn_raw and cdn_raw.lower() not in {"auto", "next"}:
                cdn_path = Path(cdn_raw)
                if not cdn_path.is_absolute():
                    cdn_path = (ROOT / cdn_path).resolve()
                extra.extend(["--folder", str(cdn_path)])
            if args.version:
                extra.extend(["--version", args.version])
            if soft_apply or args.soft:
                extra.append("--soft-report")

        _progress_emit(step, f"step {step} started", done=planned.index(step), total=len(planned))
        rc = _run_py(script, extra)
        codes[step] = rc
        _progress_emit(
            step,
            f"step {step} {'finished' if rc == 0 else 'failed'} (exit {rc})",
            done=planned.index(step) + 1 if rc == 0 else planned.index(step),
            total=len(planned),
        )
        if rc != 0:
            print(f"Step {step} failed — stopping.")
            break
        if step == "01":
            manifest_path = results / "source_manifest.json"
            if manifest_path.is_file():
                import json

                try:
                    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
                except (json.JSONDecodeError, OSError):
                    manifest = {}
                if manifest.get("mixed_export_sources") and not args.allow_mixed_exports:
                    print("")
                    print(
                        "STOP: DNAC/NCE/LLDP exports are from different calendar days "
                        f"({manifest.get('export_dates', {})})."
                    )
                    print(
                        "Use one folder under data/by_date for this run, or pass "
                        "--allow-mixed-exports if you accept mixed-age compares."
                    )
                    return 1

    total_min = (time.time() - pipeline_t0) / 60
    print()
    print("=" * 72)
    print(f"DONE in {total_min:.1f} min")
    for step, rc in codes.items():
        print(f"  {step}: exit {rc}")
    print(f"Results: {results}")
    print(f"Record:  {ROOT / 'Record'}")
    if "04" in codes and codes.get("04") == 0:
        print("Edited Visio copies: work/CDN/Vn  (drawings/ is the source only)")
    print("=" * 72)
    return 0 if all(c == 0 for c in codes.values()) else 1


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())