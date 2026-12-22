# -*- coding: utf-8 -*-
"""Step 3 — Compare the AP source catalog to the Visio inventory.

Does not edit drawings. Writes hard pairs, soft hints, and an alignment
worklist (add-back if reachable, do-not-add if down, enable LLDP, Visio-only).

Vendor-aware pairing (default)
------------------------------
When Results/02b_Visio_AP_Vendor.xlsx is present, confirmed Visio Cisco/Huawei
shapes prefer same-vendor catalog rows (fixes SSP Gym / AP1-New false DNAC pairs).

Legacy name-only pairing
------------------------
  python 03_compare_catalog_to_visio.py --legacy-name-pair
  # or the frozen entry point:
  python 03_compare_catalog_to_visio_legacy_name_pair.py

Requires
--------
  Results/01_AP_Source_Catalog.xlsx
  Results/02a_Visio_Inventory.xlsx
  Results/02b_Visio_AP_Vendor.xlsx    (optional but recommended)

Output (default: Results/)
------
  03_Catalog_vs_Visio_Compare.xlsx
    Summary, All APs (bucket, visio_fix_ready, visio_problem_types), Visio fix ready tab.
    Step 04_1 applies only rows flagged here.
    05_1 reads All APs from this file. alignment_bucket is kept
    at the right for the older follow-up rules.

Usage
-----
  python 03_compare_catalog_to_visio.py
  python 03_compare_catalog_to_visio.py --results-dir ..\\Results
  python 03_compare_catalog_to_visio.py --legacy-name-pair
"""

from __future__ import annotations

import argparse
import importlib.util
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
LIB = ROOT / "lib"
DEFAULT_RESULTS = ROOT / "Results"


def _load(name: str, path: Path):
    if str(LIB) not in sys.path:
        sys.path.insert(0, str(LIB))
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _pick_catalog(results: Path, override: str) -> Path:
    if override:
        catalog = Path(override)
        if not catalog.is_absolute():
            catalog = (HERE / catalog).resolve()
        return catalog
    catalog = results / "01_AP_Source_Catalog.xlsx"
    if catalog.is_file():
        return catalog
    return ROOT / "output" / "01_AP_Source_Catalog.xlsx"


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--results-dir",
        default=str(DEFAULT_RESULTS),
        help="Folder for inputs/outputs (default: ../Results)",
    )
    parser.add_argument("--catalog", default="", help="Override catalog Excel path")
    parser.add_argument("--visio", default="", help="Override Visio inventory Excel path")
    parser.add_argument(
        "--visio-vendor",
        default="",
        help="Override 02b Visio AP vendor Excel path",
    )
    parser.add_argument("--out", default="", help="Override compare Excel path")
    parser.add_argument(
        "--legacy-name-pair",
        action="store_true",
        help="Name-only pairing (ignore Visio vendor). "
        "Also available via 03_compare_catalog_to_visio_legacy_name_pair.py",
    )
    parser.add_argument(
        "--allow-mixed-exports",
        action="store_true",
        help="Treat different DNAC/NCE/LLDP export days as a normal compare.",
    )
    parser.add_argument(
        "--trust-soft-port-links",
        action="store_true",
        help="Use 02a Soft port links as certified Visio ports (pipeline --soft).",
    )
    args = parser.parse_args(argv)

    results = Path(args.results_dir)
    if not results.is_absolute():
        results = (HERE / results).resolve()
    results.mkdir(parents=True, exist_ok=True)

    catalog = _pick_catalog(results, args.catalog)
    if not catalog.is_file():
        catalog = ROOT / "output" / "01_AP_Source_Catalog.xlsx"

    # Pre-edit inventory only. 02a_Visio_Inventory_from_VX.xlsx is the CDN
    # read after 04_1 and must not become the compare input.
    visio: Path | None = Path(args.visio) if args.visio else None
    if visio is not None and not visio.is_absolute():
        visio = (HERE / visio).resolve()
    if visio is None or not visio.is_file():
        visio = results / "02a_Visio_Inventory.xlsx"
    if not visio.is_file():
        visio = ROOT / "output" / "02a_Visio_Inventory.xlsx"
    out = Path(args.out) if args.out else results / "03_Catalog_vs_Visio_Compare.xlsx"

    vendor = Path(args.visio_vendor) if args.visio_vendor else results / "02b_Visio_AP_Vendor.xlsx"
    if args.visio_vendor and not vendor.is_absolute():
        vendor = (HERE / vendor).resolve()
    if not vendor.is_file():
        vendor = ROOT / "output" / "02b_Visio_AP_Vendor.xlsx"

    if not catalog.is_file():
        raise SystemExit(f"Missing catalog. Run 01 first:\n  {catalog}")
    if not visio.is_file():
        raise SystemExit(
            "Missing pre-edit Visio inventory. Run 02a first "
            "(02a_Visio_Inventory.xlsx, not 02a_Visio_Inventory_from_VX.xlsx):\n"
            f"  {visio}"
        )

    core = _load("compare_core", LIB / "compare_core.py")
    mode = "LEGACY name-only" if args.legacy_name_pair else "vendor-aware"
    print(f"03 Compare catalog to Visio ({mode})")
    print(f"  Catalog: {catalog}")
    print(f"  Visio:   {visio}")
    if vendor.is_file() and not args.legacy_name_pair:
        print(f"  Vendor:  {vendor}")
    print(f"  Out:     {out}")

    core_args = [
        "--visio",
        str(visio),
        "--monitor",
        str(catalog),
        "--out",
        str(out),
    ]
    if args.legacy_name_pair:
        core_args.append("--legacy-name-pair")
    if args.allow_mixed_exports:
        core_args.append("--allow-mixed-exports")
    if args.trust_soft_port_links:
        core_args.append("--trust-soft-port-links")
    if vendor.is_file() and not args.legacy_name_pair:
        core_args.extend(["--visio-vendor", str(vendor)])

    return int(core.main(core_args) or 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
