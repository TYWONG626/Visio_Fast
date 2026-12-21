# -*- coding: utf-8 -*-
"""LEGACY Step 3 — name-only pairing (no Visio vendor preference).

Frozen entry point that loads lib/compare_core_legacy_name_pair.py.
Use this when you want the pre-vendor-aware behaviour back.

Current (vendor-aware) entry point:
  python scripts\\03_compare_catalog_to_visio.py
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


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--results-dir", default=str(DEFAULT_RESULTS))
    parser.add_argument("--catalog", default="")
    parser.add_argument("--visio", default="")
    parser.add_argument("--out", default="")
    args = parser.parse_args(argv)

    results = Path(args.results_dir)
    if not results.is_absolute():
        results = (HERE / results).resolve()
    results.mkdir(parents=True, exist_ok=True)

    catalog = Path(args.catalog) if args.catalog else results / "01_AP_Source_Catalog.xlsx"
    if not catalog.is_file():
        catalog = ROOT / "output" / "01_AP_Source_Catalog.xlsx"

    visio: Path | None = Path(args.visio) if args.visio else None
    if visio is not None and not visio.is_absolute():
        visio = (HERE / visio).resolve()
    if visio is None or not visio.is_file():
        visio = results / "02a_Visio_Inventory.xlsx"
    if not visio.is_file():
        visio = ROOT / "output" / "02a_Visio_Inventory.xlsx"
    out = Path(args.out) if args.out else results / "03_Catalog_vs_Visio_Compare.xlsx"

    if not catalog.is_file():
        raise SystemExit(f"Missing catalog. Run 01 first:\n  {catalog}")
    if not visio.is_file():
        raise SystemExit(f"Missing pre-edit Visio inventory:\n  {visio}")

    core = _load("compare_core_legacy_name_pair", LIB / "compare_core_legacy_name_pair.py")
    print("03 Compare catalog to Visio (LEGACY name-only pairing)")
    print(f"  Catalog: {catalog}")
    print(f"  Visio:   {visio}")
    print(f"  Out:     {out}")
    return int(
        core.main(
            [
                "--visio",
                str(visio),
                "--monitor",
                str(catalog),
                "--out",
                str(out),
            ]
        )
        or 0
    )


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
