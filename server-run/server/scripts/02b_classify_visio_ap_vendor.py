# -*- coding: utf-8 -*-
"""Step 2b — Classify each Visio AP as Cisco or Huawei from page legends and SKUs.

Visio only (no DNAC / LLDP). Confirmed rows are page legends or known AP model SKUs.
Output: ../output/02b_Visio_AP_Vendor.xlsx
"""

from __future__ import annotations

import argparse
import importlib.util
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_FOLDER = ROOT / "drawings"
DEFAULT_OUT = ROOT / "output" / "02b_Visio_AP_Vendor.xlsx"


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--folder", default=str(DEFAULT_FOLDER))
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    parser.add_argument(
        "--all-visio-bundles",
        action="store_true",
        help="Read every Visio D-M-YYYY folder under drawings/ (default: latest only).",
    )
    args = parser.parse_args(argv)
    folder, out = Path(args.folder), Path(args.out)
    lib = ROOT / "lib"
    if str(lib) not in sys.path:
        sys.path.insert(0, str(lib))
    from visio_drawings_root import resolve_visio_drawings_folder

    allow_all = bool(getattr(args, "all_visio_bundles", False))
    try:
        folder, bundle_note = resolve_visio_drawings_folder(
            folder, allow_all_bundles=allow_all
        )
    except FileNotFoundError as exc:
        raise SystemExit(str(exc)) from exc
    out.parent.mkdir(parents=True, exist_ok=True)
    lib = ROOT / "lib"
    if str(lib) not in sys.path:
        sys.path.insert(0, str(lib))
    path = lib / "visio_vendor_core.py"
    spec = importlib.util.spec_from_file_location("visio_vendor_core", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["visio_vendor_core"] = mod
    spec.loader.exec_module(mod)
    print(f"02b Visio AP vendor\n  {folder}\n  ({bundle_note})\n  {out}")
    return int(mod.main(["--folder", str(folder), "--out", str(out)]) or 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
