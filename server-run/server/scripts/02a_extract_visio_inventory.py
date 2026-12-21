# -*- coding: utf-8 -*-
"""Step 2a — Read Visio drawings and write the AP / switch / port inventory.

Pairing priority (restored — box/frame first)
---------------------------------------------
  1. same dotted/dashed rectangle (dotted_box_*)
  2. four dashed-line visual frame (four_line_frame_*)
  3. port already on the AP text (same_label)
  4. connector arrow / line
  5. nearest location (last resort)

Engine: ../lib/visio_extract_core.py
Folder default: ../drawings
Output: ../output/02a_Visio_Inventory.xlsx

Usage
-----
  python 02a_extract_visio_inventory.py
  python 02a_extract_visio_inventory.py --folder ..\\drawings\\LGM
  python 02a_extract_visio_inventory.py --soft
      (3/4 readiness: text+name+IP, no port — also listed on Links)
"""

from __future__ import annotations

import argparse
import importlib.util
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_FOLDER = ROOT / "drawings"
DEFAULT_OUT = ROOT / "output" / "02a_Visio_Inventory.xlsx"


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--folder", default=str(DEFAULT_FOLDER))
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    parser.add_argument(
        "--all-visio-bundles",
        action="store_true",
        help="Read every Visio D-M-YYYY folder under drawings/ (default: latest only).",
    )
    parser.add_argument(
        "--soft",
        action="store_true",
        help="3/4 readiness APs (text+valid name+IP, no port) are real APs on Links.",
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
    path = ROOT / "lib" / "visio_extract_core.py"
    spec = importlib.util.spec_from_file_location("visio_extract_core", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["visio_extract_core"] = mod
    spec.loader.exec_module(mod)
    print("02a Extract Visio (dotted_box / four_line_frame first)")
    print(f"  {folder}\n  ({bundle_note})\n  {out}")
    cmd = ["--folder", str(folder), "--xlsx", str(out)]
    if args.soft:
        cmd.append("--soft")
    return int(mod.main(cmd) or 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
