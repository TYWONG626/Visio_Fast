# -*- coding: utf-8 -*-
"""Step 04 — Catalog-aligned AP/port Visio edits (fast / prior-style).

Default (recommended):
  - Edit AP names + interface ports from the catalog only
  - Actions Excel: Summary, All APs, Good, Modified, Not modified
  - No spacing / format follow-up sheets (legacy spacing is step 05_spacing)
  - Runtime closer to the earlier ~30 min step 04
  - Shapes whose live text already matches the intended label are not rewritten
  - Each saved drawing is re-opened once to verify every edit on that file

Optional:
  --with-standardize   also rewrite AP path separators (slower; more edits)
  --soft               also write soft Path A near-miss renames/ports
  --file NAME.vsdx     limit apply to one drawing
  --SSP / --LGM       ALL CAPS shorthand: limit apply to site folder(s)
  --site CODE         same as --SSP (repeatable)
  --no-SSP            edit every site except SSP (repeatable)
  --exclude CODE      same as --no-SSP; use this for folder names with spaces
  --results-dir PATH   output folder (default: ../Results)

Requires
--------
  Results/01_AP_Source_Catalog.xlsx   (or output/ fallback)
  Results/02a_Visio_Inventory.xlsx    (or output/ fallback)
  drawings/
  Aspose license beside Try/

Outputs (default)
-----------------
  work/CDN/Vn/ …
  Results/03_Catalog_vs_Visio_Compare.xlsx
  Results/04_Visio_Update_Actions.xlsx
  Results/04_Visio_Update_log.json / .txt

Usage
-----
  python 04_update_visio_drawings.py --no-apply
  python 04_update_visio_drawings.py --ap-name
"""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
LIB = ROOT / "lib"
SCRIPTS = ROOT / "scripts"


def main(argv=None) -> int:
    if str(LIB) not in sys.path:
        sys.path.insert(0, str(LIB))
    if str(SCRIPTS) not in sys.path:
        sys.path.insert(0, str(SCRIPTS))
    path = LIB / "apply_visio_04_core.py"
    spec = importlib.util.spec_from_file_location("apply_visio_04_core", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["apply_visio_04_core"] = mod
    spec.loader.exec_module(mod)
    return int(mod.main(argv) or 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())