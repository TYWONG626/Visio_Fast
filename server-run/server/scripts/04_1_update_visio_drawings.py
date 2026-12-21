# -*- coding: utf-8 -*-
"""Deprecated alias — use ``04_update_visio_drawings.py`` (step 04)."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path


def main(argv=None) -> int:
    print("Note: 04_1_update_visio_drawings.py is deprecated — use 04_update_visio_drawings.py")
    target = Path(__file__).with_name("04_update_visio_drawings.py")
    spec = importlib.util.spec_from_file_location("update_visio_04", target)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return int(mod.main(argv) or 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())