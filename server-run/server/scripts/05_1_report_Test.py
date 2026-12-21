# -*- coding: utf-8 -*-
"""Deprecated alias — use ``05_visio_followup_report.py`` (step 05)."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path


def main(argv=None) -> int:
    print("Note: 05_1_report_Test.py is deprecated — use 05_visio_followup_report.py")
    target = Path(__file__).with_name("05_visio_followup_report.py")
    spec = importlib.util.spec_from_file_location("visio_followup_05", target)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return int(mod.main(argv) or 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())