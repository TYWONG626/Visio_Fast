# -*- coding: utf-8 -*-
"""Convert Visio .vsd drawings to full .vsdx (all pages / shapes / text).

Default (Fast folder)::

  python convert_vsd_to_vsdx.py --engine aspose --overwrite

Uses ``Aspose.License.txt`` next to this script (same license as 04_1).

Why previous runs looked empty
------------------------------
Aspose.Diagram *evaluation* mode only reads the first ~10 shapes of the first
page. That is why converted .vsdx files showed "no AP data". A real license
(or Microsoft Visio) is required for a complete conversion.

Engines (auto-selected)
-----------------------
  1. visio   - Microsoft Visio COM (best fidelity; needs Visio installed)
  2. aspose  - Aspose.Diagram with a license (full conversion)

Install:
    pip install aspose-diagram-python
    pip install pywin32          # only if using Visio COM

License (required for Aspose full convert):
    Fast\\Aspose.License.txt          (default — used by this script and 04_1)
    or set ASPOSE_DIAGRAM_LICENSE=C:\\path\\to\\license
    or pass --license PATH

Examples:
    python convert_vsd_to_vsdx.py
    python convert_vsd_to_vsdx.py --folder drawings --overwrite
    python convert_vsd_to_vsdx.py --engine aspose --file "drawings\\SSP\\file.vsd"
    python convert_vsd_to_vsdx.py --engine visio --folder drawings
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import traceback
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

HERE = Path(__file__).resolve().parent
DEFAULT_FOLDER = HERE / "drawings"
DEFAULT_LICENSE = HERE / "Aspose.License.txt"

ARCHIVE_NAME = re.compile(
    r"^(old|outdated|obsolete|obsolate|obselete|archive|backup|history)$",
    re.I,
)
OLD_WORD = re.compile(r"(?i)(?:^|[^A-Za-z0-9])(?:old|archive|backup)(?:[^A-Za-z0-9]|$)")
MARKED = re.compile(
    r"\([^)]*(?<![A-Za-z])(?:old|decom\w*|discommission\w*)(?![A-Za-z])[^)]*\)",
    re.I,
)
EVAL_MARK = re.compile(r"Evaluation version of Aspose\.Diagram", re.I)

# Visio SaveAs format: vsdx = 25 (Visio 2013+)
VISIO_VSDX = 25


def retired_reason(text: str) -> str:
    name = (text or "").strip()
    if not name:
        return ""
    if MARKED.search(name):
        return "marked (old) or (decom)"
    if re.search(r"decom|discommission", name, re.I):
        return "decommissioned"
    if ARCHIVE_NAME.match(name) or re.search(r"obsolete|outdated", name, re.I) or OLD_WORD.search(name):
        return "old"
    return ""


def skip_reason(path: Path, folder: Path) -> str:
    try:
        parts = path.relative_to(folder).parts
    except ValueError:
        parts = path.parts
    for part in parts:
        reason = retired_reason(part)
        if reason:
            return reason
    return ""


def iter_vsd_files(folder: Path, skip_retired: bool) -> tuple[list[Path], list[str]]:
    notes: list[str] = []
    found: list[Path] = []
    for path in sorted(folder.rglob("*")):
        if not path.is_file() or path.suffix.casefold() != ".vsd":
            continue
        if path.name.startswith("~$"):
            continue
        if skip_retired:
            reason = skip_reason(path, folder)
            if reason:
                notes.append(f"{path}: skipped, {reason}")
                continue
        found.append(path)
    return found, notes


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def count_vsdx(path: Path) -> dict:
    """Page / text-shape counts for a .vsdx package."""
    pages = 0
    text_shapes = 0
    texts: list[str] = []
    with zipfile.ZipFile(path) as package:
        page_files = sorted(
            name for name in package.namelist()
            if re.fullmatch(r"visio/pages/page\d+\.xml", name, re.I)
        )
        pages = len(page_files)
        for page_file in page_files:
            root = ET.fromstring(package.read(page_file))
            for shape in root.iter():
                if _local(shape.tag) != "Shape":
                    continue
                parts = []
                for child in shape:
                    if _local(child.tag) == "Text":
                        parts.append("".join(child.itertext()))
                text = " ".join(parts).strip()
                if text:
                    text_shapes += 1
                    texts.append(text)
    return {"pages": pages, "text_shapes": text_shapes, "texts": texts}


def count_vsd(path: Path) -> dict:
    """Page / text-shape counts for a .vsd using the same reader as the AP linker."""
    try:
        from libvisio_ng._vsd_parser import VsdParser
    except ImportError as exc:
        raise RuntimeError(
            "libvisio-ng is required to validate .vsd content. "
            "Install it or pass --no-validate."
        ) from exc

    # Prefer the project linker walkers when available (handles page names too).
    linker = HERE / "FINAL_Visio_AP_Interface_Link.py"
    if linker.is_file():
        sys.path.insert(0, str(HERE))
        try:
            import FINAL_Visio_AP_Interface_Link as L  # type: ignore

            pages, _reader = L.read_drawing(path)
            text_shapes = 0
            texts: list[str] = []
            for page in pages:
                for shape in page.get("shapes") or []:
                    text = (shape.get("text") or "").strip()
                    if text:
                        text_shapes += 1
                        texts.append(text)
            return {"pages": len(pages), "text_shapes": text_shapes, "texts": texts}
        except Exception:
            pass

    document = VsdParser(path.read_bytes()).parse()
    pages = list(document.pages or [])
    text_shapes = 0
    texts: list[str] = []

    def walk(shapes) -> None:
        nonlocal text_shapes
        for shape in shapes or []:
            text = " ".join(str(getattr(shape, "text", "") or "").split())
            if text:
                text_shapes += 1
                texts.append(text)
            walk(getattr(shape, "sub_shapes", None))

    for page in pages:
        walk(getattr(page, "shapes", None))
    return {"pages": len(pages), "text_shapes": text_shapes, "texts": texts}


def looks_truncated(src_stats: dict, dst_stats: dict, dst_texts: list[str]) -> str:
    """Return a reason string if the conversion looks incomplete."""
    if any(EVAL_MARK.search(t or "") for t in dst_texts):
        return "evaluation watermark present (Aspose license not applied)"
    if src_stats["pages"] > 1 and dst_stats["pages"] < src_stats["pages"]:
        return (
            f"page count dropped {src_stats['pages']} -> {dst_stats['pages']} "
            "(typical Aspose evaluation limit)"
        )
    if src_stats["text_shapes"] >= 20 and dst_stats["text_shapes"] < max(10, src_stats["text_shapes"] * 0.25):
        return (
            f"text shapes dropped {src_stats['text_shapes']} -> {dst_stats['text_shapes']} "
            "(incomplete conversion)"
        )
    if src_stats["text_shapes"] > 0 and dst_stats["text_shapes"] == 0:
        return "no text shapes in output"
    return ""


# ---------------------------------------------------------------------------
# Engines
# ---------------------------------------------------------------------------

def visio_available() -> bool:
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    try:
        import pythoncom
        from win32com.client import Dispatch

        pythoncom.CoInitialize()
        try:
            app = Dispatch("Visio.Application")
            app.Quit()
        finally:
            pythoncom.CoUninitialize()
        return True
    except Exception:
        return False


class VisioEngine:
    name = "visio"

    def __init__(self) -> None:
        import pythoncom
        from win32com.client import Dispatch

        self._pythoncom = pythoncom
        self._Dispatch = Dispatch
        self._pythoncom.CoInitialize()
        self.app = self._Dispatch("Visio.Application")
        self.app.Visible = False
        # 0 = no alerts
        try:
            self.app.AlertResponse = 0
        except Exception:
            pass

    def convert(self, src: Path, dst: Path) -> None:
        dst.parent.mkdir(parents=True, exist_ok=True)
        if dst.exists():
            dst.unlink()
        doc = self.app.Documents.Open(str(src))
        try:
            doc.SaveAsEx(str(dst), VISIO_VSDX)
        finally:
            doc.Close()

    def close(self) -> None:
        try:
            self.app.Quit()
        except Exception:
            pass
        try:
            self._pythoncom.CoUninitialize()
        except Exception:
            pass


def find_license(explicit: Path | None) -> Path | None:
    """Resolve Aspose.Diagram license. Prefer Fast/Aspose.License.txt."""
    if explicit is not None:
        return explicit
    env = os.environ.get("ASPOSE_DIAGRAM_LICENSE", "").strip()
    if env:
        return Path(env)
    if DEFAULT_LICENSE.is_file():
        return DEFAULT_LICENSE
    for candidate in (
        HERE / "Aspose.DiagramforPythonvia.NET.lic",
        HERE / "Aspose.Diagram.Pythonvia.NET.lic",
    ):
        if candidate.is_file():
            return candidate
    for pattern in ("*.lic", "*Aspose*Diagram*.xml", "Aspose.Diagram*.lic", "Aspose.License.*"):
        matches = sorted(
            path
            for path in HERE.glob(pattern)
            if path.is_file() and path.suffix.casefold() in {".lic", ".txt", ".xml"}
        )
        if matches:
            return matches[0]
    return None


class AsposeEngine:
    name = "aspose"

    def __init__(self, license_path: Path | None, allow_evaluation: bool) -> None:
        try:
            import aspose.diagram  # noqa: F401
            from aspose.diagram import Diagram, License, SaveFileFormat
        except ImportError as exc:
            raise SystemExit(
                "Aspose.Diagram is not installed.\n"
                "Install with:\n"
                "  pip install aspose-diagram-python\n"
                f"Original error: {exc}"
            ) from exc
        self.Diagram = Diagram
        self.SaveFileFormat = SaveFileFormat
        self.licensed = False

        path = find_license(license_path)
        if path is None:
            if not allow_evaluation:
                raise SystemExit(
                    "Aspose license is required for a FULL .vsd -> .vsdx conversion.\n"
                    "Evaluation mode only keeps ~10 shapes on page 1 (APs are lost).\n\n"
                    "Fix one of:\n"
                    f"  1) Place the license at:\n       {DEFAULT_LICENSE}\n"
                    "  2) Pass --license PATH\\to\\Aspose.License.txt (or .lic)\n"
                    "  3) set ASPOSE_DIAGRAM_LICENSE=PATH\\to\\license\n"
                    "  4) Install Microsoft Visio and re-run (uses Visio COM instead)\n"
                    "  5) Pass --allow-evaluation only for a truncated test convert\n"
                )
            print(
                "WARNING: Aspose evaluation mode — output will be truncated "
                "(~first 10 shapes / first page only)."
            )
            return

        if not path.is_file():
            raise SystemExit(f"License file not found: {path}")
        lic = License()
        lic.set_license(str(path))
        self.licensed = True
        print(f"Aspose license applied: {path}")

    def convert(self, src: Path, dst: Path) -> None:
        dst.parent.mkdir(parents=True, exist_ok=True)
        if dst.exists():
            dst.unlink()
        diagram = self.Diagram(str(src))
        diagram.save(str(dst), self.SaveFileFormat.VSDX)

    def close(self) -> None:
        return


def choose_engine(preferred: str, license_path: Path | None, allow_evaluation: bool):
    if preferred == "visio":
        if not visio_available():
            raise SystemExit(
                "Microsoft Visio COM is not available on this PC "
                "(Visio not installed, or pywin32 cannot create Visio.Application)."
            )
        print("Engine: Microsoft Visio COM")
        return VisioEngine()
    if preferred == "aspose":
        print("Engine: Aspose.Diagram")
        return AsposeEngine(license_path, allow_evaluation)

    # auto
    if visio_available():
        print("Engine: Microsoft Visio COM (auto)")
        return VisioEngine()
    print("Engine: Aspose.Diagram (auto; Visio not installed)")
    return AsposeEngine(license_path, allow_evaluation)


def convert_and_validate(
    engine,
    src: Path,
    dst: Path,
    validate: bool,
) -> None:
    src_stats = count_vsd(src) if validate else None
    engine.convert(src, dst)
    if not dst.is_file() or dst.stat().st_size < 1000:
        raise RuntimeError("output .vsdx missing or too small")
    if not validate or src_stats is None:
        return
    dst_stats = count_vsdx(dst)
    reason = looks_truncated(src_stats, dst_stats, dst_stats["texts"])
    print(
        f"  validate: vsd pages={src_stats['pages']} text={src_stats['text_shapes']}  "
        f"vsdx pages={dst_stats['pages']} text={dst_stats['text_shapes']}"
    )
    if reason:
        # Remove bad output so the AP linker does not prefer a broken .vsdx.
        try:
            dst.unlink()
        except OSError:
            pass
        raise RuntimeError(f"incomplete conversion: {reason}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert Visio .vsd to full .vsdx (Visio COM or licensed Aspose)."
    )
    parser.add_argument("--folder", default=str(DEFAULT_FOLDER))
    parser.add_argument("--out", default="", help="Output root. Default: beside each .vsd.")
    parser.add_argument("--file", default="", help="Convert one .vsd file.")
    parser.add_argument(
        "--engine",
        choices=("auto", "visio", "aspose"),
        default="auto",
        help="Conversion engine (default: auto).",
    )
    parser.add_argument(
        "--license",
        default="",
        help=f"Aspose.Diagram license file (default: {DEFAULT_LICENSE.name} beside this script).",
    )
    parser.add_argument(
        "--allow-evaluation",
        action="store_true",
        help="Allow truncated Aspose evaluation output (NOT for production).",
    )
    parser.add_argument(
        "--skip-existing",
        action="store_true",
        help="Skip when target .vsdx already exists.",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Replace existing .vsdx (use this to redo evaluation outputs).",
    )
    parser.add_argument(
        "--include-retired",
        action="store_true",
        help="Also convert old / archive / decom folders.",
    )
    parser.add_argument(
        "--no-validate",
        action="store_true",
        help="Do not compare page/text counts after convert.",
    )
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args(argv)

    if args.skip_existing and args.overwrite:
        raise SystemExit("Use only one of --skip-existing or --overwrite.")

    skip_retired = not args.include_retired
    notes: list[str] = []

    if args.file:
        sources = [Path(args.file)]
        if not sources[0].is_file():
            raise SystemExit(f"File not found: {sources[0]}")
        if sources[0].suffix.casefold() != ".vsd":
            raise SystemExit(f"Not a .vsd file: {sources[0]}")
        base = sources[0].parent
    else:
        folder = Path(args.folder)
        if not folder.is_dir():
            raise SystemExit(f"Folder not found: {folder}")
        sources, notes = iter_vsd_files(folder, skip_retired=skip_retired)
        base = folder
        if not sources:
            print(f"No .vsd files under {folder}")
            for note in notes:
                print("NOTE:", note)
            return 0

    engine = None
    if not args.dry_run:
        engine = choose_engine(
            args.engine,
            Path(args.license) if args.license else None,
            allow_evaluation=args.allow_evaluation,
        )

    out_root = Path(args.out) if args.out else None
    ok = skipped = failed = 0
    total = len(sources)

    try:
        for index, src in enumerate(sources, 1):
            if out_root is None:
                dst = src.with_suffix(".vsdx")
            else:
                try:
                    relative = src.relative_to(base)
                except ValueError:
                    relative = Path(src.name)
                dst = out_root / relative.with_suffix(".vsdx")

            print(f"[{index}/{total}] {src} -> {dst}", flush=True)
            if dst.is_file() and args.skip_existing and not args.overwrite:
                print("  skipped (exists)")
                skipped += 1
                continue
            if args.dry_run:
                print("  dry-run")
                ok += 1
                continue
            try:
                convert_and_validate(
                    engine,
                    src,
                    dst,
                    validate=not args.no_validate,
                )
                print("  ok")
                ok += 1
            except Exception as exc:
                failed += 1
                print(f"  FAILED: {exc}")
                traceback.print_exc()
    finally:
        if engine is not None:
            engine.close()

    print("")
    print(f"Done. ok={ok}  skipped={skipped}  failed={failed}  total={total}")
    for note in notes:
        print("NOTE:", note)
    if failed:
        print(
            "\nIf failures mention evaluation / page count: get an Aspose temporary "
            "license, then re-run with --license and --overwrite."
        )
    return 1 if failed else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
