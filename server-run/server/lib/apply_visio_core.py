# -*- coding: utf-8 -*-
# =============================================================================
# PORTABLE PATHS — edit these if you move this Test folder to another PC/path
# =============================================================================
# Most paths are relative to HERE (this file's folder = the Test folder).
# After copying the whole Test folder elsewhere, keep this layout beside this .py:
#   Visio.py / Compare_DNAC_VISIO.py / Modification on Visio.py
#   CDN(all have vsdx)/     ← Visio drawings source (DEFAULT_VISIO_FOLDER)
#   CDN/V1, CDN/V2, ...     ← full snapshots + edits (auto next version)
#   FINAL AP LIST.xlsx      ← DNAC inventory
#   Visio.xlsx              ← from Visio.py
#   Aspose.License.txt
#   Modify_Logic.py
# Update DEFAULT_* / KEEPSTYLE_PY below only if you rename those files/folders.
# =============================================================================
"""Modification on Visio — apply DNAC-driven AP/interface fixes to drawings.

Pipeline
--------
1. (Optional) Refresh Visio.xlsx via Visio.py from CDN(all have vsdx).
2. Compare DNAC FINAL AP LIST vs Visio.xlsx via Compare_DNAC_VISIO.py
   (hard exclusive >=4/5 + soft Path A recommends).
3. Snapshot: copy entire CDN(all have vsdx) → CDN/Vn (V0, V1, V2, …) every run,
   even when no Visio text edits are applied (easy folder to copy out).
4. Apply safe Visio text edits (KeepStyle Aspose) inside that CDN/Vn;
   before each edited file, write Name__OLD_<stamp>.vsdx beside it (old + modified).
5. Write Actions Excel + JSON + TXT logs (alignment worklist stays with step 03).

Defaults
--------
  DNAC FINAL     : FINAL AP LIST.xlsx
  Visio Excel    : Visio.xlsx
  Visio source   : CDN(all have vsdx)
  CDN versions   : CDN/V1, CDN/V2, ... (auto; starts at V1)
  License        : Aspose.License.txt (same folder)
  Compare Excel  : Correct_Visio_Information_Compare.xlsx
  Actions Excel  : Correct_Visio_Information_Actions.xlsx
  Logs           : Correct_Visio_Information_log.json / .txt

Usage
-----
  python "Modification on Visio.py"
  python "Modification on Visio.py" --skip-link --no-apply
  python "Modification on Visio.py" --cdn auto
  python "Modification on Visio.py" --cdn "CDN\\\\V3"
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent

COMPARE_SOFT_PY = HERE / "compare_core.py"
LINK_BETTER_PY = HERE / "visio_extract_core.py"
KEEPSTYLE_PY = HERE / "modify_logic.py"

DEFAULT_FINAL = ROOT / "output" / "01_AP_Source_Catalog.xlsx"
DEFAULT_VISIO_XLSX = ROOT / "output" / "02a_Visio_Inventory.xlsx"
CDN_VERSIONS_ROOT = ROOT / "work" / "CDN"
DEFAULT_VISIO_FOLDER = ROOT / "drawings"
DEFAULT_CDN_WORK = "auto"
DEFAULT_LICENSE = ROOT / "Aspose.License.txt"
VERSION_DIR_RE = re.compile(r"^V(\d+)$", re.I)

DEFAULT_COMPARE_XLSX = ROOT / "output" / "03_Catalog_vs_Visio_Compare.xlsx"
# Set after compare write inside main(); step 04 gates apply rows from this path.
COMPARE_GATE_XLSX: Path | None = None
DEFAULT_ACTIONS_XLSX = ROOT / "output" / "04_Visio_Update_Actions.xlsx"
DEFAULT_LOG_STEM = ROOT / "output" / "04_Visio_Update_log"
DEFAULT_VISIO_VENDOR_XLSX = ROOT / "Results" / "02b_Visio_AP_Vendor.xlsx"


def _flag_yes(value) -> bool:
    return str(value or "").strip().casefold() in {"yes", "y", "true", "1"}


def _visio_vendor_confirmed(row: dict) -> str:
    """Return Cisco/Huawei when Visio vendor on the compare row is confirmed."""
    vendor = str(row.get("visio_vendor") or "").strip()
    conf = str(row.get("visio_vendor_confidence") or "").strip().casefold()
    legend = str(row.get("visio_page_legend") or "").strip().casefold()
    if vendor not in {"Cisco", "Huawei"}:
        return ""
    if conf == "confirmed" or legend in {"huawei_only", "cisco_only"}:
        return vendor
    return ""


def _cross_vendor_apply_block_reason(row: dict) -> str:
    """Block painting opposite-controller data onto a confirmed Visio vendor shape.

    Confirmed Huawei Visio must not be rewritten from a Cisco-only catalog row
    (and the reverse). Dual-homed rows are allowed through.
    """
    vis = _visio_vendor_confirmed(row)
    if not vis:
        return ""
    in_dnac = _flag_yes(row.get("in_DNAC"))
    in_nce = _flag_yes(row.get("in_NCE"))
    cat = str(row.get("ap_vendor") or "").strip()
    if vis == "Huawei" and in_dnac and not in_nce:
        return (
            "Visio confirmed Huawei — refuse Cisco/DNAC-only catalog edit "
            "(prefer NCE); keep drawing as Huawei"
        )
    if vis == "Cisco" and in_nce and not in_dnac:
        return (
            "Visio confirmed Cisco — refuse Huawei/NCE-only catalog edit "
            "(prefer DNAC); keep drawing as Cisco"
        )
    if vis == "Huawei" and cat == "Cisco" and not in_nce:
        return "Visio confirmed Huawei — refuse Cisco catalog row with no NCE"
    if vis == "Cisco" and cat == "Huawei" and not in_dnac:
        return "Visio confirmed Cisco — refuse Huawei catalog row with no DNAC"
    return ""


def _filter_cross_vendor_applies(buckets: dict) -> dict:
    """Move forbidden cross-vendor apply rows into skipped."""
    apply = list(buckets.get("apply") or [])
    skipped = list(buckets.get("skipped") or [])
    good = list(buckets.get("good") or [])
    kept: list[dict] = []
    for row in apply:
        reason = _cross_vendor_apply_block_reason(row)
        if reason:
            skipped.append(
                {
                    **row,
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "skip_reason": reason,
                }
            )
            continue
        kept.append(row)
    return {"good": good, "apply": kept, "skipped": skipped}


def _resolve_visio_vendor_path(explicit: str = "") -> Path | None:
    if explicit:
        path = Path(explicit)
        if not path.is_absolute():
            path = (HERE / path).resolve()
        return path if path.is_file() else None
    for path in (
        DEFAULT_VISIO_VENDOR_XLSX,
        ROOT / "output" / "02b_Visio_AP_Vendor.xlsx",
        HERE / "02b_Visio_AP_Vendor.xlsx",
    ):
        if path.is_file():
            return path
    return None


def _load_module(path: Path, name: str):
    if not path.is_file():
        raise SystemExit(f"Required module not found: {path}")
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None or spec.loader is None:
        raise SystemExit(f"Cannot load module: {path}")
    mod = importlib.util.module_from_spec(spec)
    # Register so dataclasses / pickle / relative patterns behave if needed
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _abs(path: Path) -> Path:
    return path if path.is_absolute() else (HERE / path)


def next_cdn_version_dir(versions_root: Path = CDN_VERSIONS_ROOT) -> Path:
    """Return the first free work/CDN/Vn folder, starting at V0."""
    versions_root.mkdir(parents=True, exist_ok=True)
    n = 0
    while (versions_root / f"V{n}").exists():
        n += 1
    return versions_root / f"V{n}"


def snapshot_cdn_to_version(
    source: Path,
    dest: Path,
    *,
    overwrite: bool = False,
) -> Path:
    """Place the whole Visio source tree into dest (a CDN/Vn folder).

    Hard links are used when the disk allows them, so the snapshot does not
    rewrite every drawing. A file is copied for real before step 04 edits it,
    so the source drawings stay unchanged.
    """
    if not source.is_dir():
        raise SystemExit(f"Visio source folder not found: {source}")
    if dest.exists():
        if not overwrite:
            raise SystemExit(
                f"Version folder already exists: {dest}\n"
                "Use --cdn auto for the next free Vn, or remove/rename the folder."
            )
        shutil.rmtree(dest)
    print(f"Snapshot CDN (hard link when the disk allows, else copy):\n  from: {source}\n  to:   {dest}", flush=True)
    try:
        from progress import heartbeat, emit as _progress_emit
    except Exception:
        def _progress_emit(step, message, **kwargs):
            return None

        class heartbeat:  # type: ignore
            def __init__(self, *a, **k):
                pass

            def __enter__(self):
                return self

            def __exit__(self, *a):
                return False

    files: list[Path] = []
    for dirpath, _dirnames, filenames in os.walk(source):
        rel_dir = Path(dirpath).relative_to(source)
        (dest / rel_dir).mkdir(parents=True, exist_ok=True)
        for name in filenames:
            files.append(Path(dirpath) / name)
    total = len(files)
    copied = 0
    nbytes = 0
    with heartbeat("04", "04 copying drawings to CDN", 20):
        for src in files:
            target = dest / src.relative_to(source)
            target.parent.mkdir(parents=True, exist_ok=True)
            try:
                os.link(src, target)
            except OSError:
                shutil.copy2(src, target)
            copied += 1
            try:
                nbytes += src.stat().st_size
            except OSError:
                pass
            if copied == 1 or copied % 10 == 0 or copied == total:
                gb = nbytes / (1024 ** 3)
                print(f"04 snapshot {copied}/{total} files, {gb:.2f} GB", flush=True)
                _progress_emit(
                    "04",
                    f"snapshot {copied}/{total}",
                    done=copied,
                    total=total,
                )
    print(f"Snapshot ready: {dest}", flush=True)
    return dest


def resolve_cdn_work(
    cdn_arg: str,
    source: Path,
) -> tuple[Path, bool]:
    """Resolve working CDN folder and whether a fresh snapshot was created.

    --cdn auto (default): next CDN/Vn + full copy of source.
    --cdn CDN/V3: use that path; copy source into it if missing.
    """
    raw = (cdn_arg or "auto").strip()
    if raw.lower() in {"", "auto", "next"}:
        dest = next_cdn_version_dir()
        snapshot_cdn_to_version(source, dest)
        return dest, True

    dest = _abs(Path(raw))
    if dest.exists():
        if not dest.is_dir():
            raise SystemExit(f"--cdn path exists but is not a folder: {dest}")
        print(f"Using existing CDN version folder (no re-copy): {dest}")
        return dest, False

    snapshot_cdn_to_version(source, dest)
    return dest, True


def run_link_better(visio_folder: Path, visio_xlsx: Path) -> Path:
    """Rebuild Visio.xlsx from drawings (Visio.py linker)."""
    link = _load_module(LINK_BETTER_PY, "correct_visio_link_better")
    print(f"Linking Visio AP/interface from: {visio_folder}")
    print(f"Writing Visio Excel: {visio_xlsx}")
    code = link.main(["--folder", str(visio_folder), "--xlsx", str(visio_xlsx)])
    if code != 0:
        raise SystemExit(f"Visio.py failed with code {code}")
    if not visio_xlsx.is_file():
        raise SystemExit(f"Link Excel was not created: {visio_xlsx}")
    return visio_xlsx


def _patch_keepstyle_combined_ap_labels(K) -> None:
    """Make KeepStyle AP edits safe for combined Visio text boxes.

    CPA-LAN Seg 36 (and similar) put switch + port + AP name + IP in one shape,
    with the AP name in the middle. Replace only that AP hostname span.
    Never overwrite switch / port / IP lines (the prior bug replaced ST1-… with the
    new AP and left the old AP name below).
    """

    _AP_HOST_RE = re.compile(r"(?i)(?<![A-Za-z0-9])AP\d{1,3}(?=(?:$|[-_/\s]))")
    # Visio AP-11. Used only when this text has no APn token.
    _AP_HYPHEN_NUMBER_RE = re.compile(
        r"(?i)(?<![A-Za-z0-9])AP-\d{1,3}(?=(?:$|[-_/\s]))"
    )

    def _host_token_search(text: str):
        """First APn match. AP-<digits> only when this text has no APn."""
        found = _AP_HOST_RE.search(text or "")
        if found:
            return found
        return _AP_HYPHEN_NUMBER_RE.search(text or "")

    _SWITCH_LINE_RE = re.compile(
        r"(?i)(?:^|/)(?:ST\d+|SWS\d*)-|C2960|C9300|C9200|C3750|C3650|C3850|"
        r"C9130|C9120|C9115|C2802|C3802|AIR-"
    )

    def _norm_label(text: str) -> str:
        if hasattr(K, "normalize_visio_label_text"):
            return K.normalize_visio_label_text(text or "")
        t = (text or "").replace("\u2028", "\n").replace("\u2029", "\n")
        for ch in "\u2010\u2011\u2012\u2013\u2014\u2015\u2212":
            t = t.replace(ch, "-")
        return re.sub(r"(?i)\b(AP\d{1,3})\s*-\s*", r"\1-", t)

    def _is_switch_line(line: str) -> bool:
        s = (line or "").strip()
        if not s:
            return False
        if _SWITCH_LINE_RE.search(s) and not _host_token_search(s):
            return True
        # Switch hostname with model token even if path shares site/floor/closet
        if re.search(r"(?i)(?:ST\d+|SWS\d*)-(?:C\d{4}|S\d{4})", s):
            return True
        return False

    def _is_ap_hostname_line(line: str) -> bool:
        s = (line or "").strip()
        if not s or _is_switch_line(s):
            return False
        if hasattr(K, "_is_pure_extra_line") and K._is_pure_extra_line(s):
            return False
        return bool(_host_token_search(s))

    def _path_line_before_ap(lines: list[str], ap_idx: int) -> str:
        """YTB-style: line above APx is Site_Floor_Closet_ (no APx, no switch)."""
        if ap_idx <= 0 or ap_idx >= len(lines):
            return ""
        prev = (lines[ap_idx - 1] or "").strip()
        if not prev or _is_switch_line(prev) or _host_token_search(prev):
            return ""
        if hasattr(K, "_is_pure_extra_line") and K._is_pure_extra_line(prev):
            return ""
        if not re.search(r"[_/]", prev):
            return ""
        return prev

    def _is_ap_name_continuation_line(line: str) -> bool:
        if hasattr(K, "_is_ap_name_continuation_line"):
            return bool(K._is_ap_name_continuation_line(line))
        s = (line or "").strip()
        if not s or _host_token_search(s) or _is_switch_line(s):
            return False
        if hasattr(K, "_is_pure_extra_line") and K._is_pure_extra_line(s):
            return False
        return bool(re.match(r"^[A-Za-z0-9][A-Za-z0-9 _./&()'’\-]*$", s))

    def _continuation_belongs_to_ap_hostname(host_flat: str, cont_line: str) -> bool:
        if hasattr(K, "_continuation_belongs_to_ap_hostname"):
            return bool(K._continuation_belongs_to_ap_hostname(host_flat, cont_line))
        cont = re.sub(r"[\s\r\n]+", "", (cont_line or "").strip())
        host = re.sub(r"[\s\r\n]+", "", host_flat or "")
        if not cont or not host:
            return False
        hu, cu = host.upper(), cont.upper()
        if hu.endswith("-") or hu.endswith("_"):
            return True
        return hu.endswith(cu)

    def _expand_line_index_through_continuations(lines: list[str], ap_i: int) -> int:
        """Include wrap/orphan desc lines after an APx hostname line."""
        if hasattr(K, "_expand_ap_line_index_through_continuations"):
            return int(K._expand_ap_line_index_through_continuations(lines, ap_i))
        if ap_i < 0 or ap_i >= len(lines):
            return ap_i
        end_i = ap_i
        taken = 0
        for j in range(ap_i + 1, len(lines)):
            if not (lines[j] or "").strip():
                break
            if not _is_ap_name_continuation_line(lines[j]):
                break
            host_flat = "".join(lines[ap_i : end_i + 1])
            if not _continuation_belongs_to_ap_hostname(host_flat, lines[j]):
                break
            end_i = j
            taken += 1
            if taken >= 2:
                break
        return end_i

    def _flatten_ap_hint_from_lines(lines: list[str], ap_i: int) -> str:
        """Flatten path (optional) + APx + wrap desc into one hostname hint.

        Orphan leftover lines (desc already present in the APx line) are covered by
        the span expand for rewrite, but must not be concatenated into the hint.
        """
        if ap_i < 0 or ap_i >= len(lines):
            return ""
        end_i = _expand_line_index_through_continuations(lines, ap_i)
        parts: list[str] = []
        prev = _path_line_before_ap(lines, ap_i)
        if prev:
            parts.append(prev.strip())
        for j in range(ap_i, end_i + 1):
            ln = (lines[j] or "").strip()
            if not ln:
                continue
            host_so_far = re.sub(r"[\r\n]+", "", "".join(parts))
            cont_flat = re.sub(r"[\s\r\n]+", "", ln)
            # Skip orphan desc already suffix of the hostname (post-botch cleanup)
            if (
                j > ap_i
                and host_so_far
                and cont_flat
                and host_so_far.upper().endswith(cont_flat.upper())
                and not (host_so_far.endswith("-") or host_so_far.endswith("_"))
            ):
                continue
            parts.append(ln)
        return K.display_name(re.sub(r"[\r\n]+", "", "".join(parts)))

    def _extract_ap_hostname_hint(*candidates: str) -> str:
        """Pick a single AP hostname; never a multi-line switch+port+AP block.

        For YTB 2-line labels (path on line 1, APx-desc on line 2), return the
        *full* flattened hostname — not bare APx-desc. Bare APx hints made
        replace rewrite only line 2 with Site/Floor/.../APx and doubled the path.

        Also joins ``AP12-`` + ``Male-toilet`` (and orphan leftover desc lines).
        """
        for raw in candidates:
            if not (raw or "").strip():
                continue
            text_lf = raw.replace("\r\n", "\n").replace("\r", "\n")
            # Keep blanks out of indexing but preserve order for continuation expand
            lines = [ln for ln in text_lf.split("\n") if ln.strip()]
            # Prefer path + APx (+ wrap desc) hostname
            for i, ln in enumerate(lines):
                if not _is_ap_hostname_line(ln):
                    continue
                return _flatten_ap_hint_from_lines(lines, i)
            # Flat single token with APn
            flat = re.sub(r"[\r\n]+", "", raw).strip()
            if flat and _host_token_search(flat) and not _is_switch_line(flat):
                # If flat still contains a port/IP, strip trailing junk
                flat = re.split(r"\b\d{1,3}(?:\.\d{1,3}){3}\b", flat, maxsplit=1)[0].strip()
                flat = re.split(
                    r"(?i)\b(?:GigabitEthernet|Gi|GE|Te|MultiGE)\b", flat, maxsplit=1
                )[0].strip()
                if _is_ap_hostname_line(flat):
                    return K.display_name(flat)
        return ""

    def _expand_span_end_for_wrapped_desc(
        lines: list[str], start: int, end: int
    ) -> int:
        """Widen end so ``AP12-`` + next ``Male-toilet`` (or orphan desc) stay one hostname."""
        if end < start or end >= len(lines):
            return end
        # Find the APx line inside [start, end] (usually end, or last with APx)
        ap_i = end
        for i in range(end, start - 1, -1):
            if _host_token_search(lines[i] or ""):
                ap_i = i
                break
        return _expand_line_index_through_continuations(lines, ap_i)

    def _locate_ap_span(text_lf: str, old_ap: str) -> tuple[int, int, str] | None:
        ap_hint = _extract_ap_hostname_hint(old_ap)
        if not ap_hint or not (text_lf or "").strip():
            return None
        target = K.normalize_name(ap_hint)
        if not target:
            return None
        lines = text_lf.split("\n")
        n = len(lines)

        def _pack(start: int, end: int) -> tuple[int, int, str]:
            end = _expand_span_end_for_wrapped_desc(lines, start, end)
            span = "\n".join(lines[start : end + 1])
            return start, end, span

        # Multi-line AP hostname FIRST (path on line 1, APxx on line 2).
        # Must win over bare APx line match — otherwise line 2 is replaced with the
        # full Site/Floor/.../APx string and the path is duplicated.
        # Also allow desc wrap on line 3 (AP12- / Male-toilet) via expand.
        for start in range(n):
            if _is_switch_line(lines[start]) or (
                hasattr(K, "_is_pure_extra_line") and K._is_pure_extra_line(lines[start])
            ):
                continue
            for end in range(start, min(n, start + 4)):
                if end > start:
                    nxt = lines[end]
                    if not nxt.strip():
                        break
                    if _is_switch_line(nxt) or (
                        hasattr(K, "_is_pure_extra_line") and K._is_pure_extra_line(nxt)
                    ):
                        break
                    # Allow desc continuation without APx when prior AP line incomplete
                    if not _host_token_search(nxt) and not _is_ap_name_continuation_line(
                        nxt
                    ):
                        if end > start and not _path_line_before_ap(lines, end):
                            break
                span_lines = lines[start : end + 1]
                if any(_is_switch_line(x) for x in span_lines):
                    break
                span = "\n".join(span_lines)
                span_flat = re.sub(r"[\r\n]+", "", span)
                if K.normalize_name(span_flat) == target:
                    return _pack(start, end)
                if len(K.normalize_name(span_flat)) > len(target) + 2:
                    break

        # Single-line AP hostname (skip switch / port / IP). Expand upward when the
        # previous line is a path prefix (YTB). Expand downward for wrapped desc.
        for i, ln in enumerate(lines):
            if not _is_ap_hostname_line(ln) and not (
                ln.strip() and K.normalize_name(ln) == target
            ):
                if K.normalize_name(ln.strip()) != target:
                    continue
            core = ln.strip()
            prev = _path_line_before_ap(lines, i)
            if prev:
                span = prev + "\n" + core
                if K.normalize_name(re.sub(r"[\r\n]+", "", span)) == target or _host_token_search(
                    core
                ):
                    # Prefer expanded span when hint is full or AP-only
                    if (
                        K.normalize_name(re.sub(r"[\r\n]+", "", span)) == target
                        or K.normalize_name(core) == target
                        or target.endswith(K.normalize_name(core))
                    ):
                        return _pack(i - 1, i)
            if K.normalize_name(core) == target:
                return _pack(i, i)
            m = re.match(
                r"^(?P<ap>.*?AP\d{1,3}[A-Za-z0-9_&-]*)(?P<rest>\s+.*)$",
                core,
                flags=re.I,
            )
            if not m:
                # AP-11 only. A line that already matched APn above is unchanged.
                m = re.match(
                    r"^(?P<ap>.*?AP-\d{1,3}[A-Za-z0-9_&-]*)(?P<rest>\s+.*)$",
                    core,
                    flags=re.I,
                )
            if m and K.normalize_name(m.group("ap")) == target:
                return _pack(i, i)
            # Wrapped incomplete AP line vs flat catalog target
            if _host_token_search(ln) and re.search(r"[-_]\s*$", ln.rstrip()):
                packed = _pack(i - 1 if prev else i, i)
                if K.normalize_name(re.sub(r"[\r\n]+", "", packed[2])) == target:
                    return packed
        return None

    def _new_ap_label_text(old_text: str, old_ap: str, new_ap: str) -> str:
        """Order-preserving AP rewrite: splice hostname only (via modify_logic).

        Never prefer an AP+extras rebuild that reorders switch/port/IP lines.
        Fall back to line-span surgery only when modify_logic refuses, still
        splicing in place so surrounding lines keep their sequence.
        """
        old = old_text or ""
        # Multi-AP annotation boxes: refuse entirely
        if hasattr(K, "_unique_ap_ids") and len(K._unique_ap_ids(old)) > 1:
            return old

        primary = _ml_new_ap_label_text(old_text, old_ap, new_ap)
        if primary and _AP_HOST_RE.search(_norm_label(primary)):
            lost = (
                K.missing_must_keep_tokens(old, primary)
                if hasattr(K, "missing_must_keep_tokens")
                else []
            )
            # Accept only when splice actually changed the label (order-preserving).
            if not lost and K._norm_cmp(primary) != K._norm_cmp(old):
                return primary

        text_lf = old.replace("\r\n", "\n").replace("\r", "\n")
        lines = text_lf.split("\n")

        new_flat = (new_ap or "").replace("\r\n", "\n").replace("\r", "\n").strip()
        if hasattr(K, "peel_embedded_extras"):
            new_flat, _ = K.peel_embedded_extras(new_flat)
            new_flat = re.sub(r"[\r\n]+", "", new_flat or "").strip() or new_flat
        if not new_flat:
            return new_flat if new_flat else (primary or old)

        ap_hint = _extract_ap_hostname_hint(old_ap, old)
        loc = _locate_ap_span(text_lf, ap_hint) if ap_hint else None
        if loc is None and old_ap:
            loc = _locate_ap_span(text_lf, K.display_name(old_ap))

        if loc is None:
            return old

        start, end, span = loc
        if any(_is_switch_line(lines[i]) for i in range(start, end + 1)):
            return old

        span_lines = lines[start : end + 1]
        last = span_lines[-1]
        trail_m = re.search(r"([ \t]+)$", last)
        trail = trail_m.group(1) if trail_m else ""
        # Same-line IP/port after hostname on the last span line must stay put
        leftover = ""
        host_core = span
        if start == end:
            core_info = (
                K._hostname_core_in_line(last)
                if hasattr(K, "_hostname_core_in_line")
                else None
            )
            if core_info:
                host_core, core_end = core_info
                leftover = last[core_end:]
            elif len(last) > len(span) and last.startswith(span):
                host_core = span
                leftover = last[len(span) :]
        layout_lines = span_lines[:-1] + [
            host_core if start == end else last.rstrip(" \t")
        ]
        layout = "\n".join(layout_lines).strip("\n")
        if hasattr(K, "peel_embedded_extras"):
            layout, embedded = K.peel_embedded_extras(layout)
            if embedded and embedded not in leftover:
                leftover = (
                    (leftover + " " + embedded).strip()
                    if leftover and "\n" not in embedded
                    else (leftover or embedded)
                )
        if not layout.strip():
            layout = ap_hint or new_flat
        formatted = K.format_ap_name_like_old(layout, new_flat)
        fmt_lf = formatted.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
        fmt_lines = fmt_lf.split("\n") if fmt_lf else []
        if fmt_lines and leftover:
            if "\n" not in leftover.replace("\r\n", "\n"):
                fmt_lines[-1] = fmt_lines[-1].rstrip(" \t") + (
                    leftover
                    if leftover.startswith((" ", "\t"))
                    else " " + leftover.lstrip(" \t")
                )
            else:
                fmt_lines.extend(leftover.replace("\r\n", "\n").split("\n"))
        elif fmt_lines and trail and start == end and not leftover:
            fmt_lines[-1] = fmt_lines[-1] + trail
        new_lines = lines[:start] + fmt_lines + lines[end + 1 :]
        body = "\n".join(new_lines)
        if hasattr(K, "_apply_trailing_newlines"):
            body = K._apply_trailing_newlines(body, old)
        elif "\r\n" in old:
            body = body.replace("\n", "\r\n")
        if hasattr(K, "missing_must_keep_tokens"):
            if K.missing_must_keep_tokens(old, body):
                return old
        return body

    def _split_ap_label_and_extras(old_text: str, old_ap: str = "") -> tuple[str, str]:
        """Split AP hostname from extras (IP/port/switch). Never drop extras.

        Earlier this returned (span, '') whenever a span was located, which deleted
        IPs from combined AP+IP boxes on write. Always compute extras as the
        remainder + any embedded IP/port peeled from the AP span.
        """
        old = old_text or ""
        if not old.strip():
            return "", ""
        text_lf = old.replace("\r\n", "\n").replace("\r", "\n")
        lines = text_lf.split("\n")
        ap_hint = _extract_ap_hostname_hint(old_ap, old)

        def _peel(ap: str, extras: str) -> tuple[str, str]:
            if hasattr(K, "peel_embedded_extras"):
                ap2, ex2 = K.peel_embedded_extras(ap)
                if hasattr(K, "_merge_extra_blocks"):
                    return ap2, K._merge_extra_blocks(extras, ex2)
                merged = "\n".join(
                    x for x in (extras, ex2) if (x or "").strip()
                )
                return ap2, merged
            return ap, extras

        # Prefer robust split from modify_logic (preserves IP/port lines).
        ap0, ex0 = _orig_split(old_text, ap_hint or old_ap)
        if (ap0 or "").strip() and _host_token_search(_norm_label(ap0)):
            return _peel(ap0, ex0)

        if ap_hint:
            loc = _locate_ap_span(text_lf, ap_hint)
            if loc is not None:
                start, end, span = loc
                if not _is_switch_line(span):
                    before_lines = lines[:start]
                    after_lines = lines[end + 1 :]
                    extras = "\n".join(before_lines + after_lines)
                    return _peel(span, extras)

        # Switch present without a clear AP span — refuse unsafe leading-block split
        if any(_is_switch_line(ln) for ln in lines):
            return "", ""
        return _peel(*( _orig_split(old_text, ap_hint or old_ap)))

    def _text_matches_expected(
        actual: str, expected: str, mode: str, old_port: str = "", new_port: str = ""
    ) -> bool:
        if mode != "ap":
            return _orig_text_matches(actual, expected, mode, old_port, new_port)

        actual = _norm_label(actual)
        expected = _norm_label(expected)
        if not (actual or "").strip():
            return False
        # Protected IP/MAC/iface tokens in expected must remain in actual.
        if hasattr(K, "missing_must_keep_tokens"):
            if K.missing_must_keep_tokens(expected, actual):
                return False
        # New AP hostname must be present
        exp_ap = _extract_ap_hostname_hint(expected) or re.sub(
            r"[\r\n]+", "", expected or ""
        ).strip()
        if exp_ap and K.normalize_name(exp_ap) not in K.normalize_name(actual):
            return False

        # Combined boxes: every switch line from expected (or from a preserved layout)
        # must remain; expected is full rebuilt label when our builder ran.
        exp_lf = (expected or "").replace("\r\n", "\n").replace("\r", "\n")
        act_lf = (actual or "").replace("\r\n", "\n").replace("\r", "\n")
        for ln in exp_lf.split("\n"):
            if _is_switch_line(ln) and K.normalize_name(ln) not in K.normalize_name(actual):
                return False
            if hasattr(K, "_is_pure_extra_line") and K._is_pure_extra_line(ln):
                core = ln.strip()
                if core and core not in act_lf and not K._text_has(actual, core):
                    return False

        # Exact / normalize equality still OK
        if K.normalize_name(actual) == K.normalize_name(expected):
            return True
        if K._norm_cmp(actual).strip() == K._norm_cmp(expected).strip():
            return True
        # Reject orphan wrap leftovers (e.g. full AP12-Male-toilet + leftover Male-toilet)
        # that make actual a strict alphanumeric superset of expected.
        if hasattr(K, "_alnum_skeleton"):
            act_s = K._alnum_skeleton(actual)
            exp_s = K._alnum_skeleton(expected)
            if exp_s and act_s != exp_s and exp_s in act_s and len(act_s) > len(exp_s):
                return False
        # Accept when expected full label's non-AP lines are preserved and new AP present
        if exp_ap and K.normalize_name(exp_ap) in K.normalize_name(actual):
            for ln in exp_lf.split("\n"):
                if not ln.strip():
                    continue
                if _is_ap_hostname_line(ln):
                    continue
                if ln.strip() and not K._text_has(actual, ln.strip()):
                    return False
            return True
        return False

    def _apply_text_change(
        page,
        shape_id: int,
        *,
        mode: str,
        new_text: str,
        old_text: str = "",
        old_port: str = "",
        new_port: str = "",
        old_ap_name: str = "",
    ) -> tuple[str, str, int]:
        """Wrapper: resolve a real AP hostname hint before KeepStyle AP rewrite."""
        if mode != "ap":
            return _orig_apply_text_change(
                page,
                shape_id,
                mode=mode,
                new_text=new_text,
                old_text=old_text,
                old_port=old_port,
                new_port=new_port,
            )

        # Resolve shape first so we can read live text for hint extraction
        if old_port:
            needle = old_port
        elif old_ap_name or old_text:
            needle = re.sub(r"[\r\n]+", "", old_ap_name or old_text).strip()
        else:
            needle = ""
        # Needle may be inventory-chopped ASCII; also try APx token only
        shape = K._find_editable_text_shape(page, int(shape_id), must_contain=needle)
        if shape is None and needle:
            m_ap = re.search(r"(?i)AP\d{1,3}", needle)
            if m_ap:
                shape = K._find_editable_text_shape(
                    page, int(shape_id), must_contain=m_ap.group(0)
                )
        if shape is None:
            shape = K._find_editable_text_shape(page, int(shape_id), must_contain="")
        if shape is None:
            raise RuntimeError(f"Shape id {shape_id} not found")
        before_raw = K._pure_text(shape)
        before = _norm_label(before_raw)
        requested_ap = _norm_label(new_text or "").replace("\r\n", "\n").replace(
            "\r", "\n"
        ).strip()
        if not requested_ap:
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: empty recommended AP name "
                f"(would wipe text; before={before_raw!r})"
            )
        # Strip accidental extras from requested AP
        req_hint = _extract_ap_hostname_hint(requested_ap) or requested_ap
        if not req_hint or not _AP_HOST_RE.search(_norm_label(req_hint)):
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: recommended name has no APx "
                f"(requested={requested_ap!r})"
            )
        # Prefer live shape text first so a chopped inventory hint (…/AP11) cannot
        # hide the full hostname (…/AP11-Lift_Lobby) already on the drawing.
        ap_hint = _extract_ap_hostname_hint(
            before, _norm_label(old_text), _norm_label(old_ap_name)
        )
        if not ap_hint:
            # Do not guess from leading switch line
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: could not locate AP hostname "
                f"in combined label (before={before_raw!r})"
            )

        rebuilt = _new_ap_label_text(before or _norm_label(old_text), ap_hint, req_hint)
        if not (rebuilt or "").strip() or not _AP_HOST_RE.search(_norm_label(rebuilt)):
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: rebuild empty/missing APx "
                f"(before={before_raw!r} rebuilt={rebuilt!r})"
            )
        if _is_switch_line(before.split("\n")[0] if before else "") and K.normalize_name(
            rebuilt
        ) == K.normalize_name(req_hint):
            # Builder wiped a combined box down to bare AP — refuse
            raise RuntimeError(
                f"AP edit refused on shape {shape_id}: rebuild would drop switch/port "
                f"(before={before_raw!r} rebuilt={rebuilt!r})"
            )
        if hasattr(K, "missing_must_keep_tokens"):
            lost = K.missing_must_keep_tokens(before_raw or before, rebuilt or "")
            if lost:
                raise RuntimeError(
                    f"AP edit refused on shape {shape_id}: rebuild would drop "
                    f"protected token(s) {lost!r} "
                    f"(before={before_raw!r} rebuilt={rebuilt!r})"
                )
        # Live shape already shows the intended label — skip the Aspose rewrite.
        if hasattr(K, "_labels_same_for_write") and K._labels_same_for_write(
            before_raw, rebuilt
        ):
            return before_raw, before_raw, K._shape_id(shape) or int(shape_id)

        # Unicode line-separators / typographic dashes: partial FormatTxt run
        # replaces often leave orphan tails (e.g. "-Lift_Lobby"). Force a full
        # label rewrite instead of surgical substring edits.
        quirky = bool(
            re.search(r"[\u2028\u2029\u2010-\u2015\u2212]", before_raw or "")
        )
        # AP-name-only boxes: always write the whole shape (trusted catalog name).
        # Surgical span edits can leave orphan desc lines (AP12- / Male-toilet).
        name_only = bool(
            hasattr(K, "is_ap_name_only_label")
            and K.is_ap_name_only_label(before_raw or before)
        )
        if not quirky and not name_only:
            # Surgical: replace only the AP hostname span (never IP/port extras).
            ap_span, _extras = _split_ap_label_and_extras(
                before or before_raw, ap_hint
            )
            span_core = (ap_span or "").rstrip(" \t")
            if span_core and _host_token_search(_norm_label(span_core)):
                if hasattr(K, "peel_embedded_extras"):
                    span_core, _ = K.peel_embedded_extras(span_core)
                formatted = K.format_ap_name_like_old(span_core, req_hint)
                if span_core and formatted and span_core != formatted:
                    if K._mutate_full_text_in_txt_runs(shape, span_core, formatted):
                        after = K._pure_text(shape)
                        if _text_matches_expected(after, rebuilt, "ap"):
                            return before_raw, after, K._shape_id(shape) or int(shape_id)
                    if K._replace_text_variants(shape, span_core, formatted):
                        after = K._pure_text(shape)
                        if _text_matches_expected(after, rebuilt, "ap"):
                            return before_raw, after, K._shape_id(shape) or int(shape_id)

            for src in (before, before_raw, old_text):
                if not (src or "").strip():
                    continue
                if K._mutate_full_text_in_txt_runs(shape, src, rebuilt):
                    after = K._pure_text(shape)
                    if _text_matches_expected(after, rebuilt, "ap"):
                        return before_raw, after, K._shape_id(shape) or int(shape_id)
                K._replace_text_variants(shape, src, rebuilt)
                after = K._pure_text(shape)
                if _text_matches_expected(after, rebuilt, "ap"):
                    return before_raw, after, K._shape_id(shape) or int(shape_id)

        K._force_set_whole_text(shape, rebuilt)
        after = K._pure_text(shape)
        if _text_matches_expected(after, rebuilt, "ap"):
            return before_raw, after, K._shape_id(shape) or int(shape_id)

        raise RuntimeError(
            f"Text change did not stick on shape {shape_id} "
            f"(before={before_raw!r} after={after!r} expected={rebuilt!r})"
        )

    _orig_split = K._split_ap_label_and_extras
    _orig_text_matches = K._text_matches_expected
    _orig_apply_text_change = K._apply_text_change
    _orig_apply_visio_edits = K.apply_visio_edits
    _ml_new_ap_label_text = K._new_ap_label_text

    def _apply_text_change_bound(
        page,
        shape_id: int,
        *,
        mode: str,
        new_text: str,
        old_text: str = "",
        old_port: str = "",
        new_port: str = "",
    ):
        return _apply_text_change(
            page,
            shape_id,
            mode=mode,
            new_text=new_text,
            old_text=old_text,
            old_port=old_port,
            new_port=new_port,
            old_ap_name=old_text if mode == "ap" else "",
        )

    def apply_visio_edits(apply_rows, *args, **kwargs):
        safe_rows = []
        for row in apply_rows:
            r = dict(row)
            if r.get("will_edit_ap"):
                # Force AP hostname into ap_text so edits get a clean hint (not full box)
                r["ap_text"] = r.get("visio_ap_name") or _extract_ap_hostname_hint(
                    r.get("ap_text") or "", r.get("visio_ap_name") or ""
                )
            safe_rows.append(r)
        prev = K._apply_text_change
        K._apply_text_change = _apply_text_change_bound
        try:
            return _orig_apply_visio_edits(safe_rows, *args, **kwargs)
        finally:
            K._apply_text_change = prev

    K._locate_ap_span = _locate_ap_span
    K._extract_ap_hostname_hint = _extract_ap_hostname_hint
    K._is_switch_line = _is_switch_line
    K._new_ap_label_text = _new_ap_label_text
    K._split_ap_label_and_extras = _split_ap_label_and_extras
    K._text_matches_expected = _text_matches_expected
    K._apply_text_change = _apply_text_change_bound
    K.apply_visio_edits = apply_visio_edits


def merge_cosmetic_ap_buckets(K, buckets: dict) -> dict:
    """Promote spacing/symbol-only Visio quirks into apply + Actions/log records.

    - If an AP name edit to DNAC/LLDP/NCE already exists, leave that target.
    - If names already match but Visio text has cosmetic quirks, add will_edit_ap
      using the catalog hostname when available (else cleaned Visio hostname).
    """
    good = list(buckets.get("good") or [])
    apply = list(buckets.get("apply") or [])
    skipped = list(buckets.get("skipped") or [])

    cosmetic_fn = getattr(K, "cosmetic_ap_edit_target", None)
    if not callable(cosmetic_fn):
        try:
            import modify_logic as _ml

            cosmetic_fn = _ml.cosmetic_ap_edit_target
            if not getattr(K, "REC_AP_COSMETIC_PREFIX", None):
                K.REC_AP_COSMETIC_PREFIX = _ml.REC_AP_COSMETIC_PREFIX
        except Exception:
            return buckets

    rec_cosmetic = getattr(
        K, "REC_AP_COSMETIC_PREFIX", "Update Visio AP name (cosmetic spacing/symbol): "
    )

    def row_key(r: dict) -> tuple:
        return (
            (r.get("visio_source_file") or "").replace("\\", "/").lower(),
            str(r.get("ap_shape_id") or ""),
        )

    new_good: list[dict] = []
    new_apply: list[dict] = []
    seen_apply = {row_key(r) for r in apply}

    def already_name_edit(row: dict) -> bool:
        if row.get("will_edit_ap"):
            return True
        return bool(K.extract_recommended_ap(row.get("recommend_visio_ap_name") or ""))

    def enrich_cosmetic(row: dict, *, from_good: bool) -> tuple[dict, bool]:
        if not row.get("paired"):
            return row, False
        if not row.get("ap_shape_id") or not row.get("visio_source_file"):
            return row, False
        if already_name_edit(row):
            return row, False

        target, needs = cosmetic_fn(row)
        if not needs or not target:
            return row, False

        out = dict(row)
        out["will_edit_ap"] = True
        out["recommend_visio_ap_name"] = f"{rec_cosmetic}{target}"
        note = (out.get("skip_reason") or "").strip()
        tag = "Visio cosmetic spacing/symbol"
        out["skip_reason"] = f"{note}; {tag}" if note else tag
        if from_good:
            out["will_edit_port"] = bool(out.get("will_edit_port"))
        return out, True

    for row in apply:
        enriched, moved = enrich_cosmetic(row, from_good=False)
        if moved:
            enriched["will_edit_port"] = bool(row.get("will_edit_port"))
        new_apply.append(enriched)

    for row in good:
        enriched, moved = enrich_cosmetic(row, from_good=True)
        if moved and row_key(enriched) not in seen_apply:
            new_apply.append(enriched)
            seen_apply.add(row_key(enriched))
        else:
            new_good.append(row)

    return {"good": new_good, "apply": new_apply, "skipped": skipped}


# Set by ``main()`` from ``--soft``. Soft Path A stays review-only unless True.
_APPLY_SOFT = False


def classify_for_correct(all_results: list[dict], K) -> dict[str, list[dict]]:
    """KeepStyle hard-pair rules + soft Path A rows with recommends.

    Default: soft Path A is review-only (Excel recommends, no Visio write).
    With ``--soft`` (``_APPLY_SOFT``): promote soft recommends into apply, and
    always set ``link_review_tag=review_soft_path_a`` so step 05 drops them to
    Review auto-updated (never Finished).
    """
    paired_rows = [r for r in all_results if r.get("paired")]
    buckets = K.classify_action_rows(paired_rows)
    good = list(buckets["good"])
    apply = list(buckets["apply"])
    skipped = list(buckets["skipped"])
    apply_soft = bool(_APPLY_SOFT)

    for row in all_results:
        if row.get("paired"):
            continue
        if not row.get("soft_port_hint") and not row.get("soft_hint"):
            continue

        rec_ap = row.get("recommend_visio_ap_name") or ""
        rec_port = row.get("recommend_visio_port") or ""
        port_status = row.get("port_status") or ""
        dnac_port = row.get("dnac_port") or ""
        nearest = row.get("nearest_visio_ap_name") or ""

        if not apply_soft:
            # Soft Path A is review-only: keep recommends in Excel, do not auto-write.
            skip_bits = [
                "soft Path A near-miss (not hard-paired)",
                "review only — soft Path A does not auto-edit Visio",
            ]
            if not nearest:
                skip_bits.append("No nearest Visio AP")
            skipped.append(
                {
                    **row,
                    "visio_ap_name": nearest or row.get("visio_ap_name", ""),
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "will_edit_ip": False,
                    "link_review_tag": "",
                    "skip_reason": "; ".join(skip_bits),
                }
            )
            continue

        # --soft: write recommended name/port, always tag for human review.
        skip_bits = [
            "soft Path A near-miss (not hard-paired)",
            "applied with --soft — write the 03 planned Visio text as a normal update",
        ]
        if not nearest:
            skip_bits.append("No nearest Visio AP")
            skipped.append(
                {
                    **row,
                    "visio_ap_name": nearest or row.get("visio_ap_name", ""),
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "will_edit_ip": False,
                    "link_review_tag": "",
                    "skip_reason": "; ".join(skip_bits),
                }
            )
            continue

        can_ap = bool(K.extract_recommended_ap(rec_ap))
        update_port_prefix = getattr(
            K, "REC_PORT_UPDATE_PREFIX", "Update Visio port to: "
        )
        can_port = (
            port_status == "differ"
            and K.is_valid_dnac_port(dnac_port)
            and bool(rec_port.startswith(update_port_prefix))
        )
        trusted_ip = str(row.get("trusted_ip") or row.get("ip") or "").strip()
        visio_ip = str(row.get("visio_ip") or "").strip()
        can_ip = bool(trusted_ip and trusted_ip != visio_ip)
        if can_ap and not row.get("ap_shape_id"):
            skip_bits.append("No ap_shape_id for AP name edit")
            can_ap = False
        if can_port and not row.get("interface_shape_id"):
            skip_bits.append("No interface_shape_id for port edit")
            can_port = False
        if can_ip and not (row.get("visio_ip_shape_id") or row.get("ap_shape_id")):
            skip_bits.append("No Visio shape id for AP IP edit")
            can_ip = False
        if not row.get("visio_source_file"):
            skip_bits.append("No Visio source_file")
            can_ap = False
            can_port = False
            can_ip = False

        if can_ap or can_port or can_ip:
            apply.append(
                {
                    **row,
                    "visio_ap_name": nearest or row.get("visio_ap_name", ""),
                    "will_edit_ap": can_ap,
                    "will_edit_port": can_port,
                    "will_edit_ip": can_ip,
                    "link_review_tag": "",
                    "soft_applied": "yes",
                    "skip_reason": "; ".join(skip_bits),
                }
            )
        else:
            skipped.append(
                {
                    **row,
                    "visio_ap_name": nearest or row.get("visio_ap_name", ""),
                    "will_edit_ap": False,
                    "will_edit_port": False,
                    "will_edit_ip": False,
                    "link_review_tag": "",
                    "skip_reason": "; ".join(skip_bits)
                    or "Soft Path A — nothing safe to write",
                }
            )

    # Unpaired DNAC with no soft hint
    seen_uids = {
        (r.get("final_sheet"), r.get("final_row"), r.get("dnac_ap_name"))
        for r in good + apply + skipped
    }
    for row in all_results:
        if row.get("paired") or row.get("soft_port_hint") or row.get("soft_hint"):
            continue
        key = (row.get("final_sheet"), row.get("final_row"), row.get("dnac_ap_name"))
        if key in seen_uids:
            continue
        if not row.get("dnac_ap_name"):
            continue
        skipped.append({**row, "skip_reason": "DNAC AP and Visio AP not paired (no soft Path A)"})

    return _filter_cross_vendor_applies(
        merge_cosmetic_ap_buckets(
            K, {"good": good, "apply": apply, "skipped": skipped}
        )
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--final",
        default=str(DEFAULT_FINAL),
        help="DNAC / FINAL AP LIST Excel",
    )
    parser.add_argument(
        "--visio-xlsx",
        default=str(DEFAULT_VISIO_XLSX),
        help="Visio AP/interface Excel (Links from Link_better)",
    )
    parser.add_argument(
        "--visio-folder",
        default="",
        help="Folder of .vsdx/.vsd drawings to (re)link with Link_better before compare",
    )
    parser.add_argument(
        "--all-visio-bundles",
        action="store_true",
        help=(
            "Scan every Visio D-M-YYYY folder under drawings/ (old behaviour). "
            "Default: use only the latest dated bundle."
        ),
    )
    parser.add_argument(
        "--skip-link",
        action="store_true",
        help="Do not re-run Link_better; use existing --visio-xlsx",
    )
    parser.add_argument(
        "--cdn",
        default=str(DEFAULT_CDN_WORK),
        help=(
            r'Working CDN version folder. Default "auto" = copy full '
            r"CDN(all have vsdx) into next CDN/Vn (V1, V2, …). "
            r"Pass e.g. CDN\V3 to use/create that folder."
        ),
    )
    parser.add_argument(
        "--skip-snapshot",
        action="store_true",
        help="Do not copy CDN(all have vsdx); require --cdn to an existing folder",
    )
    parser.add_argument("--out-compare", default=str(DEFAULT_COMPARE_XLSX))
    parser.add_argument("--out-actions", default=str(DEFAULT_ACTIONS_XLSX))
    parser.add_argument("--log-stem", default=str(DEFAULT_LOG_STEM))
    parser.add_argument("--license", default="", help="Aspose.Diagram license path")
    parser.add_argument(
        "--visio-vendor",
        default="",
        help="02b_Visio_AP_Vendor.xlsx for vendor-aware pairing (default: auto-detect)",
    )
    parser.add_argument(
        "--legacy-name-pair",
        action="store_true",
        help="Name-only pairing (ignore Visio vendor) — old 04_1 behaviour",
    )
    parser.add_argument(
        "--no-apply",
        action="store_true",
        help="Compare + Excel/logs + CDN snapshot only; do not modify Visio text",
    )
    parser.add_argument(
        "--reuse-03",
        action="store_true",
        help="Use the existing 03 compare workbook and do not pair catalog vs Visio again",
    )
    parser.add_argument(
        "--soft",
        action="store_true",
        help=(
            "Also apply soft Path A near-miss renames/ports to Visio. "
            "Phase 2 --soft writes the 03 planned Visio text. "
            "Default off — soft Path A stays review-only."
        ),
    )
    args = parser.parse_args(argv)

    global _APPLY_SOFT
    _APPLY_SOFT = bool(getattr(args, "soft", False))

    final_path = _abs(Path(args.final))
    visio_xlsx = _abs(Path(args.visio_xlsx))
    out_compare = _abs(Path(args.out_compare))
    out_actions = _abs(Path(args.out_actions))
    log_stem = _abs(Path(args.log_stem))
    license_path = Path(args.license) if args.license else DEFAULT_LICENSE
    if not license_path.is_file():
        license_path = Path(args.license) if args.license else None

    from visio_drawings_root import resolve_or_default

    allow_all = bool(getattr(args, "all_visio_bundles", False))
    explicit_vf = _abs(Path(args.visio_folder)) if args.visio_folder else None
    visio_source, visio_bundle_note = resolve_or_default(
        explicit_vf,
        DEFAULT_VISIO_FOLDER,
        allow_all_bundles=allow_all,
    )

    if not final_path.is_file():
        raise SystemExit(f"FINAL / DNAC workbook not found: {final_path}")
    if not visio_source.is_dir():
        raise SystemExit(f"Visio source folder not found: {visio_source}")

    # Always version the full Visio tree into CDN/Vn (unless --skip-snapshot)
    snapshot_created = False
    if args.skip_snapshot:
        if (args.cdn or "").strip().lower() in {"", "auto", "next"}:
            raise SystemExit("--skip-snapshot requires an explicit existing --cdn folder")
        cdn_work = _abs(Path(args.cdn))
        if not cdn_work.is_dir():
            raise SystemExit(f"--skip-snapshot CDN folder not found: {cdn_work}")
        print(f"Skip snapshot; using existing CDN folder: {cdn_work}")
    else:
        cdn_work, snapshot_created = resolve_cdn_work(args.cdn, visio_source)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    print(f"Folder:       {HERE}")
    print(f"DNAC FINAL:   {final_path}")
    print(f"Visio Excel:  {visio_xlsx}")
    print(f"Visio source: {visio_source}")
    print(f"Visio bundle: {visio_bundle_note}")
    print(f"CDN version:  {cdn_work}" + (" (new snapshot)" if snapshot_created else ""))
    print(f"Stamp:        {stamp}")

    # 1) Optional Visio link rebuild (AP name <-> interface pairing)
    if not args.skip_link and (explicit_vf is not None or not visio_xlsx.is_file()):
        if not visio_source.exists():
            raise SystemExit(f"Visio folder not found: {visio_source}")
        run_link_better(visio_source, visio_xlsx)
    elif not visio_xlsx.is_file():
        raise SystemExit(
            f"Visio Excel not found: {visio_xlsx}\n"
            "Provide --visio-xlsx or --visio-folder to build it with Link_better."
        )
    else:
        print("Using existing Visio Excel (Visio.py not re-run).")

    reuse_03 = bool(getattr(args, "reuse_03", False)) and out_compare.is_file()
    if reuse_03:
        from visio_fix_03 import load_03_result_rows

        print(
            f"04 using parent compare workbook (pairing is not run again): {out_compare}",
            flush=True,
        )
        all_results = load_03_result_rows(out_compare)
        from visio_fix_03 import attach_02a_edit_fields

        attached = attach_02a_edit_fields(all_results, visio_xlsx)
        print(f"04 loaded {len(all_results)} compare rows", flush=True)
        print(
            f"04 copied Visio shape ids from 02a for {attached} row(s)",
            flush=True,
        )
        soft_n = 0
        for row in all_results:
            bucket = str(row.get("bucket") or row.get("story_bucket") or "")
            if (
                row.get("soft_hint")
                or row.get("soft_port_hint")
                or "soft name" in bucket.casefold()
            ):
                soft_n += 1
        result = {
            "all_results": all_results,
            "unpaired_visio": [],
            "soft_hint_count": soft_n,
        }
        global COMPARE_GATE_XLSX
        COMPARE_GATE_XLSX = out_compare
        compare_written = out_compare
        stats = {}
    else:
        # 2) Compare (Unpaired_3of5 / Path A logic)
        # Must match step 03: confirmed Visio Cisco/Huawei prefers same-vendor catalog
        # (otherwise 04_1 re-pairs name-only and can paint DNAC onto Huawei shapes).
        soft = _load_module(COMPARE_SOFT_PY, "correct_visio_compare_soft")
        base = soft.B
        vendor_aware = not args.legacy_name_pair
        vendor_path = (
            None
            if args.legacy_name_pair
            else _resolve_visio_vendor_path(args.visio_vendor)
        )
        print("Comparing catalog vs Visio (hard >=4/5 + soft Path A)...")
        if vendor_aware and vendor_path:
            print(f"Visio vendor:  {vendor_path} (vendor-aware pairing)")
        elif vendor_aware:
            print(
                "Visio vendor:  02b missing — pairing without vendor boost "
                "(pass --visio-vendor or run 02b)"
            )
        else:
            print("Pairing: LEGACY name-only (--legacy-name-pair)")
        visio_aps = base.load_visio_rows(visio_xlsx)
        if vendor_aware and vendor_path is not None:
            vendor_map = soft.load_visio_vendor_rows(vendor_path)
            soft.attach_visio_vendors(visio_aps, vendor_map)
        final_by_sheet = base.load_final_rows(final_path)
        result = soft.compare_all_with_soft_ports(
            visio_aps,
            final_by_sheet,
            vendor_aware=vendor_aware,
        )
        result["visio_file"] = str(visio_xlsx)
        result["final_file"] = str(final_path)
        result["vendor_aware"] = vendor_aware
        stats, compare_written = soft.write_workbook(out_compare, result)
        COMPARE_GATE_XLSX = Path(compare_written) if compare_written else None
        print(f"Wrote compare Excel: {compare_written}")
    # Alignment worklist (xlsx/json/txt) is produced by step 03 only — not duplicated here.

    # 3) KeepStyle Visio editor module
    if not KEEPSTYLE_PY.is_file():
        raise SystemExit(
            f"KeepStyle editor not found:\n  {KEEPSTYLE_PY}\n"
            "Needed for Visio text edits / Actions workbook / logs."
        )
    K = _load_module(KEEPSTYLE_PY, "correct_visio_keepstyle")
    _patch_keepstyle_combined_ap_labels(K)

    buckets = classify_for_correct(result["all_results"], K)
    good = buckets["good"]
    apply_rows = buckets["apply"]
    skipped = buckets["skipped"]
    eligible_count = len(apply_rows)
    soft_in_apply = sum(
        1
        for r in apply_rows
        if r.get("soft_applied") == "yes"
        or r.get("link_review_tag") == "review_soft_path_a"
        or (
            (r.get("soft_port_hint") or r.get("soft_hint"))
            and not r.get("paired")
        )
    )
    print(
        f"Classify: good={len(good)} apply={eligible_count} "
        f"skipped={len(skipped)} soft_in_apply={soft_in_apply}"
        + (" (--soft ON)" if _APPLY_SOFT else " (--soft OFF, review-only)")
    )

    for ap in result.get("unpaired_visio") or []:
        skipped.append(
            {
                "match": soft.DIFF,
                "final_sheet": "",
                "final_row": "",
                "dnac_ap_name": "",
                "visio_ap_name": ap.get("visio_ap_name", ""),
                "dnac_port": "",
                "visio_port": ap.get("visio_port", ""),
                "port_status": "",
                "recommend_visio_ap_name": "",
                "recommend_visio_port": "",
                "visio_source_file": ap.get("source_file", ""),
                "visio_page": ap.get("page", ""),
                "paired": False,
                "alignment_bucket": "VISIO_ONLY_REVIEW",
                "human_action": (
                    "Visio-only AP — not paired to catalog; review, not auto-deleted."
                ),
                "recommended_action": (
                    "Visio-only AP — not paired to catalog; review, not auto-deleted."
                ),
                "skip_reason": "Visio AP not used by hard pair or soft Path A",
            }
        )

    notes: list[str] = [
        "Compare: hard >=4/5 + soft Path A. Alignment worklist: use step 03 outputs.",
        (
            "Soft Path A: APPLIED with --soft. Step 04 writes the 03 planned Visio text."
            if _APPLY_SOFT
            else "Soft Path A: review-only (pass --soft to also write those edits)."
        ),
        f"CDN version folder: {cdn_work}"
        + (" (full snapshot of drawings/)" if snapshot_created else ""),
        "Visio edit style: KeepStyle (Aspose). For each edited .vsdx, write "
        "Name__OLD_<stamp>.vsdx (pre-edit) beside the modified Name.vsdx.",
        "AP name edits replace only the AP hostname line inside a text box; "
        "switch / IP / interface port lines in the same box are preserved.",
    ]
    events: list[dict] = []
    modified: list[dict] = []
    failed: list[dict] = []

    if args.no_apply:
        notes.append(
            "Visio text apply skipped (--no-apply); CDN version snapshot was still created/kept."
        )
        skipped.extend(
            {**r, "skip_reason": (r.get("skip_reason") or "") + "; --no-apply"}
            for r in apply_rows
        )
        apply_rows = []
    elif not apply_rows:
        notes.append(
            "No Visio rows eligible for automatic edit; "
            "CDN version folder still holds the full drawing set for copy-out."
        )
    else:
        # Edits land in the version snapshot; prefer that tree, then source.
        prod_roots = [cdn_work, visio_source]
        prod_roots = [p for p in prod_roots if p.exists()]
        print(f"Eligible Visio edits: {len(apply_rows)} row(s)")
        print(f"Production CDN roots: {', '.join(str(p) for p in prod_roots) or '(none)'}")
        print(f"Working CDN folder:   {cdn_work}")
        modified, failed, seed_notes, events = K.apply_visio_edits(
            apply_rows,
            cdn_test=cdn_work,
            prod_roots=prod_roots,
            license_path=license_path if license_path and Path(license_path).is_file() else None,
            stamp=stamp,
            # One pre-edit __OLD_ copy beside each modified .vsdx for before/after check.
            inline_backup=True,
        )
        notes.extend(seed_notes)
        skipped.extend(failed)

    meta = {
        "stamp": stamp,
        "cdn_test": str(cdn_work),
        "cdn_source": str(visio_source),
        "visio_bundle_note": visio_bundle_note,
        "cdn_snapshot_created": snapshot_created,
        "compare_xlsx": str(compare_written),
        "visio_xlsx": str(visio_xlsx),
        "final_xlsx": str(final_path),
        "notes": notes,
        "counts": {
            "good": len(good),
            "modified": len(modified),
            "not_modified": len(skipped),
            "eligible": eligible_count,
            "soft_hints": result.get("soft_hint_count", 0),
            "hard_paired_visio": int(len(result.get("used_visio") or [])),
        },
    }
    actions_written = K.write_actions_workbook(out_actions, good, modified, skipped, meta)
    meta["actions_xlsx"] = str(actions_written)
    json_path, txt_path = K.write_action_logs(log_stem, events, meta)
    meta["log_json"] = str(json_path)

    # Extra one-line summary into TXT already written; print console summary
    print(f"Wrote actions Excel: {actions_written}")
    print(f"Wrote log JSON:      {json_path}")
    print(f"Wrote log TXT:       {txt_path}")
    print(f"Good (no change): {len(good)}")
    print(f"Modified in Visio: {len(modified)}")
    print(f"Not modified: {len(skipped)}")
    print(f"Soft Path A hints: {result.get('soft_hint_count', 0)}")
    if stats:
        for sheet in soft.COMPARE_SHEETS:
            item = stats[sheet]
            print(
                f"  {sheet}: paired={item['paired']}/{item['dnac_names']} "
                f"soft={item.get('soft_hints', item.get('soft_3of5', 0))} "
                f"ap_rec={item.get('soft_ap_rec', 0)}"
            )

    summary = {
        "compare_xlsx": str(compare_written),
        "actions_xlsx": str(actions_written),
        "log_json": str(json_path),
        "log_txt": str(txt_path),
        "cdn_source": str(visio_source),
        "cdn_version": str(cdn_work),
        "cdn_snapshot_created": snapshot_created,
        "counts": meta["counts"],
    }
    print(f"CDN version folder (copy this out): {cdn_work}")
    print("DONE:", json.dumps(summary, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
