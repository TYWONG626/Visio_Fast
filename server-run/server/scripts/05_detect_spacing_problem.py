# -*- coding: utf-8 -*-
"""05 — Post-Visio human follow-up report (spacing + action buckets).

Reads the **latest** ``work/CDN/Vn`` folder automatically (unless you force
``--version V2``), re-extracts Visio text, then writes a clear Excel under
``Results/``.

Sheets
------
  Summary                 — short counts anyone can read
  All APs                 — exclusive partition: Good + Modified + Human follow-up
  Port spacing problems   — TE2/0/ 48 style quirks (flag only)
  Incomplete labels       — port on label but truly no switch hostname
                            (stacking -1/-2, minor spelling, wrong DR/ST
                            still count as has-switch — not incomplete)
  Good (from 04_1)        — already OK after apply (if Actions Excel exists)
  Modified (from 04_1)    — auto-edited AP/port (if Actions Excel exists)
  Human follow-up         — add / LLDP / unreachable / Visio-only / review
                            (preferably from 03_Alignment_Worklist; SWITCH_DIFF
                            omitted — already on Good/Modified)

Does not edit Visio drawings.

Usage
-----
  python 05_detect_spacing_problem.py
  python 05_detect_spacing_problem.py --version V2
  python 05_detect_spacing_problem.py --list-versions
  python 05_detect_spacing_problem.py --results-dir ..\\Results
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
LIB = ROOT / "lib"
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))
if str(LIB) not in sys.path:
    sys.path.insert(0, str(LIB))
CDN_ROOT = ROOT / "work" / "CDN"
DEFAULT_RESULTS = ROOT / "Results"
VERSION_RE = re.compile(r"^V(\d+)$", re.I)

BOLD = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_OK = PatternFill("solid", fgColor="C6EFCE")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")

TAG_INCOMPLETE = "PORT_LABEL_INCOMPLETE"
TAG_SPACING = "PORT_COSMETIC_SPACING"

SPACING_COLS = [
    "port_cosmetic_tag",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_port",
    "port_token",
    "port_spacing_suggested",
    "interface_text",
    "dnac_port",
    "visio_page",
    "visio_source_file",
    "human_action",
]

INCOMPLETE_COLS = [
    "label_followup_tag",
    "visio_ap_name",
    "dnac_ap_name",
    "port_token",
    "interface_text",
    "dnac_switch",
    "port_spacing_quirk",
    "port_spacing_suggested",
    "visio_page",
    "visio_source_file",
    "human_action",
]

FOLLOWUP_COLS = [
    "alignment_bucket",
    "human_action",
    "dnac_ap_name",
    "visio_ap_name",
    "visio_ap_name_current",
    "also_modified_by_04_1",
    "dnac_switch",
    "dnac_port",
    "visio_port",
    "controller_status",
    "uplink_source",
    "visio_page",
    "visio_source_file",
]

ACTION_READ_COLS = [
    "action_bucket",
    "alignment_bucket",
    "dnac_ap_name",
    "visio_ap_name",
    "visio_ap_name_current",
    "also_modified_by_04_1",
    "dnac_port",
    "visio_port",
    "port_status",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "skip_reason",
    "human_action",
    "visio_page",
    "visio_source_file",
]

# Partition identity for All APs = Good ∪ Modified ∪ Human follow-up
HF_BUCKETS = {
    "ADD_TO_VISIO",
    "DO_NOT_ADD_UNREACHABLE",
    "ENABLE_LLDP",
    "VISIO_ONLY_REVIEW",
    "REVIEW",
    "MANUAL_PORT_ON_VISIO",
    "SOURCE_CONFLICT_REVIEW",
    "SAME_IP_CROSS_NAME_REVIEW",
    "REACH_SPLIT_REVIEW",
    "IDENTITY_SPLIT_REVIEW",
    "SAME_SOURCE_DUP_REVIEW",
    "MAC_CONFLICT_REVIEW",
}

# Still need a person even if 04_1 already rewrote the AP/port text.
HF_OVERRIDES_MODIFIED = {
    "ENABLE_LLDP",
    "REVIEW",
    "MANUAL_PORT_ON_VISIO",
    "SOURCE_CONFLICT_REVIEW",
}


def _load(name: str, path: Path):
    if str(LIB) not in sys.path:
        sys.path.insert(0, str(LIB))
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _clean(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def cdn_root_for_results(results_dir: Path) -> Path:
    """CDN folder that belongs to this run.

    A server job keeps the snapshot next to its Results directory
    (``<job>/work/CDN``). A local run uses the tool's ``work/CDN``.
    """
    beside = Path(results_dir).resolve().parent / "work" / "CDN"
    if _version_dirs(beside):
        return beside
    return CDN_ROOT


def _version_dirs(root: Path) -> list[Path]:
    if not root.is_dir():
        return []
    folders = [p for p in root.iterdir() if p.is_dir() and VERSION_RE.match(p.name)]
    folders.sort(key=lambda p: int(VERSION_RE.match(p.name).group(1)))
    return folders


def list_cdn_versions(root: Path | None = None) -> list[str]:
    root = root or CDN_ROOT
    return [f"V{int(VERSION_RE.match(p.name).group(1))}" for p in _version_dirs(root)]


def latest_cdn_version(root: Path | None = None) -> str:
    root = root or CDN_ROOT
    versions = list_cdn_versions(root)
    if not versions:
        raise SystemExit(
            f"No work/CDN/Vn folders found under:\n  {root}\n"
            "Run step 04 first so a version snapshot exists."
        )
    return versions[-1]


def resolve_cdn_folder(version: str, root: Path | None = None) -> Path:
    root = root or CDN_ROOT
    raw = _clean(version)
    if raw.isdigit():
        raw = f"V{raw}"
    m = VERSION_RE.match(raw)
    if not m:
        raise SystemExit(f"Invalid --version {version!r}. Use V0, V1, V2, …")
    folder = root / f"V{int(m.group(1))}"
    if not folder.is_dir():
        available = ", ".join(list_cdn_versions(root)) or "(none)"
        raise SystemExit(
            f"CDN version folder not found: {folder}\nAvailable: {available}"
        )
    return folder


def refresh_visio_inventory(drawings_folder: Path, out_xlsx: Path) -> Path:
    if not drawings_folder.is_dir():
        raise SystemExit(f"Drawings folder not found: {drawings_folder}")
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    extract = _load("visio_extract_core", LIB / "visio_extract_core.py")
    print(f"  Re-extract Visio from: {drawings_folder}")
    print(f"  Inventory Excel:       {out_xlsx}")
    rc = int(
        extract.main(["--folder", str(drawings_folder), "--xlsx", str(out_xlsx)])
        or 0
    )
    if rc != 0 or not out_xlsx.is_file():
        raise SystemExit(f"Visio extract failed for {drawings_folder}")
    return out_xlsx


def _switch_aliases(dnac_switch: str) -> list[str]:
    s = _clean(dnac_switch)
    if not s:
        return []
    out: list[str] = []
    seen: set[str] = set()

    def add(x: str) -> None:
        x = _clean(x)
        if not x or len(x) < 3:
            return
        key = x.casefold()
        if key in seen:
            return
        seen.add(key)
        out.append(x)

    add(s)
    if "." in s:
        add(s.split(".", 1)[0])
    if "/" in s:
        add(s.rsplit("/", 1)[-1])
    return out


# Any switch-like hostname on the interface label (not catalog-exact).
# Incomplete = port only; stacking -1/-2, ST vs ST1, DR01 vs DR02, spaces
# around dashes still count as has-a-switch.
_ANY_SWITCH_HINT_RE = re.compile(
    r"(?i)(?:"
    # ST1-C9200 / ST-S5755 / ST1- S5755 / SWS1-C9300 (space-tolerant)
    r"(?:^|[_/\s-])(?:ST|SWS?)\d*\s*[-_]?\s*(?:C|S)\d{3,5}"
    r"|(?:ST|SWS?)\d*\s*[-_]\s*(?:C|S)\d{3,5}"
    # Cisco / IE chassis tokens
    r"|C(?:2960|3650|3750|3850|9200|9300|9400|9500)\w*"
    r"|IE\d{4}"
    # Site DR/CR hostnames: CSW-DR02, ST-GEORGE-DR01, …-CR02
    r"|(?:^|[_/\s-])[A-Za-z][A-Za-z0-9]*(?:[-_][A-Za-z0-9]+)*"
    r"[-_](?:DR|CR)\d{1,2}\b"
    r"|(?:^|[_/\s-])(?:DR|CR)\d{1,2}\b"
    # Generic SW / ASW / CSW host segments
    r"|(?:^|[_/\s-])(?:CSW|ASW|APSW|SWC|SWA|SW)\d*(?:[-_][A-Za-z0-9]+)+"
    r")"
)

_STACK_TAIL_RE = re.compile(
    r"(?i)(?:-H\d+UM-\d+|-H\d+UM|[-_/]\d{1,2})$"
)


def _switch_core_key(name: str) -> str:
    """Letter/digit skeleton; drop domain + stacking member tails (-1/-2, -H48UM-1)."""
    s = _clean(name)
    if not s:
        return ""
    s = s.split(".", 1)[0]
    s = re.sub(r"\s+", "", s)
    # Peel stacking / member suffixes a few times (…-H48UM-1, …-2)
    for _ in range(3):
        nxt = _STACK_TAIL_RE.sub("", s)
        if nxt == s:
            break
        s = nxt
    return re.sub(r"[^A-Za-z0-9]+", "", s).upper()


def _label_blob(row: dict) -> str:
    parts = [_clean(row.get("interface_text")), _clean(row.get("visio_port"))]
    out: list[str] = []
    seen: set[str] = set()
    for p in parts:
        if not p or p in seen:
            continue
        seen.add(p)
        out.append(p)
    return "\n".join(out)


def _label_head_before_port(raw: str, ml) -> str:
    """Text before the port token / bracket notes (switch hostname lives here)."""
    text = (raw or "").replace("\r\n", "\n").replace("\r", "\n")
    token = ""
    try:
        token = ml.extract_visio_port_token(text) or ""
    except Exception:
        token = ""
    head = text
    if token:
        # Space-tolerant strip of the port token (MU1/0/1 vs MU 1/0/1)
        parts = re.split(r"(\d+(?:\s*/\s*\d+){0,3})", token, maxsplit=1)
        if len(parts) >= 2 and parts[0]:
            kind, nums = parts[0], parts[1]
            nums_pat = re.escape(nums).replace("/", r"\s*/\s*")
            pat = re.compile(rf"(?i){re.escape(kind)}\s*{nums_pat}")
        else:
            pat = re.compile(re.escape(token), re.I)
        head = pat.sub(" ", text, count=1)
    head = re.split(r"[\(\[]", head, maxsplit=1)[0]
    return head.strip(" \t\r\n/_-")


def _catalog_switch_fuzzy_in_label(blob: str, dnac_switch: str) -> bool:
    """True when label switch ≈ catalog (ignore stacking -1/-2 and minor noise)."""
    if not dnac_switch or not blob:
        return False
    from difflib import SequenceMatcher

    blob_key = _switch_core_key(blob)
    if len(blob_key) < 6:
        return False
    for alias in _switch_aliases(dnac_switch):
        akey = _switch_core_key(alias)
        if len(akey) < 6:
            continue
        if akey in blob_key or blob_key in akey:
            return True
        if len(akey) >= 8 and akey[-8:] in blob_key:
            return True
        if SequenceMatcher(None, akey, blob_key).ratio() >= 0.88:
            return True
        for n in (10, 12, 14, 16):
            if len(akey) >= n and len(blob_key) >= n:
                if SequenceMatcher(None, akey[-n:], blob_key[-n:]).ratio() >= 0.9:
                    return True
    return False


def _head_looks_like_hostname(head: str) -> bool:
    """True when leftover text before the port is a real hostname/path, not empty."""
    h = _clean(head)
    if len(h) < 4:
        return False
    if _ANY_SWITCH_HINT_RE.search(h):
        return True
    # Path-style: SITE_FLOOR_… or SITE/FLOOR/… with letters + digits
    if (
        re.search(r"[A-Za-z]{2,}", h)
        and re.search(r"\d", h)
        and re.search(r"[_/\-]", h)
        and len(re.sub(r"[^A-Za-z0-9]+", "", h)) >= 8
    ):
        return True
    return False


def _label_has_switch(text: str, ml, dnac_switch: str = "") -> bool:
    """True when the interface label already shows *some* switch hostname.

    Incomplete means port-only (no switch text). Still counts as has-switch when:
      - name differs by stacking member (-1 / -2 / -H48UM-1)
      - very minor spelling (ST vs ST1, spaces around '-')
      - different stack/DR host (DR01 vs DR02) — wrong switch is not missing
    """
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return False

    # Collapse Visio "ST1- S5755" spacing for pattern / line checks
    collapsed = re.sub(r"\s*-\s*", "-", raw)
    collapsed = re.sub(r"[ \t]+", "", collapsed)

    blob_cf = raw.casefold()
    for alias in _switch_aliases(dnac_switch):
        if alias.casefold() in blob_cf:
            return True
        if re.sub(r"\s+", "", alias).casefold() in collapsed.casefold():
            return True

    if _catalog_switch_fuzzy_in_label(raw, dnac_switch) or _catalog_switch_fuzzy_in_label(
        collapsed, dnac_switch
    ):
        return True

    for src in (raw, collapsed):
        for ln in src.split("\n"):
            if ml._is_switch_line(ln):
                return True
        if _ANY_SWITCH_HINT_RE.search(src) and not ml._has_ap_token(src):
            return True

    head = _label_head_before_port(raw, ml)
    head_c = re.sub(r"\s*-\s*", "-", head)
    head_c = re.sub(r"[ \t]+", "", head_c)
    for piece in re.split(r"[\s/]+", head) + re.split(r"[/]+", head_c):
        if not piece:
            continue
        if ml._is_switch_line(piece) or ml._is_switch_line(piece + "-X"):
            return True
    if _head_looks_like_hostname(head) or _head_looks_like_hostname(head_c):
        return True
    return False


def _port_token(row: dict, ml, blob: str) -> str:
    try:
        token = ml.extract_visio_port_token(blob) or ""
    except Exception:
        token = ""
    if token:
        return token
    head = re.split(r"[\(\[]", _clean(row.get("visio_port")), maxsplit=1)[0].strip()
    kind, nums = ml.parse_port(head)
    if kind and nums:
        return head
    return ""


def _extract_spaced_port_token(ml, text: str) -> str:
    """Return a port token that still has cosmetic spaces (GE1/0/ 1, TE 1/0/38).

    Unlike ``extract_visio_port_token`` (last match wins), this prefers any match
    that itself is spaced — so a cleaned ``visio_port`` line cannot hide spaces
    that only exist in raw ``interface_text``.
    """
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return ""
    matches = []
    try:
        matches = list(ml._PORT_TOKEN_RE.finditer(raw))
    except Exception:
        matches = []
    for m in matches:
        cand = (m.group(1) or "").strip()
        if not cand:
            continue
        try:
            if ml.visio_port_has_cosmetic_spacing(cand):
                return cand
        except Exception:
            continue
    # Whole-string / short-cell fallback (no multi-match masking)
    try:
        if ml.visio_port_has_cosmetic_spacing(raw):
            tok = ml.extract_visio_port_token(raw) or ""
            if tok and ml.visio_port_has_cosmetic_spacing(tok):
                return tok
            head = re.split(r"[\(\[]", raw.strip(), maxsplit=1)[0].strip()
            if head and ml.visio_port_has_cosmetic_spacing(head):
                return tok or head
    except Exception:
        pass
    return ""


def _spacing_probe_texts(row: dict) -> list[str]:
    """Order matters: raw interface_text first, then visio_port, then combined."""
    iface = _clean(row.get("interface_text"))
    vport = _clean(row.get("visio_port"))
    out: list[str] = []
    for p in (iface, vport):
        if p and p not in out:
            out.append(p)
    blob = _label_blob(row)
    if blob and blob not in out:
        out.append(blob)
    return out


def classify_spacing(row: dict, ml) -> dict | None:
    """Paired row whose Visio port token has TE2/0/ 48 / GE 1/0/1-style spacing.

    Reads raw ``interface_text`` before the cleaned ``visio_port`` field so extract
    stripping cannot hide chop spaces that are still on the Visio shape.
    """
    paired = bool(row.get("paired") or row.get("soft_hint") or row.get("soft_port_hint"))
    if not paired:
        return None
    token = ""
    for probe in _spacing_probe_texts(row):
        token = _extract_spaced_port_token(ml, probe)
        if token:
            break
    if not token:
        return None
    try:
        suggested = ml.to_visio_port_style(token) or re.sub(r"[ \t]+", "", token)
    except Exception:
        suggested = re.sub(r"[ \t]+", "", token)
    return {
        "port_cosmetic_tag": TAG_SPACING,
        "visio_ap_name": _clean(
            row.get("visio_ap_name") or row.get("nearest_visio_ap_name")
        ),
        "dnac_ap_name": _clean(row.get("dnac_ap_name")),
        "visio_port": _clean(row.get("visio_port")),
        "port_token": token,
        "port_spacing_suggested": suggested,
        "interface_text": _clean(row.get("interface_text")),
        "dnac_port": _clean(row.get("dnac_port")),
        "visio_page": _clean(row.get("visio_page") or row.get("page")),
        "visio_source_file": _clean(
            row.get("visio_source_file") or row.get("source_file")
        ),
        "human_action": (
            f"Fix port spacing on Visio: {token!r} → {suggested!r}. "
            "Human edit only — not auto-edited by 04_1."
        ),
    }


def classify_incomplete(row: dict, ml) -> dict | None:
    paired = bool(row.get("paired") or row.get("soft_hint") or row.get("soft_port_hint"))
    if not paired:
        return None
    dnac_switch = _clean(row.get("dnac_switch") or row.get("trusted_switch"))
    if not dnac_switch:
        return None
    blob = _label_blob(row)
    if not blob:
        return None
    token = _port_token(row, ml, blob)
    if not token:
        return None
    if _label_has_switch(blob, ml, dnac_switch):
        return None
    spacing = False
    suggested = ""
    spaced = ""
    for probe in _spacing_probe_texts(row):
        spaced = _extract_spaced_port_token(ml, probe)
        if spaced:
            break
    if spaced:
        spacing = True
        token = spaced
        try:
            suggested = ml.to_visio_port_style(spaced) or re.sub(r"[ \t]+", "", spaced)
        except Exception:
            suggested = re.sub(r"[ \t]+", "", spaced)
    human = (
        f"Interface label has port {token!r} but no switch. "
        f"Add catalog switch '{dnac_switch}' on the Visio text box"
    )
    if spacing and suggested:
        human += f", and fix spacing ({token!r} → {suggested!r})"
    human += ". Human edit only."
    return {
        "label_followup_tag": TAG_INCOMPLETE,
        "visio_ap_name": _clean(
            row.get("visio_ap_name") or row.get("nearest_visio_ap_name")
        ),
        "dnac_ap_name": _clean(row.get("dnac_ap_name")),
        "port_token": token,
        "interface_text": _clean(row.get("interface_text")),
        "dnac_switch": dnac_switch,
        "port_spacing_quirk": spacing,
        "port_spacing_suggested": suggested,
        "visio_page": _clean(row.get("visio_page") or row.get("page")),
        "visio_source_file": _clean(
            row.get("visio_source_file") or row.get("source_file")
        ),
        "human_action": human,
    }


def _sheet_to_dicts(ws) -> list[dict]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    # Find header row (first row with 'dnac_ap_name' or 'action_bucket')
    header_i = 0
    headers = None
    for i, row in enumerate(rows[:10]):
        vals = [str(c).strip() if c is not None else "" for c in row]
        if "dnac_ap_name" in vals or "action_bucket" in vals or "alignment_bucket" in vals:
            headers = vals
            header_i = i
            break
    if not headers:
        return []
    out = []
    for row in rows[header_i + 1 :]:
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue
        item = {}
        for h, v in zip(headers, row):
            if not h:
                continue
            item[h] = v
        out.append(item)
    return out


def load_04_buckets(
    actions_xlsx: Path,
) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    """Return (all_aps, good, modified, not_modified) from step 04 Actions Excel."""
    if not actions_xlsx.is_file():
        return [], [], [], []
    wb = load_workbook(actions_xlsx, read_only=True, data_only=True)
    good = _sheet_to_dicts(wb["Good no change"]) if "Good no change" in wb.sheetnames else []
    modified = (
        _sheet_to_dicts(wb["Modified in Visio"])
        if "Modified in Visio" in wb.sheetnames
        else []
    )
    skipped = (
        _sheet_to_dicts(wb["Not modified"]) if "Not modified" in wb.sheetnames else []
    )
    if "All APs" in wb.sheetnames:
        all_aps = _sheet_to_dicts(wb["All APs"])
    else:
        all_aps = list(good) + list(modified) + list(skipped)
    wb.close()
    return all_aps, good, modified, skipped


load_04_1_buckets = load_04_buckets  # legacy name


def human_followup_rows(result: dict) -> list[dict]:
    """Buckets that need a person (not auto-edited by 04_1).

    SWITCH_DIFF_REVIEW is omitted: those rows already sit on Good/Modified
    (name+port OK or already fixed; switch text is ignored by 04_1).
    """
    rows = []
    buckets = result.get("alignment_buckets") or {}
    if buckets:
        for name, items in buckets.items():
            if name not in HF_BUCKETS:
                continue
            for r in items:
                rows.append(_followup_row(r, name))
        return rows
    # Fallback: scan all_results
    for r in result.get("all_results") or []:
        bucket = _clean(r.get("alignment_bucket"))
        if bucket in HF_BUCKETS:
            rows.append(_followup_row(r, bucket))
    for r in result.get("unpaired_dnac") or []:
        bucket = _clean(r.get("alignment_bucket"))
        if bucket in HF_BUCKETS:
            rows.append(_followup_row(r, bucket))
    for r in result.get("unpaired_visio") or []:
        bucket = _clean(r.get("alignment_bucket")) or "VISIO_ONLY_REVIEW"
        if bucket in HF_BUCKETS:
            rows.append(_followup_row(r, bucket))
    return rows


def _followup_row(r: dict, bucket: str) -> dict:
    return {
        "alignment_bucket": bucket,
        "human_action": _clean(r.get("human_action") or r.get("recommended_action")),
        "dnac_ap_name": _clean(r.get("dnac_ap_name")),
        "visio_ap_name": _clean(
            r.get("visio_ap_name") or r.get("nearest_visio_ap_name")
        ),
        "dnac_switch": _clean(r.get("dnac_switch")),
        "dnac_port": _clean(r.get("dnac_port")),
        "visio_port": _clean(r.get("visio_port")),
        "controller_status": _clean(
            r.get("controller_status") or r.get("ap_status") or r.get("reachability")
        ),
        "uplink_source": _clean(r.get("uplink_source")),
        "visio_page": _clean(r.get("visio_page") or r.get("page")),
        "visio_source_file": _clean(
            r.get("visio_source_file") or r.get("source_file")
        ),
    }


def _ap_identity_key(row: dict) -> tuple | None:
    """Stable key: name + vendor so Cisco/Huawei same hostname stay two rows."""
    dnac = _clean(row.get("dnac_ap_name"))
    vis = _clean(row.get("visio_ap_name") or row.get("nearest_visio_ap_name"))
    vendor = _clean(row.get("ap_vendor")).casefold()
    if dnac:
        return ("dnac", dnac.casefold(), vendor)
    if vis:
        return ("visio", vis.casefold(), vendor)
    return None


def load_followups_from_03_alignment(alignment_xlsx: Path) -> list[dict] | None:
    """Load human follow-up rows from 03_Catalog_vs_Visio_Compare.xlsx (All APs).

    Returns None if the workbook is missing / unreadable so caller can fall back
    to a fresh compare.
    """
    if not alignment_xlsx.is_file():
        return None
    try:
        wb = load_workbook(alignment_xlsx, read_only=True, data_only=True)
    except Exception:
        return None
    sheet = None
    for name in ("All APs", "All alignment", "All Alignment", wb.sheetnames[0] if wb.sheetnames else ""):
        if name in wb.sheetnames:
            sheet = wb[name]
            break
    if sheet is None:
        wb.close()
        return None
    rows = _sheet_to_dicts(sheet)
    wb.close()
    if not rows:
        return None
    out: list[dict] = []
    for r in rows:
        if not _clean(r.get("alignment_bucket")) and _clean(r.get("bucket")):
            r["alignment_bucket"] = r.get("bucket")
        bucket = _clean(r.get("alignment_bucket"))
        if bucket not in HF_BUCKETS:
            continue
        out.append(_followup_row(r, bucket))
    return out


def load_pre_edit_names_from_04_log(results_dir: Path) -> dict[str, dict]:
    """dnac/new/old hostname → {old, new, dnac} from step 04 update log (ap_name edits)."""
    import json

    from apply_visio_04_core import resolve_visio_update_log_json

    path = resolve_visio_update_log_json(Path(results_dir))
    if not path or not path.is_file():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    events = payload.get("events") if isinstance(payload, dict) else payload
    if not isinstance(events, list):
        return {}
    out: dict[str, dict] = {}

    def _flat(text: str) -> str:
        return " ".join(str(text or "").replace("\r", "\n").split())

    for ev in events:
        if (ev.get("action") or "") != "modify":
            continue
        dnac = _clean(ev.get("dnac_ap_name"))
        vis_at_classify = _clean(ev.get("visio_ap_name"))
        for ch in ev.get("changes") or []:
            if ch.get("field") != "ap_name":
                continue
            raw_old = str(ch.get("old") or vis_at_classify or "")
            parts = re.split(r"[\r\n]+", raw_old)
            before = ""
            for part in parts:
                if re.search(r"(?i)AP\d", part or ""):
                    before = _flat(part)
                    break
            if not before:
                before = _flat(parts[0] if parts else vis_at_classify)
            after = _flat(
                ch.get("requested_ap") or ch.get("new") or dnac or ""
            )
            if not before and not after:
                continue
            info = {
                "old": before or vis_at_classify,
                "new": after or dnac,
                "dnac": dnac,
            }
            for key in (dnac, after, before, vis_at_classify):
                k = _clean(key)
                if k:
                    out[k.casefold()] = info
            break
    return out


load_pre_edit_names_from_04_1_log = load_pre_edit_names_from_04_log  # legacy


def mark_also_modified(
    followups: list[dict],
    modified: list[dict],
    results_dir: Path | None = None,
) -> list[dict]:
    """Flag HF rows also auto-edited by 04_1; put pre-edit Visio name in visio_ap_name.

    ``visio_ap_name``         = hostname on the drawing *before* 04_1 rewrite
    ``visio_ap_name_current`` = post-edit / current inventory name
    ``also_modified_by_04_1`` = yes/no
    """
    mod_by_dnac: dict[str, dict] = {}
    for r in modified:
        dnac = _clean(r.get("dnac_ap_name"))
        if dnac:
            mod_by_dnac[dnac.casefold()] = r

    log_map = load_pre_edit_names_from_04_log(results_dir) if results_dir else {}

    out: list[dict] = []
    for r in followups:
        row = dict(r)
        current = _clean(
            row.get("visio_ap_name") or row.get("nearest_visio_ap_name")
        )
        dnac = _clean(row.get("dnac_ap_name"))
        act = mod_by_dnac.get(dnac.casefold()) if dnac else None
        log_info = None
        for key in (dnac, current):
            if key and key.casefold() in log_map:
                log_info = log_map[key.casefold()]
                break

        before = ""
        if act:
            before = _clean(act.get("visio_ap_name"))
        if log_info and log_info.get("old"):
            # Prefer log old when Actions missing or when current already equals DNAC
            if not before or (
                current
                and dnac
                and current.casefold() == dnac.casefold()
                and before.casefold() == dnac.casefold()
            ):
                before = _clean(log_info.get("old"))

        if act or log_info:
            row["also_modified_by_04"] = "yes"
            row["also_modified_by_04_1"] = "yes"  # legacy column
            row["visio_ap_name_current"] = current or dnac or _clean(
                (log_info or {}).get("new")
            )
            row["visio_ap_name"] = before or current
            note = _clean(row.get("human_action"))
            extra = (
                f"Step 04 already updated Visio name/port "
                f"(was {before or '?'}; now {row.get('visio_ap_name_current') or dnac}). "
                "Human follow-up still required."
            )
            if extra not in note:
                row["human_action"] = f"{note} {extra}".strip() if note else extra
        else:
            row["also_modified_by_04"] = "no"
            row["also_modified_by_04_1"] = "no"
            row["visio_ap_name_current"] = current
            row["visio_ap_name"] = current
        out.append(row)
    return out


def build_partitioned_all_aps(
    good: list[dict],
    modified: list[dict],
    followups: list[dict],
) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    """Exclusive partition: All APs = Good + Modified + Human follow-up.

    - Modified wins over Good for the same identity key.
    - Human follow-up normally excludes Good/Modified (already handled).
    - Exception: ENABLE_LLDP / REVIEW / MANUAL_PORT still stay on Human follow-up
      (and on All APs as human_followup) even if 04_1 already modified the name —
      auto-edit ≠ follow-up closed when LLDP/neighbor is still missing.
    - Modified *sheet* still lists every 04_1 edit; All APs moves override keys
      into the human_followup bucket so they are not \"modified-only\".
    """
    mod_by: dict[tuple[str, str], dict] = {}
    for r in modified:
        k = _ap_identity_key(r)
        if k:
            out = dict(r)
            out["action_bucket"] = "modified_in_visio"
            mod_by[k] = out

    good_by: dict[tuple[str, str], dict] = {}
    for r in good:
        k = _ap_identity_key(r)
        if not k or k in mod_by:
            continue
        out = dict(r)
        out["action_bucket"] = "good_no_change"
        good_by[k] = out

    hf_out: list[dict] = []
    seen_hf: set[tuple[str, str]] = set()
    override_keys: set[tuple[str, str]] = set()

    for r in followups:
        k = _ap_identity_key(r)
        bucket = _clean(r.get("alignment_bucket"))
        also_mod = _clean(r.get("also_modified_by_04") or r.get("also_modified_by_04_1")).lower() in {
            "yes",
            "true",
            "1",
        }
        overrides = bucket in HF_OVERRIDES_MODIFIED

        if k and k in good_by and not overrides:
            continue
        if k and k in mod_by and not overrides:
            continue
        if k and k in seen_hf:
            continue
        if k:
            seen_hf.add(k)
            if overrides and (k in mod_by or also_mod):
                override_keys.add(k)

        out = dict(r)
        out["action_bucket"] = "human_followup"
        out["alignment_bucket"] = bucket
        out["dnac_ap_name"] = _clean(r.get("dnac_ap_name"))
        out["visio_ap_name"] = _clean(r.get("visio_ap_name"))
        out["visio_ap_name_current"] = _clean(r.get("visio_ap_name_current"))
        mod_yes = "yes" if (also_mod or (k in mod_by)) else "no"
        out["also_modified_by_04"] = mod_yes
        out["also_modified_by_04_1"] = mod_yes
        out["dnac_port"] = _clean(r.get("dnac_port"))
        out["visio_port"] = _clean(r.get("visio_port"))
        out["human_action"] = _clean(r.get("human_action"))
        out["visio_page"] = _clean(r.get("visio_page"))
        out["visio_source_file"] = _clean(r.get("visio_source_file"))
        if out["also_modified_by_04"] == "yes":
            note = _clean(out.get("skip_reason"))
            tag = "also modified by step 04 — still needs human (e.g. LLDP)"
            out["skip_reason"] = f"{note}; {tag}" if note else tag
        hf_out.append(out)

    # All APs: drop override keys from the modified bucket (keep full list on Modified sheet)
    mod_out = [r for k, r in mod_by.items() if k not in override_keys]
    good_out = list(good_by.values())
    # Modified sheet content (unchanged full set)
    modified_sheet = list(mod_by.values())
    all_aps = good_out + mod_out + hf_out
    return all_aps, good_out, modified_sheet, hf_out


# Match 05_1_report_Test column width scale (Port spacing / Incomplete sheets).
_COL_WIDTH_SCALE = 0.75


def _scale_col_width(width: float) -> int:
    return max(8, round(float(width) * _COL_WIDTH_SCALE))


def _write_sheet(wb: Workbook, title: str, rows: list[dict], cols: list[str]) -> None:
    ws = wb.create_sheet(title[:31])
    for i, col in enumerate(cols, 1):
        cell = ws.cell(1, i, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for ri, row in enumerate(rows, 2):
        for ci, col in enumerate(cols, 1):
            val = row.get(col, "")
            if isinstance(val, bool):
                val = "yes" if val else "no"
            ws.cell(ri, ci, val)
    for i, col in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = _scale_col_width(
            max(12, min(48, len(col) + 2))
        )
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(rows) + 1}"


def write_report(
    out_xlsx: Path,
    *,
    meta: dict,
    spacing: list[dict],
    incomplete: list[dict],
    all_aps: list[dict],
    good: list[dict],
    modified: list[dict],
    followups: list[dict],
) -> Path:
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "05 — After Visio update: what still needs a person"
    ws["A1"].font = BOLD
    ws["A2"] = (
        f"CDN {meta.get('cdn_version')} · {meta.get('stamp')} · "
        f"inventory={meta.get('visio_xlsx', '')} · "
        f"HF source={meta.get('hf_source', 'compare')}"
    )
    ws["A2"].fill = FILL_NOTE
    ws.merge_cells("A2:C2")

    ws["A4"] = "Read this first"
    ws["A4"].font = BOLD
    # Counts from All APs partition (Modified *sheet* may be longer when
    # ENABLE_LLDP rows were also auto-edited — those sit under Human follow-up here).
    n_good = sum(
        1 for r in all_aps if _clean(r.get("action_bucket")) == "good_no_change"
    )
    n_mod = sum(
        1 for r in all_aps if _clean(r.get("action_bucket")) == "modified_in_visio"
    )
    n_hf = sum(
        1 for r in all_aps if _clean(r.get("action_bucket")) == "human_followup"
    )
    sum_ok = n_good + n_mod + n_hf
    lines = [
        (
            "All APs (= Good + Modified + Human follow-up)",
            len(all_aps),
            FILL_NOTE,
        ),
        ("  check: Good+Modified+HF (must equal All APs)", sum_ok, FILL_NOTE),
        ("Port spacing problems (fix on Visio)", len(spacing), FILL_WARN),
        ("Incomplete labels (port only — truly no switch)", len(incomplete), FILL_WARN),
        ("Good after 04_1 (already correct)", n_good, FILL_OK),
        (
            "Modified only on All APs (no open human follow-up)",
            n_mod,
            FILL_OK,
        ),
        (
            f"Modified sheet rows (04_1 edits; may include also-on-HF) [{len(modified)}]",
            len(modified),
            FILL_OK,
        ),
        ("Human follow-up (needs human; may also_modified_by_04_1)", n_hf, FILL_BAD),
    ]
    ws["A5"] = "Item"
    ws["B5"] = "Count"
    ws["A5"].font = BOLD
    ws["B5"].font = BOLD
    for i, (label, n, fill) in enumerate(lines, 6):
        ws.cell(i, 1, label)
        cell = ws.cell(i, 2, n)
        if n:
            cell.fill = fill

    # Follow-up breakdown (start after the count table)
    row_i = 6 + len(lines) + 1
    ws.cell(row_i, 1, "Human follow-up breakdown").font = BOLD
    row_i += 1
    note = ws.cell(
        row_i,
        1,
        "All APs = Good + Modified + Human follow-up (exclusive). "
        "ENABLE_LLDP/REVIEW stay on Human follow-up even if 04_1 already "
        "modified the name (also_modified_by_04_1=yes; visio_ap_name=pre-edit). "
        "SWITCH_DIFF stays on Good/Modified. VISIO_ONLY matches 03 when HF source=03.",
    )
    note.fill = FILL_NOTE
    ws.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=3)
    row_i += 1
    by = Counter(_clean(r.get("alignment_bucket")) or "?" for r in followups)
    friendly = {
        "ADD_TO_VISIO": "Add to Visio map (controller up, DNAC/LLDP port known)",
        "DO_NOT_ADD_UNREACHABLE": "Do not add (unreachable / not on yet)",
        "ENABLE_LLDP": "Enable LLDP on switch/AP",
        "VISIO_ONLY_REVIEW": "Visio-only — review",
        "MANUAL_PORT_ON_VISIO": "Paired but no port text — add if needed",
        "REVIEW": "Other review",
    }
    ws.cell(row_i, 1, "Bucket").font = BOLD
    ws.cell(row_i, 2, "Meaning").font = BOLD
    ws.cell(row_i, 3, "Count").font = BOLD
    row_i += 1
    for bucket, n in by.most_common():
        ws.cell(row_i, 1, bucket)
        ws.cell(row_i, 2, friendly.get(bucket, bucket))
        ws.cell(row_i, 3, n)
        row_i += 1

    row_i += 1
    ws.cell(row_i, 1, "What to do").font = BOLD
    row_i += 1
    ws.cell(row_i, 1, "1. Open All APs (filter action_bucket: good / modified / human_followup).")
    row_i += 1
    ws.cell(row_i, 1, "2. Open Port spacing problems → fix TE2/0/ 48 style text in Visio.")
    row_i += 1
    ws.cell(row_i, 1, "3. Open Incomplete labels → add missing switch hostname on the port box.")
    row_i += 1
    ws.cell(
        row_i,
        1,
        "4. Open Human follow-up → add-to-map / enable LLDP / skip unreachable as listed.",
    )
    row_i += 1
    ws.cell(row_i, 1, "5. Spot-check Modified (from 04_1).")
    row_i += 2
    ws.cell(row_i, 1, f"CDN folder: {meta.get('cdn_folder', '')}")
    row_i += 1
    ws.cell(row_i, 1, f"Inventory: {meta.get('visio_xlsx', '')}")
    row_i += 1
    ws.cell(row_i, 1, f"04_1 Actions used: {meta.get('actions_xlsx', '(none)')}")
    row_i += 1
    ws.cell(row_i, 1, f"HF source: {meta.get('hf_source', '')}")

    ws.column_dimensions["A"].width = _scale_col_width(56)
    ws.column_dimensions["B"].width = _scale_col_width(48)
    ws.column_dimensions["C"].width = 10

    _write_sheet(wb, "All APs", all_aps, ACTION_READ_COLS)
    _write_sheet(wb, "Port spacing problems", spacing, SPACING_COLS)
    _write_sheet(wb, "Incomplete labels", incomplete, INCOMPLETE_COLS)
    _write_sheet(wb, "Good (from 04_1)", good, ACTION_READ_COLS)
    _write_sheet(wb, "Modified (from 04_1)", modified, ACTION_READ_COLS)
    _write_sheet(wb, "Human follow-up", followups, FOLLOWUP_COLS)

    try:
        wb.save(out_xlsx)
        written = out_xlsx
    except PermissionError:
        alt = out_xlsx.with_name(
            f"{out_xlsx.stem}_{datetime.now().strftime('%H%M%S')}{out_xlsx.suffix}"
        )
        wb.save(alt)
        written = alt

    # Sidecar JSON / TXT
    stem = written.with_suffix("")
    payload = {
        "generated_at": meta.get("stamp"),
        "cdn_version": meta.get("cdn_version"),
        "cdn_folder": meta.get("cdn_folder"),
        "counts": {
            "all_aps": len(all_aps),
            "spacing": len(spacing),
            "incomplete_labels": len(incomplete),
            "good": len(good),
            "modified": len(modified),
            "human_followup": len(followups),
            "followup_by_bucket": dict(by),
        },
        "spacing": spacing,
        "incomplete_labels": incomplete,
        "human_followup": followups,
    }
    json_path = Path(str(stem) + ".json")
    txt_path = Path(str(stem) + ".txt")
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    txt_lines = [
        f"05 follow-up — {meta.get('stamp')} — CDN {meta.get('cdn_version')}",
        f"All APs:               {len(all_aps)}",
        f"Port spacing problems: {len(spacing)}",
        f"Incomplete labels:     {len(incomplete)}",
        f"Good (04_1):           {len(good)}",
        f"Modified (04_1):       {len(modified)}",
        f"Human follow-up:       {len(followups)}",
        "",
    ]
    for bucket, n in by.most_common():
        txt_lines.append(f"  {bucket}: {n} — {friendly.get(bucket, '')}")
    txt_path.write_text("\n".join(txt_lines) + "\n", encoding="utf-8")
    meta["json_path"] = str(json_path)
    meta["txt_path"] = str(txt_path)
    return written


def parse_args(argv=None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument(
        "--version",
        metavar="Vn",
        default="",
        help="Force CDN version (V0/V1/V2/…). Default = latest under work/CDN.",
    )
    p.add_argument(
        "--folder",
        metavar="PATH",
        default="",
        help="Optional drawings folder instead of work/CDN/Vn.",
    )
    p.add_argument(
        "--results-dir",
        default=str(DEFAULT_RESULTS),
        help="Output folder (default: ../Results)",
    )
    p.add_argument(
        "--actions-xlsx",
        default="",
        help="04 Actions Excel (default: resolve 04_Visio_Update_Actions.xlsx or legacy 04_1)",
    )
    p.add_argument(
        "--list-versions",
        action="store_true",
        help="List work/CDN/Vn folders and exit.",
    )
    p.add_argument(
        "--skip-extract",
        action="store_true",
        help="Reuse existing Results/02a_Visio_Inventory_from_Vn.xlsx if present.",
    )
    p.add_argument(
        "--use-03-alignment",
        action="store_true",
        help=(
            "Load Human follow-up from Results/03_Alignment_Worklist.xlsx "
            "(keeps VISIO_ONLY etc. identical to step 03)."
        ),
    )
    p.add_argument(
        "--alignment-xlsx",
        default="",
        help="Override path to 03_Alignment_Worklist.xlsx",
    )
    p.add_argument(
        "--controller-date",
        default="",
        help=(
            "Controller export calendar date (D/M/YYYY or YYYY-MM-DD). "
            "Default: primary day from Results/source_manifest.json."
        ),
    )
    p.add_argument(
        "--run-date",
        default="",
        help=(
            "05_1 run calendar day for status_snapshots folder (D/M/YYYY or YYYY-MM-DD). "
            "Default: today."
        ),
    )
    p.add_argument(
        "--visio-date",
        default="",
        help="Visio drawing as-of date (date only). Default: parse from --visio-drawings folder name.",
    )
    p.add_argument(
        "--visio-drawings",
        default="",
        help=(
            "Visio source folder for 02a extract (e.g. ..\\drawings\\Visio 1-11-2026). "
            "Default: work/CDN/Vn when omitted."
        ),
    )
    p.add_argument(
        "--soft-report",
        action="store_true",
        help=(
            "05_1: show soft Path A as Visio-linked rows (before/after names, page, file). "
            "Set by run_full_pipeline when --soft / --soft-apply."
        ),
    )
    return p.parse_args(argv)


def main(argv=None) -> int:
    args = parse_args(argv)
    if args.list_versions:
        print(f"CDN root: {CDN_ROOT}")
        for v in list_cdn_versions():
            mark = " (latest)" if v == (list_cdn_versions() or [""])[-1] else ""
            print(f"  {v}  →  {CDN_ROOT / v}{mark}")
        return 0 if list_cdn_versions() else 1

    results_dir = Path(args.results_dir)
    if not results_dir.is_absolute():
        results_dir = (HERE / results_dir).resolve()
    results_dir.mkdir(parents=True, exist_ok=True)

    catalog = results_dir / "01_AP_Source_Catalog.xlsx"
    if not catalog.is_file():
        catalog = ROOT / "output" / "01_AP_Source_Catalog.xlsx"
    if not catalog.is_file():
        raise SystemExit(f"Missing catalog. Run 01 first:\n  {catalog}")

    if args.folder:
        cdn_folder = Path(args.folder)
        if not cdn_folder.is_absolute():
            cdn_folder = (HERE / cdn_folder).resolve()
        ver_label = (
            cdn_folder.name
            if VERSION_RE.match(cdn_folder.name)
            else "custom"
        )
    else:
        cdn_root = cdn_root_for_results(results_dir)
        ver = _clean(args.version) or latest_cdn_version(cdn_root)
        cdn_folder = resolve_cdn_folder(ver, cdn_root)
        ver_label = cdn_folder.name

    visio_xlsx = results_dir / f"02a_Visio_Inventory_from_{ver_label}.xlsx"
    visio_bundle_folder = cdn_folder
    if _clean(args.visio_drawings):
        visio_bundle_folder = Path(args.visio_drawings)
        if not visio_bundle_folder.is_absolute():
            visio_bundle_folder = (HERE / visio_bundle_folder).resolve()
    if args.skip_extract and visio_xlsx.is_file():
        print(f"  Reusing modified inventory: {visio_xlsx}")
    else:
        print("  Pre-edit inventory 02a_Visio_Inventory.xlsx is not replaced.")
        print(f"  Visio extract:  {cdn_folder} (CDN after step 04)")
        refresh_visio_inventory(cdn_folder, visio_xlsx)

    actions_xlsx = Path(args.actions_xlsx) if args.actions_xlsx else None
    if actions_xlsx is not None and not actions_xlsx.is_absolute():
        actions_xlsx = (HERE / actions_xlsx).resolve()
    if not actions_xlsx:
        from apply_visio_04_core import resolve_visio_update_actions_xlsx

        actions_xlsx = resolve_visio_update_actions_xlsx(results_dir) or (
            results_dir / "04_Visio_Update_Actions.xlsx"
        )

    print("05 — Spacing + human follow-up report")
    print(f"  CDN:     {cdn_folder} ({ver_label})")
    print(f"  Catalog: {catalog}")
    print(f"  Visio:   {visio_xlsx}")
    print(f"  Actions: {actions_xlsx if actions_xlsx.is_file() else '(not found — Good/Modified empty)'}")
    print(f"  Results: {results_dir}")

    compare_core = _load("compare_core", LIB / "compare_core.py")
    ml = _load("modify_logic", LIB / "modify_logic.py")

    visio_aps = compare_core.B.load_visio_rows(visio_xlsx)
    final_by_sheet = compare_core.load_monitor_rows(catalog)
    result = compare_core.compare_all_with_soft_ports(visio_aps, final_by_sheet)
    try:
        from align_worklist import enrich_compare_result

        enrich_compare_result(result)
    except Exception as exc:
        print(f"  (align enrich skipped: {exc})")

    rows = list(result.get("all_results") or [])
    spacing: list[dict] = []
    incomplete: list[dict] = []
    for row in rows:
        hit_s = classify_spacing(row, ml)
        if hit_s:
            spacing.append(hit_s)
        hit_i = classify_incomplete(row, ml)
        if hit_i:
            incomplete.append(hit_i)

    alignment_xlsx = (
        Path(args.alignment_xlsx)
        if args.alignment_xlsx
        else results_dir / "03_Catalog_vs_Visio_Compare.xlsx"
    )
    if args.alignment_xlsx and not alignment_xlsx.is_absolute():
        alignment_xlsx = (HERE / alignment_xlsx).resolve()

    hf_source = "05-compare"
    followups: list[dict] = []
    if args.use_03_alignment:
        loaded = load_followups_from_03_alignment(alignment_xlsx)
        if loaded is not None:
            followups = loaded
            hf_source = f"03-alignment ({alignment_xlsx.name})"
            print(f"  Human follow-up from: {alignment_xlsx} ({len(followups)} rows)")
        else:
            print(
                f"  (03 alignment missing/unreadable — falling back to live compare: "
                f"{alignment_xlsx})"
            )
            followups = human_followup_rows(result)
    else:
        followups = human_followup_rows(result)

    _all_raw, good, modified, _skipped = load_04_buckets(actions_xlsx)
    followups = mark_also_modified(followups, modified, results_dir=results_dir)
    all_aps, good, modified, followups = build_partitioned_all_aps(
        good, modified, followups
    )

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    meta = {
        "stamp": stamp,
        "cdn_version": ver_label,
        "cdn_folder": str(cdn_folder),
        "visio_xlsx": str(visio_xlsx),
        "actions_xlsx": str(actions_xlsx) if actions_xlsx.is_file() else "(none)",
        "hf_source": hf_source,
    }
    out_xlsx = results_dir / "05_Visio_Followup_Report.xlsx"
    written = write_report(
        out_xlsx,
        meta=meta,
        spacing=spacing,
        incomplete=incomplete,
        all_aps=all_aps,
        good=good,
        modified=modified,
        followups=followups,
    )
    print(f"  All APs:    {len(all_aps)}  (= {len(good)}+{len(modified)}+{len(followups)})")
    print(f"  Spacing:    {len(spacing)}")
    print(f"  Incomplete: {len(incomplete)}")
    print(f"  Good:       {len(good)}")
    print(f"  Modified:   {len(modified)}")
    print(f"  Follow-up:  {len(followups)}  [{hf_source}]")
    print(f"  Excel:      {written}")
    print(f"  JSON:       {meta.get('json_path')}")
    print(f"  TXT:        {meta.get('txt_path')}")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
