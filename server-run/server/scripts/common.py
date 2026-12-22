# -*- coding: utf-8 -*-
"""Shared helpers for the Try portable Visio ↔ DNAC/LLDP/NCE pipeline."""

from __future__ import annotations

import csv
import re
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Regex / constants
# ---------------------------------------------------------------------------

AP_TOKEN_RE = re.compile(r"(?i)(?:^|[_/\-])AP(?:[-_]?\d{1,3}|_[A-Za-z])")
CDP_ENTRY_RE = re.compile(
    r"(?P<switch>[^,]+?)\s*\(\s*Port\s*:\s*(?P<port>[^)]+)\)",
    re.I,
)
AP_OWN_PORT_RE = re.compile(r"(?i)^(?:GigabitEthernet|Gi|GE)?\s*0(?:/0)?$")
FLOOR_TOKEN_RE = re.compile(
    r"(?i)^(?:\d{1,2}(?:F|MF|LM|UM)?|GF|BF|RF|UG|LG|MF|LM|UM|1LM|5MF|LMF|UMF)$"
)
CANON_SLASH_RE = re.compile(
    r"(?i)^([A-Za-z][A-Za-z0-9-]*)_(\d{1,2}F|GF|BF|RF|\d{1,2}MF|\d{1,2}LM)_"
    r"([A-Za-z0-9]+)/(R\d+)/(AP.*)$"
)

# Approved exception (the ONLY site-specific rule in the pipeline): ST1 and
# SWS are the old and new names of the same physical site. Every other site
# is matched by its own name; renamed sites elsewhere are NOT aliased.
SITE_ALIASES = {"ST1": "ST1_SWS", "SWS": "ST1_SWS"}
PAIR_MIN = 0.90
PAIR_LIKELY_SCORE = 0.95
PAIR_SITE_ALIAS_SCORE = 0.99
SWITCH_LIKELY_MIN = 0.92
SOFT_PATH_A_SCORE = 0.86
SITE_SIMILAR_MIN = 0.80
DESC_SIMILAR_MIN = 0.72
DESC_PREFIX_MIN = 4
DESC_WEAK_PREFIXES = ("NEAR", "BY", "AT")
NO_REACH_INFO = "no such information"

PORT_TYPE_ALIASES: list[tuple[str, str]] = [
    ("TWENTYFIVEGIGABITETHERNET", "TWE"),
    ("TWENTYFIVEGIGE", "TWE"),
    ("TWOGIGABITETHERNET", "TW"),
    ("TENGIGABITETHERNET", "TE"),
    ("TEN-GIGABITETHERNET", "TE"),
    ("FIVEGIGABITETHERNET", "FI"),
    ("FIVEGIGE", "FI"),
    ("FIVEGE", "FI"),
    ("XGIGABITETHERNET", "XGE"),
    ("APPGIGABITETHERNET", "AP"),
    ("GIGABITETHERNET", "GE"),
    ("FASTETHERNET", "FA"),
    ("MULTIGE", "MU"),
    ("100GIGABITETHERNET", "100GE"),
    ("40GIGABITETHERNET", "40GE"),
    ("25GIGABITETHERNET", "25GE"),
    ("10GIGABITETHERNET", "10GE"),
    ("100GE", "100GE"),
    ("40GE", "40GE"),
    ("25GE", "25GE"),
    ("10GE", "10GE"),
    ("TWOGE", "TW"),
    ("TWE", "TWE"),
    ("XGE", "XGE"),
    ("MU", "MU"),
    ("FI", "FI"),
    ("TW", "TW"),
    ("TE", "TE"),
    ("TEN", "TE"),
    ("GE", "GE"),
    ("GI", "GE"),
    ("FA", "FA"),
    ("AP", "AP"),
]

REC_AP_PREFIX = "Update Visio AP name to match catalog: "
REC_PORT_UPDATE_PREFIX = "Update Visio port to: "
REC_PORT_ADD_PREFIX = "Add Visio port: "

ALL_SAME = "100% same (AP+switch+port)"
AP_OK_PARTIAL = "AP matched; switch/port differ"
AP_LIKELY = "AP very likely; check switch/port"
DIFF = "not the same"
NO_DNAC = "no catalog name"


# ---------------------------------------------------------------------------
# Basics
# ---------------------------------------------------------------------------

def sources_present_slug(
    sources_present: str = "",
    *,
    in_dnac: str = "",
    in_nce: str = "",
    in_lldp: str = "",
) -> str:
    """Stable source slice for catalog identity (Option B: DNAC-only vs LLDP-only, …)."""
    parts: list[str] = []
    sp = clean(sources_present)
    if sp:
        for token in re.split(r"[^A-Za-z]+", sp.upper()):
            if token in {"DNAC", "NCE", "LLDP"} and token not in parts:
                parts.append(token)
        if parts:
            return "+".join(sorted(parts))
    for raw, label in (
        (in_dnac, "DNAC"),
        (in_nce, "NCE"),
        (in_lldp, "LLDP"),
    ):
        if str(raw or "").casefold() in {"yes", "y", "true", "1"}:
            if label not in parts:
                parts.append(label)
    return "+".join(sorted(parts))


def catalog_identity_key(
    ap_name: str,
    ap_vendor: str = "",
    sources_present: str = "",
    *,
    in_dnac: str = "",
    in_nce: str = "",
    in_lldp: str = "",
) -> str:
    """Unique catalog/compare id: name + vendor + source slice (not name+vendor alone)."""
    key = normalize_name(clean(ap_name) or "")
    if not key:
        return ""
    vendor = clean(ap_vendor).casefold()
    slug = sources_present_slug(
        sources_present, in_dnac=in_dnac, in_nce=in_nce, in_lldp=in_lldp
    )
    if vendor and slug:
        return f"{key}|{vendor}|{slug}"
    if vendor:
        return f"{key}|{vendor}"
    if slug:
        return f"{key}|{slug}"
    return key


def clean(text) -> str:
    return re.sub(r"\s+", " ", str(text or "").strip())


def display_name(name: str) -> str:
    text = clean(name)
    text = re.sub(r"\s*([/_-])\s*", r"\1", text)
    text = re.sub(r"(?i)AP\s+(\d)", r"AP\1", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_name(name: str) -> str:
    text = display_name(name)
    text = re.sub(r"\b\d{1,3}(?:\.\d{1,3}){3}\b", "", text)
    text = text.upper().replace(" ", "")
    text = re.sub(r"[/_-]+", "-", text)
    return text.strip("-")


def normalize_mac(mac: str) -> str:
    s = re.sub(r"[^0-9A-Fa-f]", "", mac or "")
    if len(s) != 12:
        return ""
    return ":".join(s[i : i + 2] for i in range(0, 12, 2)).lower()


def normalize_ip(ip: str) -> str:
    s = clean(ip)
    if re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", s):
        return s
    return ""


def repair_glued_ipv4_text(text: str) -> str:
    """Repair Visio glued octets (e.g. ``10.247.3617.`` → ``10.247.36.17``)."""
    raw = re.sub(r"\s+", "", clean(text))
    match = re.fullmatch(r"(\d{1,3})\.(\d{1,3})\.(\d{4,6})\.?", raw)
    if not match:
        return ""
    first, second, tail = match.groups()
    if not (first.isdigit() and second.isdigit() and 0 <= int(first) <= 255 and 0 <= int(second) <= 255):
        return ""
    splits: list[str] = []
    for cut in range(1, len(tail)):
        left, right = tail[:cut], tail[cut:]
        if (
            1 <= len(left) <= 3
            and 1 <= len(right) <= 3
            and 0 <= int(left) <= 255
            and 0 <= int(right) <= 255
        ):
            splits.append(f"{int(first)}.{int(second)}.{int(left)}.{int(right)}")
    if len(splits) != 1:
        return ""
    return splits[0]


def canonical_visio_ip(visio_ip: str = "", visio_ip_canon: str = "") -> str:
    """Logical IPv4 for compare (raw drawn text may be glued or typo)."""
    c = normalize_ip(clean(visio_ip_canon))
    if c:
        return c
    c = normalize_ip(clean(visio_ip))
    if c:
        return c
    repaired = repair_glued_ipv4_text(clean(visio_ip))
    return normalize_ip(repaired) if repaired else ""


def format_sourced_identity(entries, *, kind: str = "ip") -> str:
    """One IP or MAC from DNAC, NCE, and LLDP.

    One shared value is returned alone. When DNAC and NCE disagree and
    exactly one of them is up, the down value is left out. Any values
    that are still different are listed DNAC, then NCE, then LLDP, with
    the source in brackets. Sources that share a value are named together.
    """
    norm_fn = normalize_mac if kind == "mac" else normalize_ip
    by: dict[str, tuple[str, str]] = {}
    for source, value, status in entries:
        src = clean(str(source or "")).upper()
        if src == "NEC":
            src = "NCE"
        if src not in {"DNAC", "NCE", "LLDP"}:
            continue
        shown = norm_fn(str(value or ""))
        if not shown:
            continue
        by[src] = (shown, classify_reach_state(str(status or "")))
    dnac = by.get("DNAC")
    nce = by.get("NCE")
    if dnac and nce and dnac[0] != nce[0]:
        if nce[1] == "up" and dnac[1] == "down":
            by.pop("DNAC", None)
        elif dnac[1] == "up" and nce[1] == "down":
            by.pop("NCE", None)
    groups: list[tuple[str, list[str]]] = []
    for src in ("DNAC", "NCE", "LLDP"):
        if src not in by:
            continue
        shown = by[src][0]
        if groups and groups[-1][0] == shown:
            groups[-1][1].append(src)
        else:
            groups.append((shown, [src]))
    if not groups:
        return ""
    if len(groups) == 1:
        return groups[0][0]
    return ", ".join(f"{shown} ({', '.join(srcs)})" for shown, srcs in groups)


def looks_like_ap_name(name: str) -> bool:
    n = clean(name)
    if not n:
        return False
    if AP_TOKEN_RE.search(n):
        return True
    if re.search(r"(?i)^AP[-_]?\d|^C\d{4}.*(?:ap|test)|unified\s*ap|airengine", n):
        return True
    return False


def lldp_ap_vendor(description: str) -> str:
    """Vendor when LLDP system_description clearly identifies an AP.

    Matches Cisco/Huawei plus an AP marker (e.g. \"Cisco AP Software\",
    \"Huawei AP\", AirEngine). Empty string when the neighbor is not an AP.
    """
    text = clean(description).casefold()
    if not text:
        return ""
    if "cisco ap software" in text or re.search(r"(?i)\bcisco\s+ap\b", text):
        return "Cisco"
    if "huawei ap" in text or "airengine" in text:
        return "Huawei"
    has_ap = bool(re.search(r"(?i)\bap\b", text))
    if has_ap and "cisco" in text:
        return "Cisco"
    if has_ap and "huawei" in text:
        return "Huawei"
    return ""


def is_nce_ap_device(role: str = "", device_type: str = "") -> bool:
    """True for NCE access points only — not WAC / AC controllers.

    Role=AP wins. Role=WAC (or other non-AP roles) is always excluded, even
    when Device Type contains AirEngine (e.g. AirEngine9700-M1 WAC).
    If Role is blank, allow AirEngine AP models but not 9700 / controller SKUs.
    """
    role = clean(role).casefold()
    dt = clean(device_type).casefold()
    # Controllers / WACs share the AirEngine brand (9700-M1, etc.)
    if dt and re.search(r"9700|\bwac\b|controller", dt):
        return False
    if role and role != "ap":
        return False
    if role == "ap":
        return True
    if not dt or "airengine" not in dt:
        return False
    return True


def is_lldp_ap_neighbor(system_name: str = "", system_description: str = "") -> bool:
    """LLDP neighbor counts as an AP via description vendor+AP, or AP-like name."""
    if lldp_ap_vendor(system_description):
        return True
    return looks_like_ap_name(system_name)


def looks_like_ap_neighbor_host(name: str) -> bool:
    n = clean(name)
    if not n:
        return False
    if AP_TOKEN_RE.search(n):
        return True
    if re.search(r"(?i)(?:^|/)AP\d{1,3}(?:[-_/]|$)", n):
        return True
    return False


def is_ap_own_port(port: str) -> bool:
    p = clean(port).replace(" ", "")
    if not p:
        return False
    if AP_OWN_PORT_RE.match(p):
        return True
    return bool(re.fullmatch(r"(?i)(?:GigabitEthernet|Gi|GE)0", p))


def latest_file(folder: Path, patterns: list[str]) -> Path | None:
    if not folder.is_dir():
        return None
    hits: list[Path] = []
    for pat in patterns:
        hits.extend(folder.glob(pat))
    hits = [p for p in hits if p.is_file() and not p.name.startswith("~$")]
    if not hits:
        return None
    return sorted(hits, key=lambda p: p.stat().st_mtime, reverse=True)[0]


def sheet_dicts(path: Path, sheet_name: str | None = None) -> list[dict]:
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet_name and sheet_name in wb.sheetnames:
        sh = wb[sheet_name]
    else:
        sh = wb[wb.sheetnames[0]]
    rows = sh.iter_rows(values_only=True)
    header = next(rows, None)
    if not header:
        wb.close()
        return []
    cols = []
    for i, h in enumerate(header):
        key = clean(h).lower().replace(" ", "_") if h is not None else f"col{i}"
        cols.append(key)
    out = []
    for row in rows:
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue
        item = {}
        for i, key in enumerate(cols):
            item[key] = row[i] if i < len(row) else None
        out.append(item)
    wb.close()
    return out


def csv_dicts(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


# ---------------------------------------------------------------------------
# Switch / port / vendor
# ---------------------------------------------------------------------------

def normalize_switch_key(name: str) -> str:
    n = clean(name).upper()
    if not n:
        return ""
    n = n.split(".")[0]
    n = re.sub(r"[\s_]+", "-", n)
    n = re.sub(
        r"-(?:\d{2,4}(?:UXG|PXG|PD|PSL|PS|P|T|X|U)[A-Z0-9]*)+$",
        "",
        n,
    )
    return n.strip("-")


def switches_same_chassis(a: str, b: str) -> bool:
    if not a or not b:
        return False
    if a == b:
        return True
    short, long = (a, b) if len(a) <= len(b) else (b, a)
    if len(short) < 10:
        return False
    return long.endswith(short) or long.endswith("-" + short)


def normalize_port_key(port: str) -> str:
    p = clean(port).upper().replace(" ", "")
    if not p:
        return ""
    repls = (
        (r"^TWENTYFIVEGIGABITETHERNET|^TWENTYFIVEGIGE|^TWENTYFIVEGIG|^TWE", "TF"),
        (r"^FORTYGIGABITETHERNET|^FORTYGIGE|^FO", "FO"),
        (r"^HUNDREDGIGE|^HUNDREDGIGABITETHERNET|^HU", "HU"),
        (r"^TENGIGABITETHERNET|^TENGIGE|^TE", "TE"),
        (r"^GIGABITETHERNET|^GI|^GE", "GI"),
        (r"^FASTETHERNET|^FA", "FA"),
        (r"^ETHERNET|^ET", "ET"),
    )
    for pat, short in repls:
        np = re.sub(pat, short, p)
        if np != p:
            p = np
            break
    return p


def normalize_switch(name: str) -> str:
    key = normalize_name(name)
    if not key:
        return ""
    key = re.sub(
        r"-(?:C\d{4}[A-Z0-9]*|S\d{4}[A-Z0-9]*|C9200[A-Z0-9]*|C2960[A-Z0-9]*|"
        r"C3650[A-Z0-9]*|C9300[A-Z0-9]*|S5755[A-Z0-9]*|PSL|LPS)$",
        "",
        key,
    )
    return key.strip("-")


def collapse_port_typos(port: str) -> str:
    """Compare-only cleanup: keep semantics, fix mechanical drawing typos."""
    text = clean(port)
    if not text:
        return ""
    # Double slashes, extra spaces (e.g. ``MU 1//0/6``). The drawing text
    # stays as drawn until a catalog port confirms the repair.
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"/+", "/", text)
    return text.strip()


def _drawn_port_token(port: str) -> str:
    """Port token as drawn, with a trailing ``(note)`` removed."""
    text = clean(port)
    if not text:
        return ""
    return re.split(r"[\(\[]", text, maxsplit=1)[0].strip()


def port_token_is_broken(port: str) -> bool:
    """True when the drawn port has a space or a repeated slash.

    ``MU 1//0/6`` and ``MU1//0/6`` are broken. ``GigabitEthernet2/0/45``
    and ``GE2/0/45`` are normal spellings of the same port.
    """
    token = _drawn_port_token(port)
    if not token:
        return False
    if re.search(r"/{2,}", token):
        return True
    return bool(re.search(r"\s", token))


def port_drawing_typo_target(visio_port: str, catalog_port: str) -> str:
    """Catalog Visio-style port when the drawing only mistyped that same interface.

    ``MU 1//0/6`` with catalog ``MU1/0/6`` returns ``MU1/0/6``.
    A blank catalog port returns "" — the code does not invent an interface.
    A different interface returns "". An alias such as ``GigabitEthernet``
    versus ``GE`` returns "".
    """
    drawn = _drawn_port_token(visio_port)
    catalog = clean(catalog_port)
    if not drawn or not catalog or not port_token_is_broken(drawn):
        return ""
    if not port_exact_match(drawn, catalog):
        return ""
    target = to_visio_port_style(catalog)
    if not target or _drawn_port_token(target) == drawn:
        return ""
    return target


def _port_body(port: str) -> str:
    text = collapse_port_typos(port).upper().replace(" ", "")
    if not text:
        return ""
    return re.split(r"[\(\[]", text, maxsplit=1)[0]


def parse_port(port: str) -> tuple[str, str]:
    text = _port_body(port)
    if not text:
        return "", ""
    for long, short in PORT_TYPE_ALIASES:
        if not text.startswith(long):
            continue
        rest = text[len(long) :]
        if rest == "" or rest[0].isdigit() or rest[0] in "/-":
            numbers = rest.lstrip("/-").replace("-", "/")
            numbers = re.sub(r"/+", "/", numbers).strip("/")
            return short, numbers
    # Visio sometimes writes GE/1/0/46 (type + slash before unit)
    match = re.match(r"^([A-Z]+)[/\-]+(\d.*)$", text)
    if match:
        numbers = match.group(2).replace("-", "/")
        numbers = re.sub(r"/+", "/", numbers).strip("/")
        kind = match.group(1)
        for long, short in PORT_TYPE_ALIASES:
            if kind == long or kind == short:
                kind = short
                break
        return kind, numbers
    match = re.match(r"^([A-Z]+?)(\d.*)$", text)
    if match:
        numbers = match.group(2).replace("-", "/")
        numbers = re.sub(r"/+", "/", numbers).strip("/")
        return match.group(1), numbers
    return text, ""


def normalize_port(port: str) -> str:
    kind, numbers = parse_port(port)
    if not kind and not numbers:
        return ""
    if not numbers:
        return kind
    return f"{kind}{numbers.replace('/', '-')}"


def to_visio_port_style(port: str) -> str:
    kind, numbers = parse_port(port)
    if not kind:
        return clean(port)
    if not numbers:
        return kind
    return f"{kind}{numbers}"


def port_exact_match(left: str, right: str) -> bool:
    left = collapse_port_typos(left)
    right = collapse_port_typos(right)
    lk, ln = parse_port(left)
    rk, rn = parse_port(right)
    if not lk or not rk or not ln or not rn:
        a = normalize_port(left)
        b = normalize_port(right)
        return bool(a) and a == b
    return lk == rk and ln == rn


def port_similarity(left: str, right: str) -> float:
    if not _port_body(left) or not _port_body(right):
        return 0.0
    return 1.0 if port_exact_match(left, right) else 0.0


def switch_similarity(left: str, right: str) -> float:
    a = normalize_switch(left)
    b = normalize_switch(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def _vendor_token_ok(text: str) -> str:
    """Return cleaned vendor or '' if placeholder (NA / N/A / unknown)."""
    v = clean(text)
    if not v:
        return ""
    if v.upper() in {"NA", "N/A", "N.A.", "NONE", "NULL", "UNKNOWN", "-", "--"}:
        return ""
    return v


def infer_vendor_from_text(*texts: str) -> str:
    blob = " ".join(clean(t) for t in texts if t)
    if not blob:
        return ""
    # Cisco AP / switch SKUs and hostnames (C2960X, C9300, AIR-AP2802, CW9176, …)
    if re.search(
        r"(?i)(?:\bcisco\b|\bcatalyst\b|\baironet\b|"
        r"\bAIR-AP\b|\bAIR-CAP\b|\bC9\d{3}|\bCW9\d{2}|"
        r"\bC2960|\bC3650|\bC3850|\bC9200|\bC9300|\bC9400|\bC9500|"
        r"\bIE[\-_]?3\d{3})",
        blob,
    ):
        return "Cisco"
    if re.search(
        r"(?i)(?:\bhuawei\b|\bairengine\b|\bS57\d{2}|\bS53\d{2}|\bS67\d{2}|"
        r"\bCE68|\bCE88|\bATN\b)",
        blob,
    ):
        return "Huawei"
    return ""


def infer_ap_vendor(*texts: str, explicit: str = "") -> str:
    """Prefer explicit non-placeholder vendor, else infer from platform/name."""
    explicit = _vendor_token_ok(explicit)
    if explicit:
        # Normalise common spellings
        low = explicit.lower()
        if "cisco" in low:
            return "Cisco"
        if "huawei" in low:
            return "Huawei"
        return explicit.title()
    return infer_vendor_from_text(*texts)


def infer_switch_vendor(switch_name: str, extra: str = "") -> str:
    return infer_vendor_from_text(switch_name, extra)


def topology_class(ap_vendor: str, sw_vendor: str) -> str:
    ap = (ap_vendor or "").strip().title()
    sw = (sw_vendor or "").strip().title()
    if ap == "Cisco" and sw == "Cisco":
        return "same_cisco"
    if ap == "Huawei" and sw == "Huawei":
        return "same_huawei"
    if ap == "Cisco" and sw == "Huawei":
        return "cross_cisco_ap_huawei_sw"
    if ap == "Huawei" and sw == "Cisco":
        return "cross_huawei_ap_cisco_sw"
    if ap and sw and ap != sw:
        return "cross_other"
    return "unknown"


def _trusted_identity(
    ap_vendor: str,
    sw_vendor: str,
    dnac_value: str,
    nce_value: str,
    lldp_value: str,
    *,
    kind: str,
) -> tuple[str, str]:
    """Pick one IP or MAC by the same vendor / topology rules.

    DNAC is used only for a Cisco AP on a Cisco switch. NCE is used only
    for a Huawei AP on a Huawei switch. LLDP can see both vendors, so it
    fills a blank same-vendor controller and it is the only value used for
    a cross-vendor pair. When the switch vendor is unknown, a value is used
    only when every source that has one agrees. A disagreeing value from
    the other controller is never borrowed.
    """
    norm = normalize_ip if kind == "ip" else normalize_mac
    dnac = norm(dnac_value)
    nce = norm(nce_value)
    lldp = norm(lldp_value)
    topo = topology_class(ap_vendor, sw_vendor)
    if topo == "same_cisco":
        if dnac:
            return dnac, "DNAC"
        if lldp:
            return lldp, "LLDP"
        return "", ""
    if topo == "same_huawei":
        if nce:
            return nce, "NCE"
        if lldp:
            return lldp, "LLDP"
        return "", ""
    if topo.startswith("cross_"):
        if lldp:
            return lldp, "LLDP"
        return "", ""
    present = [(src, val) for src, val in (("DNAC", dnac), ("NCE", nce), ("LLDP", lldp)) if val]
    if present and len({val for _src, val in present}) == 1:
        return present[0][1], "+".join(src for src, _val in present)
    return "", ""


def trusted_ap_ip(
    ap_vendor: str,
    sw_vendor: str,
    dnac_ip: str = "",
    nce_ip: str = "",
    lldp_ip: str = "",
) -> tuple[str, str]:
    """Return ``(ip, source)`` for the address a Visio AP should show."""
    return _trusted_identity(
        ap_vendor, sw_vendor, dnac_ip, nce_ip, lldp_ip, kind="ip"
    )


def _values_from_up_sources(
    dnac_value: str,
    nce_value: str,
    lldp_value: str,
    dnac_status: str,
    nce_status: str,
    lldp_status: str,
    *,
    kind: str,
) -> tuple[str, str, str]:
    """Blank a down source when any up source has a value.

    Two up sources that disagree both stay, so the vendor rule can still
    pick one and the report can still flag the disagreement. A down value
    is kept only when no up source has a value.
    """
    norm = normalize_ip if kind == "ip" else normalize_mac
    rows = (
        ("DNAC", dnac_value, dnac_status),
        ("NCE", nce_value, nce_status),
        ("LLDP", lldp_value, lldp_status),
    )
    parsed = [(src, norm(value), classify_reach_state(status)) for src, value, status in rows]
    if any(value and state == "up" for _src, value, state in parsed):
        keep = {src for src, value, state in parsed if value and state == "up"}
        return tuple(value if src in keep else "" for src, value, _status in rows)
    return dnac_value, nce_value, lldp_value


def trusted_ap_ip_live(
    ap_vendor: str,
    sw_vendor: str,
    dnac_ip: str = "",
    nce_ip: str = "",
    lldp_ip: str = "",
    dnac_status: str = "",
    nce_status: str = "",
    lldp_status: str = "",
) -> tuple[str, str]:
    """Trusted IP using only up sources when any up source has an address.

    A down controller address does not outrank NCE/LLDP (or DNAC/LLDP) when
    those sources are up. If the up sources themselves disagree, this still
    returns the vendor-trusted address; the caller flags that disagreement
    and does not pretend the other up address was unseen.
    """
    dnac_ip, nce_ip, lldp_ip = _values_from_up_sources(
        dnac_ip,
        nce_ip,
        lldp_ip,
        dnac_status,
        nce_status,
        lldp_status,
        kind="ip",
    )
    return trusted_ap_ip(ap_vendor, sw_vendor, dnac_ip, nce_ip, lldp_ip)


def arbitrate_mac(dnac_mac: str, nce_mac: str, lldp_mac: str) -> str:
    """Decide which controller owns the live AP, by hardware MAC.

    The LLDP chassis MAC is observed on the wire by the AP itself. A
    controller whose recorded AP MAC equals it owns the physical AP; the
    other controller's record is the old hardware. Returns:

    - ``""``        no LLDP MAC, or no controller MAC to compare with
    - ``"AGREE"``   every controller MAC on file equals the wire MAC
    - ``"NCE"``     DNAC and NCE both have MACs; only NCE equals the wire MAC
    - ``"DNAC"``    DNAC and NCE both have MACs; only DNAC equals the wire MAC
    - ``"MISMATCH"`` the wire MAC equals no controller MAC — a different
      physical AP is on the port (replacement / rogue). Never auto-trust.
    """
    wire = normalize_mac(lldp_mac)
    if not wire:
        return ""
    owners = [
        (src, normalize_mac(mac))
        for src, mac in (("DNAC", dnac_mac), ("NCE", nce_mac))
        if normalize_mac(mac)
    ]
    if not owners:
        return ""
    matches = [src for src, mac in owners if mac == wire]
    if len(matches) == len(owners):
        return "AGREE"
    if len(matches) == 1 and len(owners) == 2:
        return matches[0]
    return "MISMATCH"


def pick_live_uplink(
    src_uplinks: dict,
    *,
    dnac_status: str = "",
    nce_status: str = "",
    lldp_status: str = "",
    prefer_dnac_over_lldp: bool = False,
) -> tuple[str, str, str]:
    """Return ``(switch, port, source)`` for the uplink Visio may copy.

    NCE has no switch port. When NCE is up and DNAC is down, the port is
    LLDP, or blank when LLDP has no neighbor — the down CDP port is not
    used. A down DNAC neighbor never wins over an LLDP neighbor that is
    not down. When every neighbor on file belongs to a down source, the
    result is blank.
    """
    def state(src: str) -> str:
        return {
            "DNAC": classify_reach_state(dnac_status),
            "NCE": classify_reach_state(nce_status),
            "LLDP": classify_reach_state(lldp_status),
        }[src]

    def neighbor(src: str) -> tuple[str, str]:
        sw, port = src_uplinks.get(src) or ("", "")
        return clean(sw), clean(port)

    def usable(src: str) -> bool:
        sw, port = neighbor(src)
        return bool(sw or port) and state(src) != "down"

    dnac_state = state("DNAC")
    nce_state = state("NCE")
    if nce_state == "up" and dnac_state == "down":
        if usable("LLDP"):
            sw, port = neighbor("LLDP")
            return sw, port, "LLDP"
        return "", "", ""
    if dnac_state == "down" and usable("LLDP"):
        sw, port = neighbor("LLDP")
        return sw, port, "LLDP"
    if usable("DNAC"):
        sw, port = neighbor("DNAC")
        return sw, port, "DNAC"
    # Mixed-age exports: do not trust stale LLDP neighbor over a present DNAC row.
    if usable("LLDP"):
        if prefer_dnac_over_lldp:
            d_sw, d_port = neighbor("DNAC")
            if (d_sw or d_port) and dnac_state != "down":
                return d_sw, d_port, "DNAC"
        sw, port = neighbor("LLDP")
        return sw, port, "LLDP"
    if prefer_dnac_over_lldp:
        d_sw, d_port = neighbor("DNAC")
        if (d_sw or d_port) and dnac_state != "down":
            return d_sw, d_port, "DNAC"
    return "", "", ""


def trusted_ap_mac(
    ap_vendor: str,
    sw_vendor: str,
    dnac_mac: str = "",
    nce_mac: str = "",
    lldp_mac: str = "",
) -> tuple[str, str]:
    """Return ``(mac, source)`` with the same trust rules as ``trusted_ap_ip``."""
    return _trusted_identity(
        ap_vendor, sw_vendor, dnac_mac, nce_mac, lldp_mac, kind="mac"
    )


_VISIO_IPV4_RE = re.compile(r"(?<!\d)(?:\d{1,3}\.){3}\d{1,3}(?!\d)")
_VISIO_AP_ID_RE = re.compile(r"(?i)(?<![A-Za-z0-9])AP-?\d{1,3}(?!\d)")
_VISIO_PORTISH_RE = re.compile(
    r"(?i)(?<![A-Za-z0-9])(?:"
    r"MultiGE|TenGigabitEthernet|GigabitEthernet|FastEthernet|"
    r"XGigabitEthernet|FiveGigabitEthernet|TwoGigabitEthernet|"
    r"100GE|40GE|25GE|10GE|XGE|GE|Gi|Te|Ten|Fi|Fa|MU|TW|TWE"
    r")\s*/?\s*\d+(?:/\d+){0,3}"
)


def _complete_ipv4s(text: str) -> list[tuple[str, int, int]]:
    found: list[tuple[str, int, int]] = []
    for match in _VISIO_IPV4_RE.finditer(text or ""):
        parts = match.group(0).split(".")
        if all(part.isdigit() and 0 <= int(part) <= 255 for part in parts):
            found.append((match.group(0), match.start(), match.end()))
    return found


def _row_label_owns_single_ip(row: dict, text: str, ip: str) -> bool:
    """This row's ``ap_name`` matches the AP on a label shared by duplicate shape rows."""
    if not ip or not text or ip not in text:
        return False
    name = str(row.get("ap_name") or row.get("visio_ap_name") or "").strip()
    if not name:
        return False
    if name in text:
        return True
    compact_name = re.sub(r"\s+", "", name.replace("_", ""))
    compact_text = re.sub(r"\s+", "", text.replace("_", ""))
    return compact_name in compact_text


def _ap_ips_on_one_label(text: str) -> list[str]:
    """Addresses on one AP label that are not a switch address sitting before a port."""
    found = _complete_ipv4s(text)
    unique = list(dict.fromkeys(ip for ip, _start, _end in found))
    if len(unique) <= 1:
        return unique
    ports = list(_VISIO_PORTISH_RE.finditer(text or ""))
    drop: set[str] = set()
    for ip, _start, end in found:
        for ip2, start2, _end2 in found:
            if start2 <= end or ip2 == ip:
                continue
            for port in ports:
                if end <= port.start() and port.end() <= start2:
                    drop.add(ip)
                    break
    kept: list[str] = []
    for ip in unique:
        if ip not in drop and ip not in kept:
            kept.append(ip)
    return kept


def assign_visio_ap_ips(
    rows: list[dict],
    *,
    text_key: str = "ap_text",
    name_key: str = "visio_ap_name",
    file_key: str = "source_file",
    progress: str = "02a",
) -> None:
    """Set ``visio_ip`` and ``visio_ip_read`` on each row.

    ``exact`` is one complete address that belongs to this AP alone.
    ``none`` means the shape has no AP address. ``ambiguous`` means the
    label lists more than one AP, or more than one address is left after
    a shared switch address is removed. An ambiguous label is not given an IP.
    """
    prepared: list[tuple[dict, list[str], str]] = []
    owners: dict[tuple[str, str], set[str]] = {}
    for row in rows or []:
        flags = str(row.get("visio_ip_flags") or "")
        tier = str(row.get("ip_pair_tier") or "")
        if tier == "page_review" or "page_review" in flags.casefold():
            row["visio_ip"] = ""
            row["visio_ip_read"] = "none"
            continue
        if str(row.get("visio_ip") or "").strip():
            if not str(row.get("visio_ip_read") or "").strip():
                row["visio_ip_read"] = "exact"
            if str(row.get("visio_ip_read") or "") == "exact":
                continue
        if str(row.get("visio_ip_read") or "") == "exact" and str(row.get("visio_ip") or ""):
            continue
        text = str(row.get(text_key) or "")
        name = str(row.get(name_key) or row.get("ap_name") or "")
        ids = {
            match.group(0).upper().replace("-", "")
            for match in _VISIO_AP_ID_RE.finditer(text)
        }
        if len(ids) > 1:
            prepared.append((row, [], "ambiguous"))
            continue
        ips = _ap_ips_on_one_label(text)
        prepared.append((row, ips, ""))
        file_key_value = str(row.get(file_key) or "")
        owner = name or f"#{id(row)}"
        for ip in ips:
            owners.setdefault((file_key_value, ip), set()).add(owner)
    total = len(prepared)
    if progress == "05":
        print(
            f"05 IP label: {total} of {len(rows or [])} rows still need an address. "
            "The rest already have one.",
            flush=True,
        )
    for n, (row, ips, flag) in enumerate(prepared, 1):
        if progress != "05" and total and (n == 1 or n % 50 == 0 or n == total):
            print(f"02a IP assign: label IP {n}/{total}", flush=True)
        if flag == "ambiguous":
            row["visio_ip"] = ""
            row["visio_ip_read"] = "ambiguous"
            continue
        file_key_value = str(row.get(file_key) or "")
        unique = [ip for ip in ips if len(owners.get((file_key_value, ip), ())) == 1]
        if len(unique) == 1:
            row["visio_ip"] = unique[0]
            row["visio_ip_read"] = "exact"
            row.setdefault("visio_ip_from", "ap_text")
        elif len(unique) > 1:
            row["visio_ip"] = ""
            row["visio_ip_read"] = "ambiguous"
        elif len(ips) == 1 and _row_label_owns_single_ip(row, text, ips[0]):
            row["visio_ip"] = ips[0]
            row["visio_ip_read"] = "exact"
            row.setdefault("visio_ip_from", "ap_text")
        else:
            row["visio_ip"] = ""
            row["visio_ip_read"] = "none"


def is_lifecycle_tainted(tags: str = "", name: str = "", extra: str = "") -> bool:
    """True when DNAC Tags / name / notes mark the AP as decom or under maintenance.

    Used to demote a source when another clean source also matches (~4/5), and to
    prefer the clean controller when DNAC and NCE disagree.
    """
    blob = " ".join(
        clean(str(part or "")) for part in (tags, name, extra) if clean(str(part or ""))
    )
    if not blob:
        return False
    low = blob.casefold()
    if "under maintenance" in low or "under_maintenance" in low:
        return True
    if re.search(r"(?i)\bdecom(?:mission(?:ed)?)?\b", low):
        return True
    if re.search(r"(?i)\(\s*decom", low) or re.search(r"(?i)\(\s*old\s*\)", low):
        return True
    if re.search(r"(?i)\(\s*discom", low):
        return True
    if re.search(r"(?i)\bdiscom(?:mission(?:ed)?)?\b", low):
        return True
    return False


def visio_composite_stack_label_trusted(
    text: str,
    ap_name: str,
    port: str,
    visio_ip: str,
    pair_method: str,
) -> bool:
    """True when one AP shape text carries switch/port, AP path, and a single client IP.

    Used for MK-style stack lines (e.g. ``SW MU1/0/3 …/AP1 10.x``) — name, port, and IP
    are already co-located; no separate geometry check is required for glue trust.
    """
    method = (pair_method or "").strip().lower()
    if method != "same_label" and not method.startswith("same_label"):
        return False
    blob = clean(text or "")
    if not blob or not clean(port or ""):
        return False
    ips = _ap_ips_on_one_label(blob)
    if len(ips) != 1:
        return False
    ip = ips[0]
    if clean(visio_ip or "") and ip != clean(visio_ip or ""):
        return False
    name = clean(ap_name or "")
    if name and name not in blob and normalize_name(name) not in normalize_name(blob):
        return False
    port_key = re.sub(r"\s+", "", port or "").upper()
    compact = re.sub(r"\s+", "", blob).upper()
    if port_key and port_key not in compact:
        return False
    stub = {"ap_name": name, "text": blob}
    return _row_label_owns_single_ip(stub, blob, ip)


def visio_pair_detect_only(
    pair_method: str = "",
    port_linkage_tier: str = "",
    pair_confidence: str = "",
) -> bool:
    """True when Visio switch/port text is informational only (no auto Visio writes)."""
    method = (pair_method or "").strip().lower()
    tier = (port_linkage_tier or "").strip().lower()
    conf = (pair_confidence or "").strip().lower()
    if method in {"loose_harvest", "readiness_3of4", "soft_port_link"} or method.startswith(
        ("readiness_3of4", "soft_port")
    ):
        return True
    if "loose_harvest" in method:
        return True
    if tier in {"loose_drawn", "soft_3of4", "soft_port_link", "soft_promoted"}:
        return True
    if conf == "loose":
        return True
    return False


def visio_port_linkage_tier(pair_method: str) -> str:
    """Port geometry strength for name↔port ownership.

    ``certified`` = same label or 1×1 dotted/frame box (auto-edit safe).
    ``high`` = multi-AP box column/match/order or connector (detect, corroborate).
    ``weak`` = nearest_location / loose_harvest / readiness_3of4 / empty.
    """
    method = (pair_method or "").strip().lower()
    if not method:
        return "none"
    if visio_pair_detect_only(method, "", ""):
        return "weak"
    if method == "same_label" or method.startswith("same_label") or "1x1" in method:
        return "certified"
    # nearest_location and *_nearest_in_box are detect-only (not auto-edit safe).
    if "nearest" in method:
        return "weak"
    if "_order" in method:
        return "weak"
    return "high"


def visio_link_auto_edit_ok(
    pair_method: str,
    port_linkage_tier: str = "",
    pair_confidence: str = "",
) -> bool:
    """True when name↔port geometry is strong enough for auto Visio text write.

    Certified (same_label / 1×1) and strong multi-AP column/match/connector are OK.
    Zip-order pairs and any ``nearest*`` method stay detect-only (no auto IP/port
    rewrite, and the follow-up report must not close them as Finished).
    """
    if visio_pair_detect_only(pair_method, port_linkage_tier, pair_confidence):
        return False
    method = (pair_method or "").strip().lower()
    if not method:
        return False
    if "_order" in method or "nearest" in method:
        return False
    tier = visio_port_linkage_tier(method)
    return tier in {"certified", "high"}


def visio_ip_geom_grade(
    pair_method: str,
    visio_ip_read: str,
    visio_ip: str = "",
    visio_ip_from: str = "",
) -> str:
    """Geometry-only IP ownership grade (before catalog corroboration).

    Detected exact IPs stay visible. Only ``certified`` / ``high`` / ``weak``
    describe how strongly the IP is tied to this AP's port pairing.
    """
    if str(visio_ip_read or "").strip() != "exact" or not str(visio_ip or "").strip():
        return "none"
    from_src = str(visio_ip_from or "").strip().lower()
    tier = visio_port_linkage_tier(pair_method)
    if from_src in {"dotted_box", "ap_text"}:
        return tier if tier in {"certified", "high", "weak"} else ("certified" if from_src == "ap_text" else "high")
    if from_src == "glue_reglue":
        return "weak"
    if tier in {"certified", "high", "weak"}:
        return tier
    return "none"


def grade_visio_ip_for_edit(
    *,
    pair_method: str = "",
    visio_ip: str = "",
    visio_ip_read: str = "",
    trusted_ip: str = "",
    visio_ip_from: str = "",
    other_trusted_by_ip: dict[str, str] | None = None,
) -> tuple[str, bool]:
    """Return ``(visio_ip_grade, auto_edit_ok)`` for IP compare / Visio write.

    Coherent ownership rule:
    - If name↔IP was **not** paired (``visio_ip_read`` is not ``exact``), grade
      is ``none`` and ``auto_edit_ok`` is False — do not claim or rewrite IP.
    - If name↔IP **was** paired (``exact``), geometry still gates the write:
      certified / strong column-match may auto-edit; ``*_order`` and
      ``nearest_location`` are detect-only.

    Informational grades when paired:
    - ``certified`` — 1×1 / same_label port geometry
    - ``corroborated`` — weaker geometry, Visio IP already equals trusted
    - ``high`` / ``weak`` — paired via that port geometry
    - ``split`` — Visio IP equals another AP's trusted address
    """
    geom = visio_ip_geom_grade(pair_method, visio_ip_read, visio_ip, visio_ip_from)
    vip = canonical_visio_ip(visio_ip)
    tip = normalize_ip(trusted_ip)
    if geom == "none":
        return "none", False
    auto_ok = visio_link_auto_edit_ok(pair_method)
    if geom == "certified":
        return "certified", auto_ok
    if tip and vip and tip == vip:
        return "corroborated", auto_ok
    if tip and vip and tip != vip:
        others = other_trusted_by_ip or {}
        if others.get(vip):
            return "split", auto_ok
        return geom if geom in {"high", "weak"} else "high", auto_ok
    return geom if geom in {"high", "weak", "certified"} else "high", auto_ok


def apply_visio_ip_geom_grades(rows: list[dict]) -> None:
    """Stamp ``visio_ip_geom`` on extract / Links rows (no catalog yet)."""
    for row in rows or []:
        grade = visio_ip_geom_grade(
            str(row.get("pair_method") or ""),
            str(row.get("visio_ip_read") or ""),
            str(row.get("visio_ip") or ""),
            str(row.get("visio_ip_from") or ""),
        )
        row["visio_ip_geom"] = grade
        row["port_linkage_tier"] = visio_port_linkage_tier(str(row.get("pair_method") or ""))


def visio_ip_auto_ok_flag(value) -> bool:
    """Parse yes/true/1 from Excel or in-memory bool."""
    if value is True:
        return True
    if value is False or value is None:
        return False
    return str(value).strip().lower() in {"1", "true", "yes", "y"}


def vendors_confirmed(ap_vendor: str, sw_vendor: str, topo: str = "") -> bool:
    """True when AP vendor and switch vendor are both known and same-family.

    That is the only case where controller source-rank (Cisco→DNAC, Huawei→NCE)
    is allowed to beat a conflicting reachability status.
    """
    topo = (topo or topology_class(ap_vendor, sw_vendor)).strip().lower()
    return topo in {"same_cisco", "same_huawei"}


def classify_reach_state(status: str) -> str:
    """Return 'up', 'down', or 'unknown' for a controller/LLDP status string."""
    text = clean(status)
    if not text:
        return "unknown"
    low = text.lower()
    if low in {"no such information", "n/a", "na", "--", "none", "null"}:
        return "unknown"
    if re.match(
        r"^(reachable|up|online|normal|managed|connected)$",
        low,
    ):
        return "up"
    if re.match(
        r"^(unreachable|down|offline|dead|non[- ]?registered|not\s*reachable|"
        r"unmanaged)$",
        low,
    ):
        return "down"
    if "unreach" in low or any(w in low for w in ("down", "offline", "dead")):
        return "down"
    if "regist" in low and ("non" in low or "not" in low):
        return "down"
    if "reach" in low or low in {"normal", "up", "online"}:
        return "up"
    return "unknown"


def status_split_sides(dnac_status: str, nce_status: str) -> tuple[str, str] | None:
    """Return (up side, down side) when DNAC and NCE disagree.

    Sides are ``DNAC`` and ``NCE``. Non-registered counts as down.
    Returns None when either status is missing or they are not up-versus-down.
    """
    dnac_kind = classify_reach_state(dnac_status)
    nce_kind = classify_reach_state(nce_status)
    if dnac_kind == "up" and nce_kind == "down":
        return "DNAC", "NCE"
    if nce_kind == "up" and dnac_kind == "down":
        return "NCE", "DNAC"
    return None


def pick_controller_reachability(
    *,
    dnac_status: str = "",
    nce_status: str = "",
    lldp_status: str = "",
    in_dnac: bool = False,
    in_nce: bool = False,
    in_lldp: bool = False,
    ap_vendor: str = "",
    sw_vendor: str = "",
    topology: str = "",
    dnac_tainted: bool = False,
    nce_tainted: bool = False,
) -> tuple[str, str, bool]:
    """Choose catalog reachability text + source.

    Rules
    -----
    - **Cross-vendor** (Cisco AP↔Huawei switch or reverse): prefer **LLDP** for
      alive/dead when the AP appears in LLDP (wire/neighbor truth). Controllers
      are fallback only if there is no LLDP row.
    - **Same-vendor**: DNAC/NCE above LLDP.
      - Both DNAC+NCE: status-first (alive beats unreachable).
      - Single controller + confirmed same_cisco/same_huawei: source-first.
    - When both controllers are present and exactly one is lifecycle-tainted
      (Under Maintenance / decom / …), drop the tainted side before picking.
    - Same-vendor LLDP is last resort only when no controller status exists.

    Returns (status_text, status_source, status_valid).
    """
    topo = (topology or topology_class(ap_vendor, sw_vendor)).strip().lower()
    ap = (ap_vendor or "").strip().title()
    controllers: list[tuple[str, str, str]] = []
    if in_dnac and clean(dnac_status):
        controllers.append(("DNAC", clean(dnac_status), classify_reach_state(dnac_status)))
    if in_nce and clean(nce_status):
        controllers.append(("NCE", clean(nce_status), classify_reach_state(nce_status)))

    def _valid(state: str) -> bool:
        return state == "up"

    # Cross-vendor: LLDP neighbor presence is the alive/dead signal for the map.
    if topo.startswith("cross_") and in_lldp:
        text = clean(lldp_status) or "Up"
        state = classify_reach_state(text)
        if state == "unknown":
            # Presence in LLDP neighbors ⇒ treated as up on the wire.
            text, state = "Up", "up"
        return text, "LLDP", _valid(state)

    # Both controllers present → never treat vendor as 100% certain; status-first.
    dual_controllers = bool(in_dnac and in_nce)

    # Exactly one controller is Under Maintenance / decom → prefer the clean side.
    if dual_controllers and bool(dnac_tainted) != bool(nce_tainted):
        cleaned = [
            row
            for row in controllers
            if not (
                (row[0] == "DNAC" and dnac_tainted)
                or (row[0] == "NCE" and nce_tainted)
            )
        ]
        if cleaned:
            controllers = cleaned

    # Confirmed same-vendor path → source-first (old method), only when a single
    # controller owns the AP (not DNAC+NCE together).
    if (
        not dual_controllers
        and vendors_confirmed(ap, sw_vendor, topo)
        and controllers
    ):
        prefer = "DNAC" if topo == "same_cisco" or ap == "Cisco" else "NCE"
        for src, text, state in controllers:
            if src == prefer:
                return text, src, _valid(state)
        # Preferred controller missing status — fall through to status-first.

    if controllers:
        ups = [(s, t, st) for s, t, st in controllers if st == "up"]
        downs = [(s, t, st) for s, t, st in controllers if st == "down"]
        unknowns = [(s, t, st) for s, t, st in controllers if st == "unknown"]

        def _rank(src: str) -> int:
            # Among same state: vendor hint, then DNAC, then NCE.
            if ap == "Cisco" and src == "DNAC":
                return 0
            if ap == "Huawei" and src == "NCE":
                return 0
            return 1 if src == "DNAC" else 2

        if ups:
            ups.sort(key=lambda x: _rank(x[0]))
            src, text, state = ups[0]
            return text, src, True
        if downs:
            downs.sort(key=lambda x: _rank(x[0]))
            src, text, state = downs[0]
            return text, src, False
        if unknowns:
            unknowns.sort(key=lambda x: _rank(x[0]))
            src, text, state = unknowns[0]
            return text, src, False

    # No controller status (or cross with no LLDP fell through) — LLDP last resort.
    if in_lldp and clean(lldp_status):
        text = clean(lldp_status)
        state = classify_reach_state(text)
        # Same-vendor last resort: show LLDP but do not mark status_valid unless up
        # and there was truly no controller row (already the case here).
        return text, "LLDP", _valid(state) if topo.startswith("cross_") else False
    return "", "", False


# ---------------------------------------------------------------------------
# DNAC CDP
# ---------------------------------------------------------------------------

def parse_dnac_cdp(raw: str) -> list[dict]:
    text = clean(raw)
    if not text or text.upper() in {"NA", "N/A", "--", "NONE", "NULL"}:
        return []
    entries = []
    for match in CDP_ENTRY_RE.finditer(text):
        switch = clean(match.group("switch"))
        port = clean(match.group("port"))
        reasons = []
        valid = True
        if is_ap_own_port(port):
            valid = False
            reasons.append("port is AP own interface (Gi0 / GigabitEthernet0)")
        if looks_like_ap_neighbor_host(switch):
            valid = False
            reasons.append("neighbor hostname looks like an AP, not a switch")
        entries.append(
            {
                "switch": switch,
                "port": port,
                "raw": match.group(0),
                "valid": valid,
                "invalid_reason": "; ".join(reasons),
                "switch_key": normalize_switch_key(switch),
                "port_key": normalize_port_key(port),
            }
        )
    if not entries and text:
        entries.append(
            {
                "switch": text,
                "port": "",
                "raw": text,
                "valid": False,
                "invalid_reason": "unparsed CDP string",
                "switch_key": normalize_switch_key(text),
                "port_key": "",
            }
        )
    return entries


def cdp_uplinks_agree(valids: list[dict]) -> bool:
    if not valids:
        return False
    ports = {e.get("port_key") or "" for e in valids}
    ports.discard("")
    if len(ports) != 1:
        return False
    keys = [e.get("switch_key") or "" for e in valids]
    if any(not k for k in keys):
        return False
    for i, ki in enumerate(keys):
        for kj in keys[i + 1 :]:
            if not switches_same_chassis(ki, kj):
                return False
    return True


def judge_cdp(raw: str) -> dict:
    """Trust CDP when valid_count==total (>=1) and all agree on one uplink.

    Individual neighbor invalid if AP hostname or Gi0 / GigabitEthernet0.
    Multi-neighbor lists are OK when every entry is valid and they agree.
    """
    entries = parse_dnac_cdp(raw)
    total = len(entries)
    valids = [e for e in entries if e.get("valid")]
    valid_n = len(valids)
    raw_join = "; ".join(e.get("raw") or "" for e in entries)

    if total == 0:
        return {
            "cdp_class": "BAD_0",
            "cdp_good": False,
            "switch": "",
            "port": "",
            "raw": clean(raw),
            "total": 0,
            "valid_count": 0,
            "note": "no CDP neighbor",
        }
    if valid_n != total:
        reasons = [
            e["invalid_reason"]
            for e in entries
            if not e.get("valid") and e.get("invalid_reason")
        ]
        note = f"CDP valid_count ({valid_n}) != total ({total}); list not trusted"
        if reasons:
            note += " [" + "; ".join(dict.fromkeys(reasons)) + "]"
        return {
            "cdp_class": "BAD_valid_ne_total",
            "cdp_good": False,
            "switch": "",
            "port": "",
            "raw": raw_join or clean(raw),
            "total": total,
            "valid_count": valid_n,
            "note": note,
        }
    if not cdp_uplinks_agree(valids):
        return {
            "cdp_class": "BAD_valids_disagree",
            "cdp_good": False,
            "switch": "",
            "port": "",
            "raw": raw_join or clean(raw),
            "total": total,
            "valid_count": valid_n,
            "note": (
                f"CDP has {total} valid neighbors but they disagree on "
                "switch/port; not trusted"
            ),
        }
    best = max(valids, key=lambda e: len(e.get("switch") or ""))
    cls = "GOOD_exactly_1" if total == 1 else f"GOOD_all_{total}_valid_agree"
    return {
        "cdp_class": cls,
        "cdp_good": True,
        "switch": best.get("switch") or "",
        "port": best.get("port") or "",
        "raw": best.get("raw") or raw_join,
        "total": total,
        "valid_count": valid_n,
        "note": (
            "exactly 1 valid CDP neighbor"
            if total == 1
            else f"all {total} CDP neighbors valid and agree on switch+port"
        ),
    }


def pick_best_cdp(entries: list[dict]) -> dict:
    empty = {
        "switch": "",
        "port": "",
        "raw": "",
        "valid": False,
        "invalid_reason": "no CDP neighbor",
    }
    if not entries:
        return empty
    total = len(entries)
    valids = [e for e in entries if e.get("valid")]
    valid_n = len(valids)
    raw_join = "; ".join(e.get("raw") or "" for e in entries)
    if valid_n != total:
        reasons = []
        for e in entries:
            if not e.get("valid") and e.get("invalid_reason"):
                reasons.append(e["invalid_reason"])
        reason = (
            f"CDP valid_count ({valid_n}) != total_count ({total}); list not trusted"
        )
        if reasons:
            reason += " [" + "; ".join(dict.fromkeys(reasons)) + "]"
        return {
            "switch": "",
            "port": "",
            "raw": raw_join,
            "valid": False,
            "invalid_reason": reason,
        }
    if not cdp_uplinks_agree(valids):
        return {
            "switch": "",
            "port": "",
            "raw": raw_join,
            "valid": False,
            "invalid_reason": (
                f"CDP has {total} valid neighbors but they disagree on "
                "switch/port; list not trusted"
            ),
        }
    best = max(valids, key=lambda e: len(e.get("switch") or ""))
    return {
        "switch": best.get("switch") or "",
        "port": best.get("port") or "",
        "raw": best.get("raw") or "",
        "valid": True,
        "invalid_reason": "",
    }


# ---------------------------------------------------------------------------
# AP name elements / hard + soft pairing
# ---------------------------------------------------------------------------

def _norm_token(text: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "", (text or "").upper())


def _site_key(site: str) -> str:
    key = _norm_token(site)
    return SITE_ALIASES.get(key, key)


def _split_ap_tail(segment: str) -> tuple[str, str]:
    seg = (segment or "").strip()
    match = re.match(r"(?i)^AP[_\s-]*(\d+)\s*[-_]?\s*(.*)$", seg)
    if match:
        return match.group(1), match.group(2).strip("-_")
    match = re.match(r"(?i)^AP[_\s-]*(.+)$", seg)
    if match:
        return "", match.group(1).strip("-_")
    match = re.match(r"(?i)^(\d+)\s*[-_]?\s*(.*)$", seg)
    if match:
        return match.group(1), match.group(2).strip("-_")
    return "", seg.strip("-_")


def canonicalize_ap_name(name: str) -> str:
    text = display_name(name)
    match = CANON_SLASH_RE.match(text)
    if match:
        site, floor, closet, rack, ap_tail = match.groups()
        return f"{site}/{floor.upper()}/{closet}-{rack.upper()}/{ap_tail}"
    return text


def parse_ap_elements(name: str) -> dict[str, str]:
    empty = {"site": "", "floor": "", "closet": "", "ap_num": "", "desc": ""}
    text = canonicalize_ap_name(name)
    if not text:
        return empty

    slash_parts = [part for part in re.split(r"[/]+", text) if part]
    site = floor = closet = ap_num = desc = ""

    if len(slash_parts) >= 4:
        site, floor, closet = slash_parts[0], slash_parts[1], slash_parts[2]
        ap_num, desc = _split_ap_tail(slash_parts[3])
    elif len(slash_parts) == 3:
        site, floor = slash_parts[0], slash_parts[1]
        third = slash_parts[2]
        if re.search(r"(?i)AP", third):
            glued = re.match(r"(?i)^(.+?)[-_]?(AP.*)$", third)
            if glued and not re.match(r"(?i)^AP", third):
                closet = glued.group(1)
                ap_num, desc = _split_ap_tail(glued.group(2))
            else:
                ap_num, desc = _split_ap_tail(third)
        else:
            closet = third
    elif len(slash_parts) == 2:
        left, right = slash_parts[0], slash_parts[1]
        ap_num, desc = _split_ap_tail(right)
        bits = re.split(r"[_]+", left)
        if len(bits) >= 3:
            site, floor, closet = bits[0], bits[1], "_".join(bits[2:])
        elif len(bits) == 2:
            site, floor = bits[0], bits[1]
        else:
            bits = re.split(r"[-]+", left)
            if len(bits) >= 3:
                site, floor, closet = bits[0], bits[1], "-".join(bits[2:])
            else:
                site = left
    else:
        raw = slash_parts[0]
        match = re.search(r"(?i)(?:^|[_\-\s])(AP[_\s-]*\d+.*|AP[_\s-].+)$", raw)
        if match:
            tail = match.group(1)
            left = raw[: match.start(1)].strip("_- ")
            ap_num, desc = _split_ap_tail(tail)
            bits = re.split(r"[_]+", left)
            if len(bits) >= 3:
                site, floor, closet = bits[0], bits[1], "_".join(bits[2:])
            elif len(bits) == 2:
                site, floor = bits[0], bits[1]
            else:
                bits = re.split(r"[-]+", left)
                if len(bits) >= 3:
                    site, floor, closet = bits[0], bits[1], "-".join(bits[2:])
                else:
                    site = left
        else:
            site = raw

    return {
        "site": site,
        "floor": floor,
        "closet": closet,
        "ap_num": str(ap_num),
        "desc": desc,
    }


def _ap_num_equal(left: str, right: str) -> bool:
    if not left or not right:
        return False
    return left.lstrip("0") == right.lstrip("0") or left == right


def name_matches_through_ap_index(left: str, right: str) -> bool:
    """Site, floor, closet, and AP number match. Only the text after APn differs.

    ``BPS-MGT/2F/TE-R2/AP2-Mgt_Conf2`` and ``BPS-MGT/2F/TE-R2/AP2-2`` match
    through AP2. The description after that index is the part still to edit.
    """
    a = parse_ap_elements(left)
    b = parse_ap_elements(right)
    if not (a["ap_num"] and b["ap_num"] and _ap_num_equal(a["ap_num"], b["ap_num"])):
        return False
    if not (_site_key(a["site"]) and _site_key(a["site"]) == _site_key(b["site"])):
        return False
    for field in ("floor", "closet"):
        if not (_norm_token(a[field]) and _norm_token(a[field]) == _norm_token(b[field])):
            return False
    return _norm_token(a["desc"]) != _norm_token(b["desc"])


def compare_ap_elements(left: str, right: str) -> tuple[int, int, dict[str, bool | str], bool]:
    left_parts = parse_ap_elements(left)
    right_parts = parse_ap_elements(right)
    matched = 0
    considered = 0
    detail: dict[str, bool | str] = {}
    site_alias_only = False

    for field in ("site", "floor", "closet", "ap_num", "desc"):
        lv = left_parts[field]
        rv = right_parts[field]
        if field == "ap_num":
            if not lv and not rv:
                detail[field] = "skip"
                continue
            considered += 1
            ok = _ap_num_equal(lv, rv)
        else:
            if not _norm_token(lv) and not _norm_token(rv):
                detail[field] = "skip"
                continue
            considered += 1
            if field == "site":
                ok = bool(_site_key(lv)) and _site_key(lv) == _site_key(rv)
                if ok and _norm_token(lv) != _norm_token(rv):
                    site_alias_only = True
            else:
                ok = bool(_norm_token(lv)) and _norm_token(lv) == _norm_token(rv)
        detail[field] = ok
        if ok:
            matched += 1

    return matched, considered, detail, site_alias_only


def ap_similarity(left: str, right: str) -> float:
    a = normalize_name(left)
    b = normalize_name(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    matched, considered, _detail, site_alias_only = compare_ap_elements(left, right)
    if considered >= 5 and matched >= 4:
        if matched >= 5:
            return PAIR_SITE_ALIAS_SCORE if site_alias_only else 1.0
        return PAIR_LIKELY_SCORE
    if considered < 5 and considered >= 3 and matched == considered:
        return PAIR_SITE_ALIAS_SCORE if site_alias_only else 1.0
    return 0.0


def _is_real_floor(floor: str) -> bool:
    return bool(floor and FLOOR_TOKEN_RE.match(floor.strip()))


def floor_compatible(left: str, right: str) -> bool:
    if _is_real_floor(left) and _is_real_floor(right):
        return _norm_token(left) == _norm_token(right)
    return True


def site_family_match(site_a: str, site_b: str) -> tuple[bool, str]:
    if not site_a or not site_b:
        return False, ""
    if _site_key(site_a) and _site_key(site_a) == _site_key(site_b):
        if _norm_token(site_a) != _norm_token(site_b):
            return True, "alias"
        return True, "exact"
    na, nb = _norm_token(site_a), _norm_token(site_b)
    if not na or not nb:
        return False, ""
    ratio = SequenceMatcher(None, na, nb).ratio()
    if ratio >= SITE_SIMILAR_MIN:
        return True, "similar"
    pa = re.split(r"[-_]", site_a.upper())[0]
    pb = re.split(r"[-_]", site_b.upper())[0]
    if len(pa) >= 3 and pa == pb:
        return True, "prefix"
    ta = re.split(r"[-_]", site_a.upper())
    tb = re.split(r"[-_]", site_b.upper())
    if len(ta) >= 2 and len(tb) >= 2 and ta[-1] == tb[-1] and len(ta[-1]) >= 2:
        head_ratio = SequenceMatcher(None, ta[0], tb[0]).ratio()
        if head_ratio >= 0.5:
            return True, "suffix_family"
    return False, ""


def closet_family_match(closet_a: str, closet_b: str) -> tuple[bool, str]:
    if not closet_a or not closet_b:
        return False, ""
    if _norm_token(closet_a) == _norm_token(closet_b):
        return True, "exact"

    def family(closet: str) -> str:
        text = closet.upper().replace("_", "-")
        m2 = re.match(r"^(.+?)[-_]?R\d+$", text.replace("/", "-"))
        if m2:
            return _norm_token(m2.group(1))
        match = re.match(r"^([A-Z]*\d*[A-Z]*?)(?:-?R\d+)?$", _norm_token(closet))
        if match:
            return match.group(1)
        return _norm_token(closet)

    fa, fb = family(closet_a), family(closet_b)
    if fa and fa == fb and len(fa) >= 2:
        return True, "family"
    return False, ""


def _desc_core(desc: str) -> str:
    text = _norm_token(desc)
    if not text:
        return ""
    for weak in DESC_WEAK_PREFIXES:
        if text.startswith(weak) and len(text) > len(weak) + 2:
            text = text[len(weak) :]
            break
    return text


def desc_related(desc_a: str, desc_b: str) -> tuple[bool, str]:
    a, b = _norm_token(desc_a), _norm_token(desc_b)
    if not a or not b:
        return False, ""
    if a == b:
        return True, "exact"
    if min(len(a), len(b)) >= DESC_PREFIX_MIN and (a.startswith(b) or b.startswith(a)):
        return True, "prefix"
    ca, cb = _desc_core(desc_a), _desc_core(desc_b)
    if ca and cb and ca == cb:
        return True, "exact"
    if ca and cb and min(len(ca), len(cb)) >= DESC_PREFIX_MIN and (
        ca.startswith(cb) or cb.startswith(ca)
    ):
        return True, "prefix"
    if ca and cb and SequenceMatcher(None, ca, cb).ratio() >= DESC_SIMILAR_MIN:
        return True, "similar"
    if ca and cb:
        common = 0
        for left_ch, right_ch in zip(ca, cb):
            if left_ch != right_ch:
                break
            common += 1
        if common >= DESC_PREFIX_MIN:
            return True, "token"
    return False, ""


def evaluate_soft_match(dnac_name: str, visio_name: str) -> dict | None:
    # Soft is for near-misses below the hard-pair bar (0.99). Yellow 4/5 (0.95)
    # must be eligible for soft Path A now that hard-pair requires ≥0.99.
    if ap_similarity(dnac_name, visio_name) >= 0.99:
        return None
    d_parts = parse_ap_elements(dnac_name)
    v_parts = parse_ap_elements(visio_name)
    if not floor_compatible(d_parts["floor"], v_parts["floor"]):
        return None
    site_ok, site_how = site_family_match(d_parts["site"], v_parts["site"])
    if not site_ok:
        return None
    ap_ok = bool(
        d_parts["ap_num"]
        and v_parts["ap_num"]
        and _ap_num_equal(d_parts["ap_num"], v_parts["ap_num"])
    )
    if not ap_ok:
        return None
    closet_ok, closet_how = closet_family_match(d_parts["closet"], v_parts["closet"])
    desc_ok, desc_how = desc_related(d_parts["desc"], v_parts["desc"])
    if not (
        closet_ok
        or (desc_ok and desc_how in {"exact", "prefix", "similar", "token"})
    ):
        return None
    score = SOFT_PATH_A_SCORE
    if desc_ok:
        score += 0.01
    if closet_how == "exact":
        score += 0.005
    return {
        "path": "A",
        "score": score,
        "site_how": site_how,
        "closet_how": closet_how or "",
        "desc_how": desc_how or "",
        "ap_ok": ap_ok,
        "d_parts": d_parts,
        "v_parts": v_parts,
    }


def _ap_numbers_agree(visio_ap: str, dnac_ap: str) -> bool:
    _matched, _considered, detail, _alias = compare_ap_elements(dnac_ap, visio_ap)
    ap_field = detail.get("ap_num")
    return ap_field is True or ap_field == "skip"


def recommend_visio_ap_name(paired: bool, visio_ap: str, dnac_ap: str) -> str:
    if not paired or not dnac_ap:
        return ""
    if normalize_name(visio_ap) == normalize_name(dnac_ap):
        return ""
    if not _ap_numbers_agree(visio_ap, dnac_ap):
        return ""
    return f"{REC_AP_PREFIX}{dnac_ap}"


def recommend_visio_port(
    paired: bool,
    port_status: str,
    dnac_port: str,
    visio_port: str,
    visio_ap: str = "",
    dnac_ap: str = "",
) -> str:
    if not paired:
        return ""
    if visio_ap and dnac_ap and not _ap_numbers_agree(visio_ap, dnac_ap):
        return ""
    if port_status == "exact":
        return ""
    if not dnac_port:
        return ""
    suggested = to_visio_port_style(dnac_port)
    if not suggested:
        return ""
    if port_status == "Visio missing":
        return f"{REC_PORT_ADD_PREFIX}{suggested}"
    if port_status == "DNAC missing":
        return ""
    if visio_port and suggested == to_visio_port_style(visio_port):
        return ""
    return f"{REC_PORT_UPDATE_PREFIX}{suggested}"
