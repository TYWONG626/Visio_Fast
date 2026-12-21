# -*- coding: utf-8 -*-
"""DNAC / NCE / LLDP lifecycle tags for step 03 rows (aligned with step 05 wording)."""

from __future__ import annotations

import re
import sys
from pathlib import Path

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import clean, is_lifecycle_tainted  # noqa: E402


def _c(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _yes(value) -> bool:
    return _c(value).lower() in {"yes", "y", "1", "true"}


def split_controller_tag_tokens(raw: str) -> list[str]:
    if not raw:
        return []
    return [p.strip() for p in re.split(r"[,;|]+", raw) if p.strip()]


def _tag_token_key(token: str) -> str:
    return _c(token).casefold()


def _tag_token_display(token: str) -> str:
    key = _tag_token_key(token)
    if re.search(r"(?i)\bdecom(?:mission(?:ed)?)?\b", key):
        return "decom"
    if "under maintenance" in key or "under_maintenance" in key:
        return "under maintenance"
    if re.search(r"(?i)\btest(?:ing)?\b", key):
        return "test"
    return _c(token)


def _nce_inferred_tag_tokens(ap_name: str) -> list[str]:
    name = _c(ap_name)
    if not name:
        return []
    low = name.casefold()
    tokens: list[str] = []
    if "under maintenance" in low or "under_maintenance" in low:
        tokens.append("under maintenance")
    if re.search(r"(?i)\bdecom(?:mission(?:ed)?)?\b|\(\s*decom|\(\s*old\s*\)|discom", low):
        tokens.append("decom")
    if re.search(r"(?i)\btest(?:ing)?\b", low):
        tokens.append("test")
    if not tokens and is_lifecycle_tainted("", name):
        tokens.append("decom")
    dedup: dict[str, str] = {}
    for t in tokens:
        dedup[_tag_token_key(t)] = _tag_token_display(t)
    return list(dedup.values())


def _present_sources(row: dict) -> set[str]:
    out: set[str] = set()
    if _yes(row.get("in_DNAC")):
        out.add("DNAC")
    if _yes(row.get("in_NCE")):
        out.add("NCE")
    if _yes(row.get("in_LLDP")):
        out.add("LLDP")
    if not out:
        slug = _c(row.get("ap_sources"))
        for part in re.split(r"[+,|/\s]+", slug):
            p = part.strip().upper()
            if p in {"DNAC", "NCE", "LLDP"}:
                out.add(p)
    return out


def nce_tags_for_row(row: dict) -> str:
    """Raw NCE tag string for Excel, or inferred lifecycle tokens when NCE is tainted."""
    raw = _c(row.get("NCE_tags"))
    if raw:
        return raw
    name = _c(row.get("dnac_ap_name") or row.get("ap_name"))
    if _yes(row.get("NCE_lifecycle_tainted")):
        return "; ".join(_nce_inferred_tag_tokens(name))
    if _yes(row.get("in_NCE")) and is_lifecycle_tainted("", name):
        return "; ".join(_nce_inferred_tag_tokens(name))
    return ""


def format_controller_tags(row: dict) -> str:
    """Human line: ``under maintenance (DNAC)`` or ``decom (DNAC, NCE)``."""
    sources = _present_sources(row)
    if not sources:
        return ""
    name = _c(row.get("dnac_ap_name") or row.get("ap_name"))
    grouped: dict[str, tuple[str, set[str]]] = {}

    def add(tag: str, source: str) -> None:
        tok = _c(tag)
        if not tok or source not in sources:
            return
        key = _tag_token_key(tok)
        disp = _tag_token_display(tok)
        entry = grouped.get(key)
        if entry is None:
            grouped[key] = (disp, {source})
        else:
            entry[1].add(source)

    if "DNAC" in sources:
        for tok in split_controller_tag_tokens(_c(row.get("DNAC_tags"))):
            add(tok, "DNAC")
    if "NCE" in sources:
        for tok in split_controller_tag_tokens(_c(row.get("NCE_tags"))):
            add(tok, "NCE")
        nce_line = nce_tags_for_row(row)
        if not _c(row.get("NCE_tags")):
            for tok in split_controller_tag_tokens(nce_line.replace(";", ",")):
                add(tok, "NCE")
    # LLDP has no tag export today — leave LLDP_tags empty until catalog carries them.

    if not grouped:
        return ""
    order = sorted(grouped.items(), key=lambda kv: kv[1][0].casefold())
    parts_out: list[str] = []
    for _key, (disp, srcs) in order:
        parts_out.append(f"{disp} ({', '.join(sorted(srcs))})")
    return ", ".join(parts_out)


def enrich_controller_tag_fields(row: dict) -> None:
    row.setdefault("DNAC_tags", "")
    row["NCE_tags"] = nce_tags_for_row(row)
    row.setdefault("LLDP_tags", "")
    row["controller_tags"] = format_controller_tags(row)