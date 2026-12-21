# -*- coding: utf-8 -*-
"""05: reconcile 03 visio fix flags with 04 edits and post-edit Visio inventory."""

from __future__ import annotations

import sys
from pathlib import Path

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import clean, display_name, normalize_ip, normalize_name, normalize_port  # noqa: E402


def _c(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _yes(value) -> bool:
    return _c(value).lower() in {"yes", "y", "1", "true"}


def _find_edit(edits: dict, *names: str) -> dict:
    for name in names:
        key = _c(name).casefold()
        if key and key in edits:
            return edits[key]
    return {}


def _post_visio_row(by_name: dict[str, dict], name: str) -> dict | None:
    key = normalize_name(name)
    if not key:
        return None
    return by_name.get(key.casefold())


def build_03_04_fixup_audit(
    align_rows: list[dict],
    edits: dict,
    modified_actions: list[dict],
    not_modified_actions: list[dict],
    post_visio_rows: list[dict],
) -> tuple[list[dict], dict]:
    """Rows where 03 flagged a Visio fix, cross-checked with 04 log and CDN Visio."""
    post_by: dict[str, dict] = {}
    for row in post_visio_rows or []:
        for key in (
            row.get("ap_name"),
            row.get("visio_ap_name"),
        ):
            nk = normalize_name(_c(key))
            if nk:
                post_by.setdefault(nk.casefold(), row)

    mod_keys = {
        normalize_name(_c(r.get("dnac_ap_name"))).casefold()
        for r in modified_actions or []
        if _c(r.get("dnac_ap_name"))
    }
    nm_keys = {
        normalize_name(_c(r.get("dnac_ap_name"))).casefold()
        for r in not_modified_actions or []
        if _c(r.get("dnac_ap_name"))
    }

    out: list[dict] = []
    counts = {
        "flagged_03": 0,
        "all_resolved": 0,
        "partial": 0,
        "not_attempted": 0,
        "still_open": 0,
    }

    for row in align_rows or []:
        if not _yes(row.get("visio_fix_ready")):
            continue
        counts["flagged_03"] += 1
        dnac = _c(row.get("dnac_ap_name"))
        visio = display_name(_c(row.get("visio_ap_name")))
        types = {t.strip() for t in _c(row.get("visio_problem_types")).split(",") if t.strip()}
        edit = _find_edit(edits, dnac, visio)
        key = normalize_name(dnac).casefold()
        post = _post_visio_row(post_by, visio or dnac)

        field_out: dict[str, str] = {}
        open_types: list[str] = []

        def check_field(
            kind: str,
            *,
            fix_val: str,
            post_key: str,
            persisted_key: str,
            attempted_key: str,
        ) -> None:
            fix_v = _c(fix_val)
            post_v = _c((post or {}).get(post_key) or (post or {}).get("port"))
            if kind == "ap_port":
                post_v = normalize_port(post_v) if post_v else ""
                fix_v = normalize_port(fix_v) if fix_v else fix_v
            if kind == "ap_ip":
                post_v = normalize_ip(post_v) if post_v else ""
                fix_v = normalize_ip(fix_v) if fix_v else fix_v
            if kind == "ap_name":
                post_v = normalize_name(post_v) if post_v else ""
                fix_v = normalize_name(fix_v) if fix_v else fix_v

            persisted = edit.get(persisted_key)
            attempted = _c(edit.get(attempted_key))
            if persisted is True or (fix_v and post_v and fix_v == post_v):
                field_out[kind] = "resolved"
            elif persisted is False:
                field_out[kind] = "edit_not_kept"
                open_types.append(kind)
            elif key in mod_keys:
                field_out[kind] = "attempted"
                if fix_v and post_v and fix_v != post_v:
                    open_types.append(kind)
            elif key in nm_keys or attempted:
                field_out[kind] = "skipped_or_blocked"
                open_types.append(kind)
            else:
                field_out[kind] = "not_attempted"
                open_types.append(kind)

        if "ap_name" in types:
            check_field(
                "ap_name",
                fix_val=row.get("visio_fix_ap_name") or dnac,
                post_key="ap_name",
                persisted_key="name_persisted",
                attempted_key="name_attempted",
            )
        if "path_separators" in types:
            check_field(
                "path_separators",
                fix_val=row.get("visio_fix_ap_name") or dnac,
                post_key="ap_name",
                persisted_key="name_persisted",
                attempted_key="name_attempted",
            )
        if "ap_ip" in types:
            check_field(
                "ap_ip",
                fix_val=row.get("visio_fix_ip") or row.get("trusted_ip"),
                post_key="visio_ip",
                persisted_key="ip_persisted",
                attempted_key="ip_attempted",
            )
        if "ap_port" in types:
            check_field(
                "ap_port",
                fix_val=row.get("visio_fix_port") or row.get("dnac_port"),
                post_key="port",
                persisted_key="port_persisted",
                attempted_key="port_attempted",
            )

        resolved_types = [t for t in sorted(types) if field_out.get(t) == "resolved"]
        still_types = [t for t in sorted(types) if t in open_types]

        mismatch_bits: list[str] = []
        if "ap_name" in types or "path_separators" in types:
            tgt = normalize_name(_c(row.get("visio_fix_ap_name")) or dnac)
            got = normalize_name(_c((post or {}).get("ap_name")))
            mismatch_bits.append(f"name:{'ok' if tgt and got == tgt else 'open'}")
        if "ap_ip" in types:
            tgt = normalize_ip(_c(row.get("visio_fix_ip")) or _c(row.get("trusted_ip")))
            got = normalize_ip(_c((post or {}).get("visio_ip")))
            mismatch_bits.append(f"ip:{'ok' if tgt and got == tgt else 'open'}")
        if "ap_port" in types:
            tgt = normalize_port(_c(row.get("visio_fix_port")) or _c(row.get("dnac_port")))
            got = normalize_port(_c((post or {}).get("port")))
            mismatch_bits.append(f"port:{'ok' if tgt and got == tgt else 'open'}")

        attempted_bits = []
        if edit.get("name_attempted") or edit.get("name_persisted") is not None:
            attempted_bits.append("name")
        if edit.get("ip_attempted") or edit.get("ip_persisted") is not None:
            attempted_bits.append("ip")
        if edit.get("port_attempted") or edit.get("port_persisted") is not None:
            attempted_bits.append("port")

        if not open_types:
            summary = "all_resolved"
            counts["all_resolved"] += 1
        elif all(field_out.get(t) == "not_attempted" for t in types if t in field_out):
            summary = "not_attempted"
            counts["not_attempted"] += 1
        elif open_types:
            summary = "still_open" if any(
                field_out.get(t) in {"edit_not_kept", "skipped_or_blocked", "attempted"}
                for t in open_types
            ) else "partial"
            if summary == "partial":
                counts["partial"] += 1
            else:
                counts["still_open"] += 1
        else:
            summary = "partial"
            counts["partial"] += 1

        out.append(
            {
                "dnac_ap_name": dnac,
                "visio_ap_name": visio,
                "bucket": _c(row.get("bucket")),
                "visio_problem_types": ",".join(sorted(types)),
                "visio_fix_ap_name": _c(row.get("visio_fix_ap_name")),
                "visio_fix_ip": _c(row.get("visio_fix_ip")),
                "visio_fix_port": _c(row.get("visio_fix_port")),
                "04_name_persisted": edit.get("name_persisted", ""),
                "04_ip_persisted": edit.get("ip_persisted", ""),
                "04_port_persisted": edit.get("port_persisted", ""),
                "04_attempted": ",".join(attempted_bits),
                "post_visio_name": _c((post or {}).get("ap_name")),
                "post_visio_ip": _c((post or {}).get("visio_ip")),
                "post_visio_port": _c((post or {}).get("port")),
                "types_resolved": ",".join(resolved_types),
                "types_still_open": ",".join(still_types),
                "post_vs_03_targets": "; ".join(mismatch_bits),
                "field_status": "; ".join(f"{k}={v}" for k, v in sorted(field_out.items())),
                "outcome": summary,
            }
        )

    return out, counts