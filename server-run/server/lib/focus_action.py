# -*- coding: utf-8 -*-
"""One-line Focus action column for 05_1 (inventory vs Visio emphasis)."""

from __future__ import annotations

import re

_DEFAULT = "--"

_NS_SHARED_IP_LIVE = "Same IP, different AP — likely live / keep"
_NS_SHARED_IP_OBSOLETE = "Same IP, different AP — likely obsolete / retire"
_NS_SHARED_IP_CONFIRM = "Same IP, different AP — confirm which name is live on-site"
_NS_SAME_HOSTNAME_KEEP = "Same hostname, different IP — keep Visio on this row"

_CODE_DELETE_OLD_DNAC = "Needs a person — delete the old Cisco AP in DNAC"
_CODE_WEAK_LINK = "Needs a person — verify Visio name↔port link"
_CODE_REVIEW_AUTO_PORT = "Needs a person — review auto port edit (uncertain Visio link)"
_CODE_REVIEW_AUTO_SOFT = "Needs a person — review auto soft-pair edit"
_CODE_SAME_SOURCE_DUP = "Needs a person — same name repeated in one source"
_CODE_IDENTITY_SPLIT = "Needs a person — same name, different IP/MAC"
_CODE_SAME_IP_REPLACE = "Needs a person — possible replacement, same IP"
_CODE_ADD = "Needs a person — add this AP to Visio"
_CODE_UNREACHABLE = "Needs a person — AP is unreachable"
_CODE_REACH_SPLIT = "Needs a person — one source up, one source down"
_CODE_LLDP = "Needs a person — no DNAC/LLDP neighbor"
_CODE_VISIO_ONLY = "Needs a person — on Visio only"
_CODE_PORT_RANGE = "Needs a person — Visio port is a range for several APs"
_CODE_SOURCE_CONFLICT = "Needs a person — DNAC/LLDP/NCE disagree on uplink"
_CODE_MAC_CONFLICT = "Needs a person — wire MAC differs from controller"
_CODE_STATUS_CHANGED = "Needs a person — controller status changed since last snapshot"


def _s(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _where_parts(row: dict) -> set[str]:
    return {p.strip() for p in _s(row.get("Where this AP is")).split(",") if p.strip()}


def _has_code(row: dict, code: str) -> bool:
    return code in (row.get("_issue_codes") or [])


def _delete_source_from_potential(row: dict) -> str:
    pd = _s(row.get("Potential delete in"))
    m = re.search(r"\((\w+)\)", pd)
    if m:
        return m.group(1).upper()
    parts = _where_parts(row)
    for src in ("DNAC", "NCE", "LLDP"):
        if src in parts and "Visio" not in parts:
            return src
        if src in parts and len(parts) == 1:
            return src
    if "DNAC" in parts and "NCE" not in parts:
        return "DNAC"
    if "NCE" in parts and "DNAC" not in parts:
        return "NCE"
    if "DNAC" in parts:
        return "DNAC"
    if "NCE" in parts:
        return "NCE"
    return ""


def _delete_phrase(row: dict) -> str:
    pd = _s(row.get("Potential delete in"))
    src = _delete_source_from_potential(row)
    if pd.startswith("After reconcile") and src:
        return (
            f"After controllers agree: delete or decom this AP record in {src}"
        )
    if pd.startswith("Review") and src:
        return f"Review then delete or decom this AP record in {src}"
    if pd.startswith("Yes") and src:
        return f"Delete or decom this AP record in {src} (after on-site confirm)"
    if src:
        return f"Delete or decom this AP record in {src}"
    return "Delete or decom duplicate controller record (confirm on-site)"


def focus_action_for_row(row: dict) -> str:
    """Short imperative for the new column; '--' when nothing specific."""
    ns = _s(row.get("Next step"))
    pd = _s(row.get("Potential delete in"))
    needs = bool(row.get("_needs"))
    codes = row.get("_issue_codes") or []

    if _has_code(row, _CODE_REVIEW_AUTO_PORT) or _has_code(row, _CODE_REVIEW_AUTO_SOFT):
        return "On Visio: re-check AP name, interface port, and IP linkage"
    if ns == "Review auto-updated":
        return "On Visio: re-check AP name, interface port, and IP linkage"

    if not needs:
        return _DEFAULT

    if ns == _NS_SHARED_IP_OBSOLETE or (
        _has_code(row, _CODE_SAME_IP_REPLACE) and ns == _NS_SHARED_IP_OBSOLETE
    ):
        return _delete_phrase(row)

    if ns == _NS_SHARED_IP_LIVE:
        return (
            "Keep Visio on this row; delete or decom the obsolete "
            "sibling AP record in controller"
        )

    if ns == _NS_SHARED_IP_CONFIRM:
        return "Confirm live vs obsolete, then delete or decom the dead AP in controller"

    if ns == _NS_SAME_HOSTNAME_KEEP:
        if pd:
            return _delete_phrase(row)
        return "Retire stale same-hostname AP record on the other IP (controller)"

    if _has_code(row, _CODE_DELETE_OLD_DNAC) or "Cisco→Huawei" in ns:
        return "Delete old Cisco AP record in DNAC"

    if (
        "Same name, different IP/MAC" in ns
        or _has_code(row, _CODE_SAME_SOURCE_DUP)
        or _has_code(row, _CODE_IDENTITY_SPLIT)
    ):
        if "Visio" in _where_parts(row):
            if pd:
                return _delete_phrase(row)
            src = _delete_source_from_potential(row) or "controller"
            return f"Keep Visio on this row; delete or decom duplicate in {src}"
        if pd:
            return _delete_phrase(row)

    if _has_code(row, _CODE_WEAK_LINK) or ns == "Verify Visio name↔port link":
        return "On Visio: confirm AP name matches this interface port (and IP)"

    if _has_code(row, _CODE_ADD) or ns == "Add this AP on Visio":
        return "On Visio: add AP text (name, port, IP from this row)"

    if _has_code(row, _CODE_VISIO_ONLY) or ns == "Visio-only AP":
        return "Add AP in DNAC/NCE/LLDP, or remove Visio shape if decom"

    if (
        _has_code(row, _CODE_UNREACHABLE)
        or "Unreachable AP" in ns
        or ns == "AP not up — check controller before adding"
    ):
        return "On Visio: mark unreachable/decom or remove shape if retired"

    if _has_code(row, _CODE_STATUS_CHANGED) or _s(row.get("Status change detail")):
        try:
            from status_timeline import focus_action_for_status_change

            bit = focus_action_for_status_change(row)
            if bit:
                return bit
        except Exception:
            pass
        return "Confirm controller status change on-site; reconcile DNAC/NCE/LLDP before close"

    if _has_code(row, _CODE_REACH_SPLIT) or "status contradicts" in ns.casefold():
        return "Reconcile DNAC vs NCE reachability before delete or Visio close"

    if _has_code(row, _CODE_SOURCE_CONFLICT):
        return "Pick correct uplink source on-site before changing Visio"

    if _has_code(row, _CODE_MAC_CONFLICT):
        return "Confirm physical AP on-site; fix MAC in controller or Visio"

    if _has_code(row, _CODE_LLDP) or ns == "Check CDP/LLDP neighbor":
        return "Enable LLDP/CDP neighbor or type interface port on Visio"

    if ns == "Fix Visio port to match DNAC":
        return "On Visio: set interface port to match controller"
    if ns == "Fix Visio IP to trusted":
        return "On Visio: set AP IP to trusted source"
    if ns == "Type interface port on Visio":
        return "On Visio: type interface port from controller"
    if _has_code(row, _CODE_PORT_RANGE) or "1 text box more than 1 AP" in ns:
        return "On Visio: split shared port range — one port per AP"

    if pd.startswith(("Yes", "Review", "After reconcile")):
        return _delete_phrase(row)

    if "Potential delete" in ns or "duplicate" in ns.casefold():
        return _delete_phrase(row)

    if ns.startswith("None —"):
        return _DEFAULT

    if needs and ns and ns != "Needs a person — see What to do":
        return "See What to do column"

    return _DEFAULT


def apply_focus_action(rows: list[dict]) -> None:
    for row in rows:
        row["Focus action"] = focus_action_for_row(row)
