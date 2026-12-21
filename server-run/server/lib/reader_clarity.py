# -*- coding: utf-8 -*-
"""Reader-facing accuracy layer for 05_1 (verdict, guide lookup, twin hints).

Follow-up code mirrors **Status** when Status is a full guide line
(``Needs a person — …``, ``Finished — …``, or ``IP — …``); use either column
for **Next step guide** lookup.
"""

from __future__ import annotations

_FINISHED = "Finished"
_NEEDS = "Needs a person"
_STATUS_GENERIC = frozenset({"Needs a person", "Needs a person — see What to do"})

_MIXED_EXPORT_NOTE = (
    "DNAC/NCE and LLDP in this run are from different export days "
    "(see Controller snapshot date). Confirm the uplink neighbor on site or "
    "refresh LLDP for the same day — not because Visio is wrong by default."
)
NS_ADD_MIXED_EXPORT = "Add on Visio — confirm neighbor (mixed export ages)"
_ADD_PLAIN_NEXT_STEP = frozenset({"Add this AP on Visio"})
_VERIFY_MEDIUM_NOTE = (
    "Status looks closed, but Confidence is not High — read Problems detected "
    "and confirm on Visio/controllers before you treat this AP as done."
)
_VERIFY_LOW_NOTE = (
    "Do not treat this row as closed without review — see Confidence and Problems detected."
)
_GUIDE_HINT = (
    "Next step guide: match **Follow-up code** when filled; otherwise use **Status**."
)


def _s(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _sources_from_status_from(row: dict) -> set[str]:
    out: set[str] = set()
    raw = _s(row.get("Status from")).upper()
    for token in ("DNAC", "NCE", "LLDP"):
        if token in raw:
            out.add(token)
    return out


def _row_unreachable(row: dict) -> bool:
    folded = _s(row.get("Controller status")).casefold()
    if not folded:
        return False
    if "reachable" in folded and "unreachable" not in folded:
        return False
    return any(
        t in folded
        for t in ("unreachable", "down", "offline", "decom", "non-registered")
    )


def follow_up_code(row: dict) -> str:
    """Guide lookup key — mirrors **Status** when it is a full code line."""
    status = _s(row.get("Status"))
    if status.startswith("Finished —") or status.startswith("Needs a person —"):
        return status
    if status.startswith("IP —"):
        return status
    if status in _STATUS_GENERIC or not status:
        for code in row.get("_issue_codes") or []:
            c = _s(code)
            if c.startswith("Needs a person —") or c.startswith("Finished —"):
                return c
            if c.startswith("IP —"):
                return c
    return ""


def twin_action(row: dict) -> str:
    """One line for duplicate / shared-IP twins (clarity on Human follow-up)."""
    twin = _s(row.get("Twin hint"))
    shared = _s(row.get("Shared IP with"))
    codes = {_s(c) for c in (row.get("_issue_codes") or [])}
    if "Needs a person — same name repeated in one source" in codes or (
        twin and "same name" in twin.casefold()
    ):
        return "Twin — keep the live row (Visio/LLDP); retire duplicate in controller"
    if shared or "Needs a person — possible replacement, same IP" in codes:
        return "Twin — confirm which AP is live on-site before closing"
    if twin:
        return "Twin — read Twin hint; do not close until siblings reconciled"
    return ""


def compute_work_verdict(row: dict) -> str:
    diff = _s(row.get("Diff vs previous"))
    if diff in {"Contradiction", "Substantive", "Changed"}:
        if diff == "Contradiction":
            return (
                "Do not trust — contradicts prior report"
                if row.get("_needs")
                else "Verify only — contradicts prior report"
            )
        if row.get("_needs"):
            return "Do not trust — changed vs prior 05_1 report"
    if row.get("_weak_pairing_finished"):
        return "Verify only — check Visio link (Potential wrong pairing)"

    conf = _s(row.get("Confidence"))
    needs = bool(row.get("_needs"))
    status = _s(row.get("Status"))

    if needs:
        if _s(row.get("Controller status conflict")):
            return "Open — blocked (controller conflict)"
        if _row_unreachable(row):
            return "Open — blocked (unreachable / down)"
        return "Open — must verify"

    if status == "Finished — Visio text updated":
        if conf.startswith("Low"):
            return "Verify only — low confidence (after edit)"
        if conf.startswith("Medium"):
            return "Verify only — medium confidence (after edit)"
        return "Closed — after Visio edit"

    if status == "Finished — Visio already matched":
        if conf.startswith("Low"):
            return "Verify only — low confidence"
        if conf.startswith("Medium"):
            return "Verify only — medium confidence"
        return "Closed — no action"

    if status.startswith(_FINISHED):
        return "Verify only — finished (unusual subtype)"

    if status.startswith(_NEEDS):
        return "Open — must verify"

    return "Review — check Status column"


def _prepend_read_this_first(row: dict, text: str) -> None:
    if not text:
        return
    cur = _s(row.get("Read this first"))
    if text.casefold() in cur.casefold():
        return
    row["Read this first"] = f"{text}\n{cur}".strip() if cur else text


def _row_mixed_export_lldp_controller(row: dict) -> bool:
    if _s(row.get("Mixed export sources")) != "Yes":
        return False
    sources = _sources_from_status_from(row)
    if "LLDP" not in sources:
        return False
    return bool(sources & {"DNAC", "NCE"})


def apply_add_mixed_export_next_step(row: dict) -> None:
    """Richer Next step when the AP is missing on Visio but the run has mixed-age exports."""
    if _s(row.get("Next step")) not in _ADD_PLAIN_NEXT_STEP:
        return
    if not _row_mixed_export_lldp_controller(row):
        return
    row["Next step"] = NS_ADD_MIXED_EXPORT


def apply_mixed_export_clarity(row: dict) -> None:
    if not _row_mixed_export_lldp_controller(row):
        return
    _prepend_read_this_first(row, _MIXED_EXPORT_NOTE)


def apply_what_to_do_template(row: dict) -> None:
    if not row.get("_needs"):
        return
    what = _s(row.get("What to do"))
    if any(marker in what for marker in ("On Visio:", "In controller:", "On site:")):
        return
    focus = _s(row.get("Focus action"))
    if focus and focus != "--":
        visio_line = f"On Visio: {focus}"
    else:
        visio_line = (
            "On Visio: Open the page/file listed; confirm name, port, and IP on the shape."
        )
    controller = (
        "In controller: Align DNAC/NCE/LLDP if status, IP, MAC, or neighbor disagrees."
    )
    on_site = "On site: Confirm the AP is live before you close this row."
    body = "\n".join((visio_line, controller, on_site))
    row["What to do"] = f"{body}\n{what}".strip() if what else body
    row["What the person should do"] = row["What to do"]


def apply_confidence_read_this_first(row: dict) -> None:
    if row.get("_needs"):
        return
    if not _s(row.get("Status")).startswith(_FINISHED):
        return
    conf = _s(row.get("Confidence"))
    if conf.startswith("Low"):
        _prepend_read_this_first(row, _VERIFY_LOW_NOTE)
    elif conf.startswith("Medium"):
        _prepend_read_this_first(row, _VERIFY_MEDIUM_NOTE)


def apply_guide_lookup_hint(row: dict) -> None:
    if not row.get("_needs"):
        return
    if _s(row.get("Follow-up code")):
        return
    status = _s(row.get("Status"))
    if status.startswith("Needs a person —") or status.startswith("Finished —"):
        return
    _prepend_read_this_first(row, _GUIDE_HINT)


def enrich_row_verdict_fields(row: dict) -> None:
    apply_add_mixed_export_next_step(row)
    row["Follow-up code"] = follow_up_code(row)
    row["Twin action"] = twin_action(row)
    row["Work verdict"] = compute_work_verdict(row)
    apply_mixed_export_clarity(row)
    apply_confidence_read_this_first(row)
    apply_what_to_do_template(row)
    apply_guide_lookup_hint(row)


def enrich_all_rows(rows: list[dict]) -> None:
    for row in rows:
        enrich_row_verdict_fields(row)


def summarize_verdicts(rows: list[dict]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for row in rows:
        v = _s(row.get("Work verdict")) or "(blank)"
        counts[v] = counts.get(v, 0) + 1
    return counts