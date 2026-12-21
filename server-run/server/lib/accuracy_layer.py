# -*- coding: utf-8 -*-
"""Accuracy metadata for 05_1 follow-up reports (Test sandbox only).

Adds per-row:
  - Problems detected — compact multi-tag list derived from issue codes + row signals
  - Confidence — tiered judgement on whether Finished / Next step is safe to trust
  - Source snapshot — one-line fact block from DNAC/NCE/LLDP/Visio columns

Optional ACCURACY_STRICT (env on 05_1_report_Test.py) uses strict_reopen_reasons()
to reopen a small set of Finished rows that look closed but still need eyes.
"""

from __future__ import annotations

import re
from typing import Callable

_FINISHED_PREFIX = "Finished"
_NEEDS_PREFIX = "Needs a person"


def _s(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def code_needs_person(code: str) -> bool:
    text = _s(code)
    if not text:
        return False
    if text.startswith(_FINISHED_PREFIX):
        return False
    if text.startswith("Confirmed by MAC"):
        return False
    if text.startswith("IP —"):
        return False
    return text.startswith(_NEEDS_PREFIX) or text in {
        "IP — update did not stay on Visio",
    }


def _problem_label_from_code(code: str) -> str:
    text = _s(code)
    if not text or text.startswith(_FINISHED_PREFIX):
        return ""
    if text.startswith("Confirmed by MAC"):
        return "MAC verified"
    if "—" in text:
        return text.split("—", 1)[1].strip()
    return text


_EXTRA_PROBLEM_SIGNALS: tuple[tuple[str, str], ...] = (
    ("Status change detail", "Controller status changed since snapshot"),
    ("Diff vs previous", "Report changed vs baseline"),
    ("Change vs prior 05_1", "Changed since last 05_1 run"),
    ("Neighbor discovery scope", "CDP/LLDP scope"),
    ("Controller status conflict", "Controller status contradicts"),
    ("Shared IP with", "Shared IP group"),
    ("Twin conflict", "Twin / duplicate hostname"),
    ("Same name elsewhere", "Same hostname elsewhere"),
)


def problems_detected(row: dict) -> str:
    tags: list[str] = []
    seen: set[str] = set()
    for code in row.get("_issue_codes") or []:
        label = _problem_label_from_code(_s(code))
        if label and label not in seen:
            seen.add(label)
            tags.append(label)
    for col, label in _EXTRA_PROBLEM_SIGNALS:
        val = _s(row.get(col))
        if not val:
            continue
        if col in {"Diff vs previous", "Change vs prior 05_1"} and val in {
            "Changed",
            "No change",
            "",
            "--",
        }:
            continue
        if col == "Change vs prior 05_1" and val.startswith("New row"):
            label = "New since last 05_1 run"
        elif col == "Change vs prior 05_1":
            label = "Updated vs last 05_1 run"
        elif col == "Diff vs previous" and val == "Contradiction":
            label = "Contradiction vs prior report"
        elif col == "Diff vs previous" and val == "Changed":
            label = "Changed vs prior 05_1"
        elif col == "Diff vs previous":
            label = f"Report diff ({val})"
        if label not in seen:
            seen.add(label)
            tags.append(label)
    pair_method = _s(row.get("_pair_method"))
    review_tag = _s(row.get("_review_tag"))
    if review_tag == "review_port_swap" or _s(row.get("_swap")) == "yes":
        if "Possible port swap on drawing" not in seen:
            tags.append("Possible port swap on drawing")
    if review_tag == "review_soft_path_a" or _s(row.get("_soft")) == "yes":
        if "Soft-rule pairing" not in seen:
            tags.append("Soft-rule pairing")
    if (
        pair_method
        and (
            review_tag == "review_weak_link"
            or "nearest" in pair_method.casefold()
            or "order" in pair_method.casefold()
            or "weak" in pair_method.casefold()
        )
        and "Weak Visio name↔port link" not in seen
    ):
        tags.append("Weak Visio name↔port link")
    pd = _s(row.get("Potential delete in"))
    if pd.startswith(("Yes", "Review", "After reconcile")):
        key = f"Inventory delete ({pd.split('(')[0].strip()})"
        if key not in seen:
            tags.append(key)
    return "; ".join(tags)


def _where_sources(row: dict) -> set[str]:
    raw = _s(row.get("Where this AP is"))
    if not raw:
        return set()
    parts = re.split(r"[,/+|]", raw)
    out: set[str] = set()
    for p in parts:
        t = p.strip()
        if t in {"DNAC", "NCE", "LLDP", "Visio"}:
            out.add(t)
    return out


def _controller_is_up(status: str) -> bool:
    folded = _s(status).casefold()
    return any(
        token in folded
        for token in ("reachable", "up", "online", "normal", "managed", "connected")
    )


def _part(label: str, value: str, extra: str = "") -> str:
    value = _s(value)
    if not value:
        return ""
    bit = f"{label}={value}"
    if extra:
        bit += f" ({extra})"
    return bit


def source_snapshot(row: dict) -> str:
    bits: list[str] = []
    for part in (
        _part("DNAC", row.get("DNAC IP"), _s(row.get("Status from")) if "DNAC" in _s(row.get("Status from")) else ""),
        _part("NCE", row.get("NCE IP")),
        _part("LLDP", row.get("LLDP IP")),
        _part(
            "Visio",
            _s(row.get("Visio name after") or row.get("Visio name before")),
            _s(row.get("Interface port after") or row.get("Interface port before")),
        ),
        _part(
            "Trusted",
            row.get("Trusted IP"),
            _s(row.get("Trusted IP from")),
        ),
    ):
        if part:
            bits.append(part)
    ctrl = _s(row.get("Controller status"))
    if ctrl:
        bits.append(f"ctrl={ctrl}")
    ip_split = _s(row.get("_ip_source_split"))
    if ip_split:
        bits.append(f"ip_split={ip_split}")
    return " | ".join(bits)


def compute_confidence(
    row: dict,
    *,
    link_auto_ok: Callable[[str], bool],
) -> str:
    """Honest tier — does not mean field values are wrong on-site."""
    if row.get("_needs"):
        codes = row.get("_issue_codes") or []
        if any("verify Visio name↔port link" in _s(c) for c in codes):
            return "Low — weak Visio link (confirm drawing)"
        if any(code_needs_person(c) for c in codes):
            if _s(row.get("Controller status conflict")):
                return "Low — open follow-up (controller contradicts)"
            return "Low — open follow-up"
        return "Medium — flagged for person"

    status = _s(row.get("Status"))
    if not status.startswith(_FINISHED_PREFIX):
        return "Low — not finished"

    if _s(row.get("Controller status conflict")):
        return "Low — controller contradiction on sheet"

    diff_prev = _s(row.get("Diff vs previous"))
    if diff_prev == "Contradiction":
        return "Low — contradicts prior report"
    if diff_prev in {"Substantive", "Changed"}:
        return "Medium — changed vs prior 05_1 report"

    pair_method = _s(row.get("_pair_method"))
    weak_link = bool(pair_method) and not link_auto_ok(pair_method)
    review_tag = _s(row.get("_review_tag"))
    soft = review_tag == "review_soft_path_a" or _s(row.get("_soft")) == "yes"
    swap = review_tag == "review_port_swap" or _s(row.get("_swap")) == "yes"

    sources = _where_sources(row)
    controller_sources = sources - {"Visio"}
    multi = len(controller_sources) >= 2

    if _s(row.get("Shared IP with")):
        if weak_link or soft:
            return "Medium — shared IP + weak or soft link"
        return "Medium — shared IP (confirm live vs obsolete)"

    if weak_link or soft or swap:
        return "Low — weak/soft link (invariant missed — re-run report)"

    if _s(row.get("_ip_source_split")):
        return "Medium — live sources disagree on IP (trusted picked one)"

    pd = _s(row.get("Potential delete in"))
    if pd:
        return "Medium — inventory retire suggested"

    if len(sources) <= 1 and "Visio" in sources:
        return "Medium — Visio-only row (no controller cross-check)"

    if len(sources) == 1 and controller_sources:
        only = next(iter(controller_sources))
        return f"Medium — single controller ({only}) only"

    mixed_exports = _s(row.get("Mixed export sources")) == "Yes"
    if mixed_exports and multi:
        return "Medium — mixed export ages (confirm neighbors)"

    if multi and _controller_is_up(_s(row.get("Controller status"))):
        return "High — finished, multi-source, reachable"

    if multi:
        return "Medium — multi-source but status not clearly up"

    return "High — finished"


def strict_reopen_reasons(
    row: dict,
    *,
    link_auto_ok: Callable[[str], bool],
    finished_statuses: frozenset[str],
) -> list[str]:
    """Extra Finished rows to reopen when ACCURACY_STRICT is on (weak link is default in 05_1)."""
    if row.get("_needs"):
        return []
    status = _s(row.get("Status"))
    if status not in finished_statuses:
        return []

    reasons: list[str] = []
    review_tag = _s(row.get("_review_tag"))
    if review_tag == "review_port_swap" or _s(row.get("_swap")) == "yes":
        reasons.append("possible_port_swap_finished")

    if review_tag == "review_soft_path_a" or _s(row.get("_soft")) == "yes":
        reasons.append("soft_pairing_finished")

    pd = _s(row.get("Potential delete in"))
    if pd.startswith("Yes"):
        reasons.append("potential_delete_yes_while_finished")

    if _s(row.get("Shared IP with")) and _s(row.get("Same name elsewhere")):
        reasons.append("shared_ip_and_same_hostname_finished")

    if _s(row.get("Mixed export sources")) == "Yes":
        sf = _s(row.get("Status from")).upper()
        if "LLDP" in sf and ("DNAC" in sf or "NCE" in sf):
            reasons.append("mixed_export_ages_finished")

    return reasons


def enrich_row(
    row: dict,
    *,
    link_auto_ok: Callable[[str], bool],
) -> None:
    row["Problems detected"] = problems_detected(row)
    row["Confidence"] = compute_confidence(row, link_auto_ok=link_auto_ok)
    row["Source snapshot"] = source_snapshot(row)


def enrich_all_rows(
    rows: list[dict],
    *,
    link_auto_ok: Callable[[str], bool],
) -> None:
    for row in rows:
        enrich_row(row, link_auto_ok=link_auto_ok)


def summarize(rows: list[dict]) -> dict:
    by_confidence: dict[str, int] = {}
    strict_finished_candidates = 0
    for row in rows:
        conf = _s(row.get("Confidence")) or "(blank)"
        by_confidence[conf] = by_confidence.get(conf, 0) + 1
        if _s(row.get("Status")).startswith(_FINISHED_PREFIX) and row.get(
            "_accuracy_strict_would_reopen"
        ):
            strict_finished_candidates += 1
    return {
        "row_count": len(rows),
        "by_confidence": dict(sorted(by_confidence.items())),
        "strict_reopen_marked": strict_finished_candidates,
    }


def mark_strict_candidates(
    rows: list[dict],
    *,
    link_auto_ok: Callable[[str], bool],
    finished_statuses: frozenset[str],
) -> None:
    for row in rows:
        row["_accuracy_strict_would_reopen"] = bool(
            strict_reopen_reasons(
                row, link_auto_ok=link_auto_ok, finished_statuses=finished_statuses
            )
        )