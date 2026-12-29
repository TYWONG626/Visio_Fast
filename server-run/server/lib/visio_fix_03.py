# -*- coding: utf-8 -*-
"""Step 03: classify Visio text problems (name, IP, port, path separators).

04_1 applies edits only for rows flagged here (visio_fix_ready=yes) and only
for problem types the user selects on the CLI.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import (  # noqa: E402
    canonical_visio_ip,
    clean,
    display_name,
    name_matches_through_ap_index,
    normalize_ip,
    normalize_name,
    port_drawing_typo_target,
)

_LIB = Path(__file__).resolve().parent
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))

FIX_AP_NAME = "ap_name"
FIX_AP_IP = "ap_ip"
FIX_AP_PORT = "ap_port"
FIX_PATH_SEP = "path_separators"

ALL_FIX_TYPES = (FIX_AP_NAME, FIX_AP_IP, FIX_AP_PORT, FIX_PATH_SEP)

STORY_SKIP_AUTO_FIX = frozenset(
    {
        "Migration (old AP)",
        "Potential migration (old AP)",
        "Migration (both sources offline)",
        "Migration (DNAC old, NCE new)",
        "Dead AP, do not add in Visio",
        "Visio only",
        "Review",
        "Review [both up — same place or IP, not migration]",
        "Review [weak link — AP name, port, IP on drawing]",
    }
)


def _story_blocks_auto_fix(story: str) -> bool:
    story = _c(story)
    if story in STORY_SKIP_AUTO_FIX:
        return True
    return story.startswith("Review [")


def _c(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _yes(value: Any) -> bool:
    return _c(value).lower() in {"yes", "y", "1", "true"}


def glued_label_target(visio_ip: str, trusted_ip: str) -> str:
    """Catalog address when Visio only missed a dot.

    ``10.247.3617.`` is ``10.247.36.17`` when that is the catalog IP.
    A normal four-part address is left alone.
    """
    drawn = _c(visio_ip)
    trusted = normalize_ip(_c(trusted_ip))
    if not drawn or not trusted:
        return ""
    if normalize_ip(drawn) == trusted:
        return ""
    repaired = canonical_visio_ip(drawn)
    if repaired and repaired == trusted:
        return _c(trusted_ip) or repaired
    return ""


def _problem_list(types: set[str]) -> str:
    return ",".join(sorted(types)) if types else ""


def _row_key(row: dict) -> tuple[str, str, str, str]:
    return (
        normalize_name(_c(row.get("dnac_ap_name"))),
        _c(row.get("visio_source_file")).replace("\\", "/").casefold(),
        str(row.get("ap_shape_id") or ""),
        str(row.get("final_row") or ""),
    )


def _is_soft_name_pair(row: dict) -> bool:
    """True for an unpaired catalog row with a soft Path A Visio name hint."""
    if row.get("paired"):
        return False
    hint = row.get("soft_hint")
    if hint is True or _yes(hint):
        return True
    story = _c(row.get("story_bucket") or row.get("bucket")).casefold()
    return "soft name pair" in story


def _plan_soft_name_pair_fix(row: dict, M: Any) -> bool:
    """Plan the Visio text a phase-2 --soft write would apply.

    03 marks the row ready and names the catalog target. Step 04 writes that
    text only when --soft is on. Identity Review and a missing Visio shape
    stay blocked.
    """
    if not _is_soft_name_pair(row):
        return False

    row["visio_problem_types"] = ""
    row["visio_fix_ready"] = "no"
    row["visio_fix_ap_name"] = ""
    row["visio_fix_ip"] = ""
    row["visio_fix_port"] = ""

    visio = display_name(
        _c(row.get("visio_ap_name") or row.get("nearest_visio_ap_name"))
    )
    dnac = display_name(_c(row.get("dnac_ap_name")))
    rec_ap = _c(row.get("recommend_visio_ap_name"))
    rec_port = _c(row.get("recommend_visio_port"))
    port_status = _c(row.get("port_status"))
    dnac_port = _c(row.get("dnac_port"))
    trusted_ip = _c(row.get("trusted_ip"))
    trusted_norm = normalize_ip(trusted_ip)
    visio_ip = _c(row.get("visio_ip"))
    visio_ip_canon = canonical_visio_ip(visio_ip, _c(row.get("visio_ip_canon")))
    ip_read = _c(row.get("visio_ip_read"))

    blocks: list[str] = []
    if _c(row.get("source_conflict")):
        blocks.append("source uplink conflict — no auto Visio write")
    if _c(row.get("mac_conflict")):
        blocks.append("MAC conflict — no auto Visio write")
    identity_mismatch = _c(row.get("source_identity_mismatch"))
    if not identity_mismatch:
        try:
            from story_03 import source_identity_mismatch

            identity_mismatch = source_identity_mismatch(row)
            row["source_identity_mismatch"] = identity_mismatch
        except ImportError:
            identity_mismatch = ""
    if identity_mismatch:
        blocks.append("DNAC/NCE/LLDP identity differs — no auto Visio write")
    if not visio:
        blocks.append("soft name pair has no suggested Visio name")
    if not _c(row.get("visio_source_file") or row.get("source_file")):
        blocks.append("soft name pair has no Visio drawing")

    problems: set[str] = set()
    notes: list[str] = [
        "Soft name pair planned. Phase 2 soft=true writes the recommended Visio text. "
        "Phase 2 soft=false leaves this row for a person."
    ]
    if dnac and visio and normalize_name(dnac) != normalize_name(visio):
        problems.add(FIX_AP_NAME)
        row["visio_fix_ap_name"] = M.extract_recommended_ap(rec_ap) or dnac
        notes.append(
            f"Update Visio AP name to match catalog: {row['visio_fix_ap_name']}"
        )
    if (
        trusted_norm
        and visio_ip_canon
        and visio_ip_canon != trusted_norm
        and (ip_read == "exact" or not ip_read)
    ):
        problems.add(FIX_AP_IP)
        row["visio_fix_ip"] = trusted_ip
        notes.append(f"Update Visio IP to match catalog: {trusted_ip}")
    elif trusted_norm and not visio_ip:
        problems.add(FIX_AP_IP)
        row["visio_fix_ip"] = trusted_ip
        notes.append(f"Write catalog IP on Visio: {trusted_ip}")
    if (
        port_status == "differ"
        and M.is_valid_dnac_port(dnac_port)
        and rec_port.startswith(getattr(M, "REC_PORT_UPDATE_PREFIX", "Update Visio port to: "))
    ):
        problems.add(FIX_AP_PORT)
        prefix = getattr(M, "REC_PORT_UPDATE_PREFIX", "Update Visio port to: ")
        port_val = rec_port.replace(prefix, "", 1).strip()
        row["visio_fix_port"] = port_val or dnac_port
        notes.append(f"Update Visio port to: {row['visio_fix_port']}")

    if problems:
        row["visio_problem_types"] = _problem_list(problems)
    ready = bool(problems) and not blocks
    row["visio_fix_ready"] = "yes" if ready else "no"
    if ready:
        row["visio_fix_note"] = "; ".join(notes)
    else:
        parts = blocks + (notes if problems else ["soft name pair has no Visio text to write"])
        row["visio_fix_note"] = "; ".join(parts)
    return True


def classify_visio_fix_row(row: dict, *, M: Any | None = None) -> None:
    """Set visio_problem_types, visio_fix_* targets, visio_fix_ready on one row."""
    if M is None:
        import modify_logic as M  # noqa: WPS433

    row.setdefault("visio_problem_types", "")
    row.setdefault("visio_fix_ready", "no")
    row.setdefault("visio_fix_ap_name", "")
    row.setdefault("visio_fix_ip", "")
    row.setdefault("visio_fix_port", "")
    row.setdefault("visio_fix_note", "")

    if not row.get("paired"):
        if _plan_soft_name_pair_fix(row, M):
            return
        row["visio_fix_note"] = "not paired to Visio"
        return

    apply_block: list[str] = []

    if _c(row.get("source_conflict")):
        apply_block.append("source uplink conflict — no auto Visio write")
    if _c(row.get("mac_conflict")):
        apply_block.append("MAC conflict — no auto Visio write")
    identity_mismatch = _c(row.get("source_identity_mismatch"))
    if not identity_mismatch:
        try:
            from story_03 import source_identity_mismatch

            identity_mismatch = source_identity_mismatch(row)
            row["source_identity_mismatch"] = identity_mismatch
        except ImportError:
            identity_mismatch = ""
    if identity_mismatch:
        apply_block.append("DNAC/NCE/LLDP identity differs — no auto Visio write")

    story = _c(row.get("story_bucket") or row.get("bucket"))
    if _story_blocks_auto_fix(story):
        apply_block.append(f"story {story} — not in 04 apply set")

    align = _c(row.get("alignment_bucket"))
    enable_lldp = story.startswith("Enable LLDP")
    if align not in {"AUTO_EDIT_READY", "SWITCH_DIFF_REVIEW"}:
        if _c(row.get("story_bucket")) != "Pending to modify in Visio" and not enable_lldp:
            apply_block.append(f"alignment {align or 'REVIEW'} — not auto-edit ready")

    rec_ap = _c(row.get("recommend_visio_ap_name"))
    rec_port = _c(row.get("recommend_visio_port"))
    port_status = _c(row.get("port_status"))
    dnac_port = _c(row.get("dnac_port"))
    visio = display_name(_c(row.get("visio_ap_name")))
    dnac = display_name(_c(row.get("dnac_ap_name")))

    pair_method = _c(row.get("visio_pair_method") or row.get("pair_method"))
    port_link_tier = _c(row.get("port_linkage_tier") or row.get("visio_port_linkage_tier"))
    pair_confidence = _c(row.get("pair_confidence") or row.get("visio_pair_confidence"))
    detect_only = bool(
        M.visio_pair_detect_only(pair_method, port_link_tier, pair_confidence)
        if pair_method and M.visio_pair_detect_only
        else False
    )
    port_link_ok = True
    if M.visio_link_auto_edit_ok and pair_method:
        port_link_ok = bool(
            M.visio_link_auto_edit_ok(pair_method, port_link_tier, pair_confidence)
        )
    if detect_only:
        port_link_ok = False

    label = "\n".join(_c(row.get(k)) for k in ("ap_text", "interface_text", "text"))
    port_range = M.visio_port_range(label) if label.strip() else None
    shared_range = bool(port_range) and len(M.ap_names_in_label(label)) >= 2

    visio_ip = _c(row.get("visio_ip"))
    visio_ip_canon = canonical_visio_ip(visio_ip, _c(row.get("visio_ip_canon")))
    if not visio_ip:
        visio_ip_canon = ""
    ip_read = _c(row.get("visio_ip_read"))
    trusted_ip = _c(row.get("trusted_ip"))
    trusted_norm = normalize_ip(trusted_ip)

    ip_auto_ok = False
    if M.visio_ip_auto_ok_flag is not None and row.get("visio_ip_auto_ok") not in (None, ""):
        ip_auto_ok = M.visio_ip_auto_ok_flag(row.get("visio_ip_auto_ok"))
    elif M.grade_visio_ip_for_edit is not None:
        _grade, ip_auto_ok = M.grade_visio_ip_for_edit(
            pair_method=pair_method,
            visio_ip=visio_ip_canon or visio_ip,
            visio_ip_read=ip_read,
            trusted_ip=trusted_ip,
            visio_ip_from=_c(row.get("visio_ip_from")),
        )
    else:
        ip_auto_ok = ip_read == "exact" and bool(visio_ip_canon or visio_ip)

    if (
        not ip_auto_ok
        and port_status == "exact"
        and M.is_valid_dnac_port(dnac_port)
        and ip_read == "exact"
        and visio_ip_canon
        and trusted_norm
        and visio_ip_canon != trusted_norm
        and not shared_range
    ):
        ip_auto_ok = True

    if _c(row.get("visio_ip_conflict")).lower() in {"yes", "y", "1", "true"}:
        ip_auto_ok = True

    problems: set[str] = set()
    notes: list[str] = []

    # Path separators only (_ vs /) with same normalized path
    if (
        dnac
        and visio
        and normalize_name(dnac) == normalize_name(visio)
        and dnac != visio
        and not detect_only
    ):
        problems.add(FIX_PATH_SEP)
        row["visio_fix_ap_name"] = dnac

    # Same place through the AP number, plus the same IP and port, is enough
    # to rewrite the trailing description. Weak drawing geometry does not block it.
    stem_name = bool(
        port_status == "exact"
        and visio_ip_canon
        and trusted_norm
        and visio_ip_canon == trusted_norm
        and "migration" not in _c(row.get("story_bucket") or row.get("bucket")).casefold()
        and name_matches_through_ap_index(visio, dnac)
    )
    # AP name change (beyond separator-only)
    if dnac and visio and normalize_name(dnac) != normalize_name(visio):
        if stem_name:
            problems.add(FIX_AP_NAME)
            row["visio_fix_ap_name"] = dnac
            notes.append(
                "Name matches through the AP number; IP and port match. "
                "Step 04 updates the Visio text after the AP number."
            )
        elif not detect_only and port_link_ok and M.extract_recommended_ap(rec_ap):
            problems.add(FIX_AP_NAME)
            target = M.extract_recommended_ap(rec_ap) or dnac
            row["visio_fix_ap_name"] = target
        elif not detect_only and port_link_ok:
            problems.add(FIX_AP_NAME)
            row["visio_fix_ap_name"] = dnac
        else:
            notes.append("AP name differs but link glue not certified")

    # A missing dot (``10.247.3617.``) is still the catalog address. Keep the
    # drawn text as the problem and write the repaired catalog IP. This is a
    # normal step 04 edit, not a --soft near-miss.
    format_target = glued_label_target(visio_ip, trusted_ip)
    if format_target and not shared_range:
        ip_auto_ok = True

    # IP: plan when catalog ≠ drawn/canonical, or catalog has IP but Visio has none (paired).
    ip_mismatch = bool(
        trusted_norm
        and not shared_range
        and (not visio_ip_canon or visio_ip_canon != trusted_norm)
    )
    pairing_status = _c(row.get("visio_ip_pairing_status"))
    pairing_detail = _c(row.get("visio_ip_pairing_detail"))
    if not pairing_status and visio_ip:
        glue = _c(row.get("glue_audit") or row.get("visio_ip_link_glue_audit"))
        tripod = _c(row.get("tripod_ok") or row.get("visio_ip_link_tripod_ok"))
        flags = _c(row.get("visio_ip_flags"))
        if "ip_geom_low_margin" in flags or "ip_multi_holder_box" in flags:
            pairing_status = "suspect"
            pairing_detail = "legacy_flags_weak_pairing"
        elif tripod in {"no", "partial"} and glue and "ip_far" in glue:
            pairing_status = "suspect"
            pairing_detail = "legacy_tripod_partial"
    if format_target and not shared_range:
        problems.add(FIX_AP_IP)
        row["visio_fix_ip"] = format_target
        notes.append(
            "Visio IP label is missing a dot; step 04 replaces it with the catalog address"
        )
    elif ip_mismatch and (ip_read == "exact" or not visio_ip):
        problems.add(FIX_AP_IP)
        if pairing_status == "suspect":
            row["visio_fix_ip"] = ""
            notes.append(
                "Visio AP name ↔ client IP pairing looks wrong — fix pairing on the drawing; "
                "do not apply catalog IP in step 04 until verified"
            )
            if pairing_detail:
                notes.append(f"pairing audit: {pairing_detail}")
        elif pairing_status == "typo_only":
            row["visio_fix_ip"] = ""
            notes.append(
                "Visio IP label typo — AP↔IP pairing is OK; correct the text on the drawing "
                "(step 04 will not auto-replace this IP)"
            )
            if pairing_detail:
                notes.append(f"pairing audit: {pairing_detail}")
        elif pairing_status == "firm":
            row["visio_fix_ip"] = trusted_ip
            notes.append("Catalog IP differs from Visio — pairing certified; review before step 04 apply")
        else:
            row["visio_fix_ip"] = trusted_ip
            if not visio_ip:
                notes.append("Visio IP missing on drawing — planned catalog IP for step 04 after verify")
            elif pairing_status == "missing":
                notes.append("No Visio IP pairing audit — verify AP↔IP on drawing before step 04")

    # Port
    weak_ok = bool(pair_method and not port_link_ok and not detect_only)
    can_port = (
        port_status == "differ"
        and M.is_valid_dnac_port(dnac_port)
        and rec_port.startswith(M.REC_PORT_UPDATE_PREFIX)
        and not detect_only
        and (port_link_ok or weak_ok)
        and not port_range
        and row.get("interface_shape_id")
    )
    if can_port:
        port_val = rec_port.replace(M.REC_PORT_UPDATE_PREFIX, "", 1).strip()
        problems.add(FIX_AP_PORT)
        row["visio_fix_port"] = port_val or dnac_port
    elif (
        port_status == "differ"
        and M.is_valid_dnac_port(dnac_port)
        and rec_port.startswith(M.REC_PORT_UPDATE_PREFIX)
        and row.get("interface_shape_id")
    ):
        problems.add(FIX_AP_PORT)
        port_val = rec_port.replace(M.REC_PORT_UPDATE_PREFIX, "", 1).strip()
        row["visio_fix_port"] = port_val or dnac_port
        notes.append("Port fix planned — confirm Visio glue before step 04")

    # ``MU 1//0/6`` is the same interface as catalog ``MU1/0/6``. The space
    # and the extra slash are still the wrong text, and the catalog port is
    # what step 04 writes. A weak link does not block this, because the
    # interface itself is not changing. A blank catalog port is not invented.
    token_target = ""
    if not port_range and M.is_valid_dnac_port(dnac_port):
        token_target = port_drawing_typo_target(_c(row.get("visio_port")), dnac_port)
    if token_target:
        problems.add(FIX_AP_PORT)
        row["visio_fix_port"] = token_target
        notes.append(
            "Visio port has a space or an extra slash; "
            "step 04 replaces it with the catalog port"
        )

    if port_range:
        notes.append("Visio port is a range — not auto-fixed")
    if detect_only and not token_target:
        notes.append("Detect-only Visio link — step 04 name/port/IP apply blocked")
    elif detect_only and token_target:
        notes.append(
            "Detect-only Visio link — the port text is still rewritten "
            "because it is the same interface"
        )

    ip_shape = row.get("visio_ip_shape_id") or row.get("ap_shape_id")
    pairing_blocks_auto = pairing_status in {"suspect", "typo_only"} and not format_target
    page_review = "page_review" in _c(row.get("visio_ip_flags")).casefold()
    if page_review:
        ip_auto_ok = False
        row["visio_fix_ip"] = ""
        notes.append("02a page review withheld this IP — step 04 will not write it")
    can_auto_ip = (
        FIX_AP_IP in problems
        and ip_auto_ok
        and ip_shape
        and not pairing_blocks_auto
        and bool(row.get("visio_fix_ip"))
        and not page_review
    )
    if FIX_AP_IP in problems and not can_auto_ip:
        if pairing_status == "suspect":
            notes.append("Step 04 IP auto-apply blocked — wrong Visio pairing risk")
        elif pairing_status == "typo_only":
            notes.append("Step 04 IP auto-apply blocked — Visio label typo (user fixes drawing)")
        else:
            notes.append("IP mismatch on drawing — planned; verify ownership before 04")

    ready = False
    blocks_for_ready = list(apply_block)
    if problems:
        row["visio_problem_types"] = _problem_list(problems)
        auto_types = set(problems)
        if FIX_AP_IP in problems and not can_auto_ip:
            auto_types.discard(FIX_AP_IP)
        if FIX_AP_NAME in problems and (detect_only or not port_link_ok) and not stem_name:
            auto_types.discard(FIX_AP_NAME)
        if FIX_AP_PORT in problems and detect_only and not token_target:
            auto_types.discard(FIX_AP_PORT)
        if token_target and not row.get("interface_shape_id"):
            auto_types.discard(FIX_AP_PORT)
            notes.append("Port token typo planned — no interface shape id, step 04 cannot write it")
        if token_target and row.get("interface_shape_id"):
            blocks_for_ready = [
                b for b in blocks_for_ready
                if not b.startswith("alignment ")
                and b != "story Review — not in 04 apply set"
            ]
        if FIX_PATH_SEP in problems and (
            detect_only or (not port_link_ok and not stem_name)
        ):
            auto_types.discard(FIX_PATH_SEP)
            if not detect_only and not port_link_ok:
                notes.append(
                    "Visio port link weak — step 04 will not write the path "
                    "separators; change the Visio name by hand"
                )
        if enable_lldp:
            # Keep the Enable LLDP bucket. Write only a firm name or IP.
            # A missing Visio IP stays blank for a person. A detect-only link
            # stays a hand check.
            if not visio_ip:
                auto_types.discard(FIX_AP_IP)
            if detect_only:
                auto_types.clear()
                notes.append(
                    "Enable LLDP row uses a detect-only Visio link — "
                    "step 04 will not write the name, IP, or port"
                )
            auto_types.discard(FIX_AP_PORT)
            auto_types.discard(FIX_PATH_SEP)
        ready = bool(auto_types) and not blocks_for_ready

    if problems:
        blocked = "; ".join(blocks_for_ready) if blocks_for_ready else ""
        if (
            ready
            and token_target
            and _c(row.get("story_bucket") or row.get("bucket")) == "Review"
        ):
            row["story_bucket"] = STORY_PENDING_VISIO
            row["bucket"] = STORY_PENDING_VISIO
        detail = "; ".join(notes) if notes else ""
        if ready:
            row["visio_fix_ready"] = "yes"
            row["visio_fix_note"] = detail or "ready for step 04 (user picks categories)"
            if blocked:
                row["visio_fix_note"] = f"{row['visio_fix_note']}; note: {blocked}"
        else:
            row["visio_fix_ready"] = "no"
            parts = [p for p in (blocked, detail) if p]
            row["visio_fix_note"] = "; ".join(parts) if parts else "planned Visio text fix — step 04 blocked"
    else:
        row["visio_fix_note"] = "; ".join(apply_block + notes) if (apply_block or notes) else (
            "no catalog↔Visio text mismatch flagged"
        )


STORY_PENDING_VISIO = "Pending to modify in Visio"
STORY_ALIGNED = "Aligned with Visio"
STORY_REVIEW = "Review"


def _weak_path_sep_hand_fix(row: dict) -> bool:
    """True when Visio path separators still differ and step 04 will not write them."""
    types = {_c(t) for t in _c(row.get("visio_problem_types")).split(",") if _c(t)}
    if FIX_PATH_SEP not in types:
        return False
    note = _c(row.get("visio_fix_note")).casefold()
    return "will not write the path separators" in note


def promote_visio_fix_story_buckets(pool: list[dict]) -> None:
    """Story runs before fix typing — remaining Visio text problems must not stay Aligned.

    Ready rows become Pending so step 04 can write them. Weak-link path-separator
    rows stay Pending with visio_fix_ready=no so a person can change the name.
    """
    for row in pool or []:
        ready = _yes(row.get("visio_fix_ready"))
        hand = _weak_path_sep_hand_fix(row)
        if not ready and not hand:
            continue
        if not _c(row.get("visio_problem_types")):
            continue
        bucket = _c(row.get("story_bucket") or row.get("bucket"))
        if _story_blocks_auto_fix(bucket):
            continue
        if bucket == STORY_PENDING_VISIO:
            continue
        if bucket not in {STORY_ALIGNED, STORY_REVIEW}:
            continue
        row["story_bucket"] = STORY_PENDING_VISIO
        row["bucket"] = STORY_PENDING_VISIO
        detail = _c(row.get("story_detail"))
        note = (
            "Visio text still differs; change the name by hand."
            if hand and not ready
            else "Visio text fix planned (see visio_problem_types)."
        )
        if note.casefold() not in detail.casefold():
            row["story_detail"] = f"{detail} {note}".strip() if detail else note


def apply_visio_fix_plan(result: dict) -> dict:
    import modify_logic as M

    pool = list(result.get("all_results") or [])
    for row in pool:
        classify_visio_fix_row(row, M=M)
    promote_visio_fix_story_buckets(pool)
    from story_03 import (
        STORY_REVIEW_SAME_IP_VISIO_NAME,
        _append_missing_icon_review,
        apply_same_ip_visio_name_review,
        apply_shared_visio_ip_tag,
        apply_source_identity_review,
    )

    visio_only = list(result.get("visio_only_worklist") or [])
    apply_source_identity_review(pool)
    apply_same_ip_visio_name_review(pool, visio_only)
    apply_shared_visio_ip_tag(pool, visio_only)
    for row in pool + visio_only:
        if _c(row.get("source_identity_mismatch")):
            row["visio_fix_ready"] = "no"
        if _c(row.get("story_bucket") or row.get("bucket")) == STORY_REVIEW_SAME_IP_VISIO_NAME:
            row["visio_fix_ready"] = "no"
        _append_missing_icon_review(row)
    ready = [r for r in pool if _yes(r.get("visio_fix_ready"))]
    result["visio_fix_ready_count"] = len(ready)
    pending_ready = 0
    ready_other: dict[str, int] = {}
    pending_count = 0
    pending_not_ready = 0
    for row in pool:
        bucket = _c(row.get("story_bucket") or row.get("bucket"))
        if bucket == STORY_PENDING_VISIO:
            pending_count += 1
            if not _yes(row.get("visio_fix_ready")):
                pending_not_ready += 1
        if not _yes(row.get("visio_fix_ready")):
            continue
        if bucket == STORY_PENDING_VISIO:
            pending_ready += 1
        else:
            ready_other[bucket or "Other"] = ready_other.get(bucket or "Other", 0) + 1
    result["pending_count"] = pending_count
    result["visio_fix_ready_pending"] = pending_ready
    result["visio_fix_ready_other"] = ready_other
    result["pending_not_ready_count"] = pending_not_ready
    by_type: dict[str, int] = {t: 0 for t in ALL_FIX_TYPES}
    for row in ready:
        for t in _c(row.get("visio_problem_types")).split(","):
            t = t.strip()
            if t in by_type:
                by_type[t] += 1
    result["visio_fix_type_counts"] = by_type

    story_health: dict[str, dict[str, int]] = {}
    for row in pool:
        if not row.get("paired"):
            continue
        story = _c(row.get("story_bucket") or row.get("bucket")) or "Other"
        bucket = story_health.setdefault(story, {"ok": 0, "problem": 0})
        if _c(row.get("visio_problem_types")):
            bucket["problem"] += 1
        else:
            bucket["ok"] += 1
    result["story_visio_text_health"] = story_health
    return result


def _header_row_for_03_sheet(ws) -> int:
    """Row with column names (row 2 on grouped-header 03; row 1 on legacy)."""
    for hr in (2, 1, 3):
        cells = next(ws.iter_rows(min_row=hr, max_row=hr, values_only=True), None)
        if not cells:
            continue
        hdr = {_c(c) for c in cells if _c(c)}
        if "dnac_ap_name" in hdr:
            return hr
    return 1


def load_03_fix_index(path: Path) -> dict[tuple[str, str, str, str], dict]:
    """Load All APs fix flags from the 03 compare workbook."""
    from openpyxl import load_workbook

    path = Path(path)
    if not path.is_file():
        return {}
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["All APs"] if "All APs" in wb.sheetnames else None
    if ws is None and "All results" in wb.sheetnames:
        ws = wb["All results"]
    if ws is None:
        wb.close()
        return {}
    header_row = _header_row_for_03_sheet(ws)
    hdr = [_c(c) for c in next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))]
    idx = {h: i for i, h in enumerate(hdr) if h}

    def cell(row: tuple, name: str) -> str:
        i = idx.get(name)
        if i is None or i >= len(row):
            return ""
        return _c(row[i])

    track = (
        "dnac_ap_name",
        "visio_ap_name",
        "visio_source_file",
        "ap_shape_id",
        "final_row",
        "visio_fix_ready",
        "visio_problem_types",
        "visio_fix_ap_name",
        "visio_fix_ip",
        "visio_fix_port",
        "bucket",
    )
    index: dict[tuple[str, str, str, str], dict] = {}
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or not any(row):
            continue
        rec = {name: cell(row, name) for name in track}
        if not normalize_name(rec.get("dnac_ap_name") or ""):
            continue
        key = _row_key(
            {
                "dnac_ap_name": rec.get("dnac_ap_name"),
                "visio_source_file": rec.get("visio_source_file"),
                "ap_shape_id": rec.get("ap_shape_id"),
                "final_row": rec.get("final_row"),
            }
        )
        index[key] = rec
    wb.close()
    return index


_CATEGORY_TO_FIX = {
    "ap_name": FIX_AP_NAME,
    "ap_ip": FIX_AP_IP,
    "ap_port": FIX_AP_PORT,
    "path_separators": FIX_PATH_SEP,
}


def load_03_result_rows(path: Path) -> list[dict]:
    """Read All APs from the step-03 workbook into compare-shaped rows.

    Step 04 uses this so it does not score and pair the catalog again.
    """
    from openpyxl import load_workbook

    path = Path(path)
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["All APs"] if "All APs" in wb.sheetnames else None
    if ws is None and "All results" in wb.sheetnames:
        ws = wb["All results"]
    if ws is None:
        wb.close()
        return []
    header_row = _header_row_for_03_sheet(ws)
    hdr = [_c(c) for c in next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))]
    flags = {"paired", "soft_hint", "soft_port_hint"}
    rows: list[dict] = []
    for raw in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not raw or not any(cell is not None and str(cell).strip() for cell in raw):
            continue
        rec: dict = {}
        for i, name in enumerate(hdr):
            if not name or i >= len(raw):
                continue
            rec[name] = raw[i]
        for name in flags:
            if name in rec:
                value = rec[name]
                if isinstance(value, bool):
                    rec[name] = value
                else:
                    rec[name] = str(value or "").strip().casefold() in {"yes", "y", "true", "1"}
        rows.append(rec)
    wb.close()
    return rows


_EDIT_FIELDS_FROM_02A = (
    "ap_shape_id",
    "interface_shape_id",
    "visio_ip_shape_id",
    "visio_ip_read",
    "visio_ip_from",
    "ap_text",
    "interface_text",
)


def _visio_file_key(value: object) -> str:
    return Path(str(value or "")).name.casefold()


def _visio_name_key(value: object) -> str:
    text = _c(value)
    return normalize_name(text) or text.casefold()


def attach_02a_edit_fields(rows: list[dict], visio_xlsx: Path) -> int:
    """Copy shape ids from the 02a Links sheet onto 03 rows.

    All APs stores the decision, not the Visio shape id. Step 04 cannot
    change a name, port, or IP without that id. Match file + page + AP name.
    """
    from openpyxl import load_workbook

    path = Path(visio_xlsx)
    if not path.is_file() or not rows:
        return 0
    wb = load_workbook(path, read_only=True, data_only=True)
    if "Links" not in wb.sheetnames:
        wb.close()
        return 0
    ws = wb["Links"]
    header = [_c(c) for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    index = {name: i for i, name in enumerate(header) if name}
    by_full: dict[tuple[str, str, str], dict] = {}
    by_file_name: dict[tuple[str, str], list[dict]] = {}
    for raw in ws.iter_rows(min_row=2, values_only=True):
        if not raw:
            continue

        def cell(name: str) -> str:
            pos = index.get(name)
            if pos is None or pos >= len(raw) or raw[pos] is None:
                return ""
            return str(raw[pos]).strip()

        rec = {name: cell(name) for name in _EDIT_FIELDS_FROM_02A}
        rec["ap_name"] = cell("ap_name")
        file_key = _visio_file_key(cell("source_file"))
        page_key = cell("page").casefold()
        name_key = _visio_name_key(rec["ap_name"])
        if not name_key:
            continue
        by_full.setdefault((file_key, page_key, name_key), rec)
        by_file_name.setdefault((file_key, name_key), []).append(rec)
    wb.close()

    filled = 0
    for row in rows:
        file_key = _visio_file_key(row.get("visio_source_file") or row.get("source_file"))
        page_key = _c(row.get("visio_page") or row.get("page")).casefold()
        hit = None
        for raw_name in (row.get("visio_ap_name"), row.get("nearest_visio_ap_name")):
            name_key = _visio_name_key(raw_name)
            if not name_key:
                continue
            hit = by_full.get((file_key, page_key, name_key))
            if hit is None:
                choices = by_file_name.get((file_key, name_key)) or []
                if len(choices) == 1:
                    hit = choices[0]
            if hit:
                break
        if not hit:
            continue
        wrote = False
        for name in _EDIT_FIELDS_FROM_02A:
            if _c(row.get(name)) or not hit.get(name):
                continue
            row[name] = hit[name]
            wrote = True
        if wrote and _c(row.get("ap_shape_id")):
            filled += 1
        # The 02a Links sheet does not store visio_ip_read. Step 03's loader
        # treats a blank read as exact when an address is present. Do the same
        # so a reused 03 row can still rewrite that address.
        if _c(row.get("visio_ip")) and not _c(row.get("visio_ip_read")):
            row["visio_ip_read"] = "exact"
    return filled


def resolve_03_gate_workbook(results_dir: Path) -> Path | None:
    results_dir = Path(results_dir)
    primary = results_dir / "03_Catalog_vs_Visio_Compare.xlsx"
    if primary.is_file():
        return primary
    alts = sorted(
        results_dir.glob("03_Catalog_vs_Visio_Compare_*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return alts[0] if alts else None


def _lookup_fix_rec(row: dict, fix_index: dict) -> dict | None:
    """Match a live compare row to 03 All APs fix flags.

    The 03 workbook does not export ``ap_shape_id``, and ``final_row`` in the file
    can differ from the in-memory catalog row during step 04 — so the strict
    ``_row_key`` often misses even when ``visio_fix_ready`` is yes in Excel.
    """
    key = _row_key(row)
    rec = fix_index.get(key)
    if rec:
        return rec
    name, src, _, _ = key
    for variant in (
        (name, src, "", str(row.get("final_row") or "")),
        (name, src, "", ""),
    ):
        rec = fix_index.get(variant)
        if rec:
            return rec
    matches = [r for k, r in fix_index.items() if k[0] == name and k[1] == src]
    if len(matches) == 1:
        return matches[0]
    vis = normalize_name(_c(row.get("visio_ap_name")))
    if vis:
        by_visio = [
            r for r in matches if normalize_name(_c(r.get("visio_ap_name"))) == vis
        ]
        if len(by_visio) == 1:
            return by_visio[0]
    return None


def row_glued_ip_ready(row: dict, fix_index: dict) -> bool:
    """True when 03 marked a missing-dot Visio IP ready for a normal step 04 write."""
    if not glued_label_target(
        _c(row.get("visio_ip")),
        _c(row.get("trusted_ip")) or _c(row.get("ip")),
    ):
        return False
    rec = _lookup_fix_rec(row, fix_index)
    if not rec or not _yes(rec.get("visio_fix_ready")):
        return False
    types = {_c(t) for t in _c(rec.get("visio_problem_types")).split(",") if _c(t)}
    return FIX_AP_IP in types and bool(_c(rec.get("visio_fix_ip")))


def gate_apply_row(row: dict, fix_index: dict, categories: set[str]) -> bool:
    rec = _lookup_fix_rec(row, fix_index)
    if not rec or not _yes(rec.get("visio_fix_ready")):
        return False
    types = {_c(t) for t in _c(rec.get("visio_problem_types")).split(",") if _c(t)}
    if not types:
        return False
    wanted = {_CATEGORY_TO_FIX[c] for c in categories if c in _CATEGORY_TO_FIX}
    return bool(types & wanted)


def filter_buckets_by_03(
    buckets: dict,
    fix_index: dict,
    categories: set[str],
) -> dict:
    """Keep only apply rows allowed by 03 visio_fix_ready + selected fix categories."""
    out = dict(buckets)
    apply_rows = list(out.get("apply") or [])
    kept = [r for r in apply_rows if gate_apply_row(r, fix_index, categories)]
    out["apply"] = kept
    blocked = [r for r in apply_rows if r not in kept]
    skipped = list(out.get("skipped") or [])
    skipped.extend(list(out.get("skip") or []))
    for row in blocked:
        copy = dict(row)
        gate = "03 gate — visio_fix_ready or category mismatch"
        prev = _c(copy.get("skip_reason"))
        copy["skip_reason"] = f"{prev}; {gate}" if prev else gate
        copy["will_edit_ap"] = False
        copy["will_edit_port"] = False
        copy["will_edit_ip"] = False
        skipped.append(copy)
    out["skipped"] = skipped
    out["skip"] = []
    return out