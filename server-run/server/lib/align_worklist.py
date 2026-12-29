# -*- coding: utf-8 -*-
"""Alignment worklist: classify Visio vs DNAC/LLDP/NCE gaps for humans + records.

Buckets (alignment_bucket)
--------------------------
VISIO_LAYOUT_REVIEW   — legacy class; missing icon is now a suffix on the real bucket
ALIGNED                 — hard-paired, name+port already match (switch ignored)
AUTO_EDIT_READY         — safe Visio text edit available (name and/or port)
ENABLE_LLDP             — AP alive on controller; uplink neighbor missing (not a fake AP).
                          Also: catalog AP missing on Visio, reachable, but no DNAC/LLDP port yet
ADD_TO_VISIO            — in catalog, missing on Visio, controller reachable/up AND has uplink port
DO_NOT_ADD_UNREACHABLE  — in catalog, missing on Visio, controller down/unreachable
VISIO_ONLY_REVIEW       — on Visio, not paired to catalog
MANUAL_PORT_ON_VISIO    — paired but Visio has no port text to update
SWITCH_DIFF_REVIEW      — paired name+port OK/editable but switch text differs
VISIO_GLUE_REVIEW       — paired but weak/detect-only Visio name↔port glue
VISIO_IP_VERIFY         — catalog ↔ Visio name paired; confirm IP on the drawing (not auto-write)
SOFT_VISIO_PORT_REVIEW  — 02a found a port on drawing; geometry not certified (see Soft port links)
REVIEW                  — everything else needing eyes

Does not edit Visio drawings. Used by step 03/04 Excel + JSON/TXT records.
"""

from __future__ import annotations

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

_SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))
from common import (  # noqa: E402
    canonical_visio_ip,
    classify_reach_state,
    name_matches_through_ap_index,
    normalize_ip,
    pick_controller_reachability,
    visio_link_auto_edit_ok,
    visio_pair_detect_only,
)

_LIB = Path(__file__).resolve().parent
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))
try:
    from accuracy_glue import visio_text_edit_allowed  # noqa: E402
except ImportError:
    visio_text_edit_allowed = None  # type: ignore

BOLD = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILL_NOTE = PatternFill("solid", fgColor="DEEBF7")
FILL_OK = PatternFill("solid", fgColor="C6EFCE")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")

_UP = re.compile(
    r"^(reachable|up|online|normal|managed|connected)$", re.I
)
_DOWN = re.compile(
    r"^(unreachable|down|offline|dead|non[- ]?registered|not\s*reachable|"
    r"unmanaged|unknown|no such information)$",
    re.I,
)


def _clean(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _flag_yes(value) -> bool:
    return _clean(value).lower() in {"yes", "y", "1", "true"}


def controller_status(row: dict) -> tuple[str, str]:
    """Return (status_text, source).

    Confirmed same-vendor AP+switch → source-first (Cisco→DNAC, Huawei→NCE).
    Otherwise status-first among DNAC/NCE (alive beats unreachable). LLDP last.
    Prefer catalog reachability/status_source when already chosen by step 01.
    """
    cat = _clean(row.get("reachability"))
    cat_src = _clean(
        row.get("status_source")
        or row.get("status_from")
        or row.get("controller_status_source")
    )
    dnac = _clean(row.get("DNAC_reachability") or row.get("DNAC_status"))
    nce = _clean(row.get("NCE_reachability") or row.get("NCE_status"))
    has_per_src = bool(
        (dnac and dnac.lower() != "no such information")
        or (nce and nce.lower() != "no such information")
    )
    if has_per_src:
        text, src, _ok = pick_controller_reachability(
            dnac_status=dnac,
            nce_status=nce,
            lldp_status=_clean(row.get("LLDP_reachability")),
            in_dnac=_flag_yes(row.get("in_DNAC")) or bool(dnac),
            in_nce=_flag_yes(row.get("in_NCE")) or bool(nce),
            in_lldp=_flag_yes(row.get("in_LLDP")),
            ap_vendor=_clean(row.get("ap_vendor")),
            sw_vendor=_clean(row.get("switch_vendor")),
            topology=_clean(row.get("topology_class")),
        )
        if text:
            return text, src
    if cat and cat.lower() != "no such information":
        return cat, cat_src or "catalog"
    text, src, _ok = pick_controller_reachability(
        dnac_status=dnac,
        nce_status=nce,
        lldp_status=_clean(row.get("LLDP_reachability")),
        in_dnac=_flag_yes(row.get("in_DNAC")),
        in_nce=_flag_yes(row.get("in_NCE")),
        in_lldp=_flag_yes(row.get("in_LLDP")),
        ap_vendor=_clean(row.get("ap_vendor")),
        sw_vendor=_clean(row.get("switch_vendor")),
        topology=_clean(row.get("topology_class")),
    )
    return text, src


def is_controller_reachable(row: dict) -> bool | None:
    """True=up, False=down, None=unknown."""
    status, _src = controller_status(row)
    if not status:
        return None
    state = classify_reach_state(status)
    if state == "up":
        return True
    if state == "down":
        return False
    return None


def has_trusted_uplink(row: dict) -> bool:
    sw = _clean(row.get("dnac_switch"))
    port = _clean(row.get("dnac_port"))
    src = _clean(row.get("monitor_switch_source")).upper()
    if src in {"DNAC", "LLDP"} and (sw or port):
        return True
    # Some rows only carry trusted_* after catalog Presence mapping into compare
    if _clean(row.get("trusted_switch")) or _clean(row.get("trusted_port")):
        return True
    return bool(sw and port)


def _visio_vendor_confirmed(row: dict) -> str:
    """Return Cisco/Huawei when Visio vendor on the compare row is confirmed."""
    vendor = _clean(row.get("visio_vendor"))
    conf = _clean(row.get("visio_vendor_confidence")).casefold()
    legend = _clean(row.get("visio_page_legend")).casefold()
    if vendor not in {"Cisco", "Huawei"}:
        return ""
    if conf == "confirmed" or legend in {"huawei_only", "cisco_only"}:
        return vendor
    return ""


def _prefer_nce_for_huawei_visio(row: dict) -> bool:
    """True when Visio is confirmed Huawei and catalog has an NCE presence."""
    if _visio_vendor_confirmed(row) != "Huawei":
        return False
    return _flag_yes(row.get("in_NCE"))


def _site_token(ap_name: str) -> str:
    text = _clean(ap_name)
    if not text:
        return ""
    return text.split("/")[0].strip().upper()


def _folder_hint(source_file: str) -> str:
    if not source_file:
        return ""
    parts = Path(str(source_file).replace("\\", "/")).parts
    # Prefer a folder that looks like a site code (short, not "CDN"/"drawings")
    skip = {"CDN", "DRAWINGS", "WORK", "V0", "V1", "V2", "V3", "V4", "V5", "V6", "V7", "V8", "V9"}
    for part in reversed(parts[:-1]):
        if part.upper() in skip or part.startswith("V") and part[1:].isdigit():
            continue
        if part.lower().endswith((".vsdx", ".vsd")):
            continue
        return part
    return parts[-2] if len(parts) >= 2 else ""


def build_visio_placement_index(visio_aps: list[dict]) -> dict:
    """Index Visio APs by site and by switch for add-back page suggestions."""
    by_site: dict[str, list[dict]] = defaultdict(list)
    by_switch: dict[str, list[dict]] = defaultdict(list)
    for ap in visio_aps or []:
        name = _clean(ap.get("visio_ap_name") or ap.get("ap_name"))
        site = _site_token(name)
        sw = _clean(ap.get("visio_switch") or ap.get("switch_name")).upper()
        rec = {
            "ap_name": name,
            "page": _clean(ap.get("page") or ap.get("visio_page")),
            "source_file": _clean(ap.get("source_file") or ap.get("visio_source_file")),
            "folder": _folder_hint(ap.get("source_file") or ap.get("visio_source_file") or ""),
            "switch": _clean(ap.get("visio_switch") or ap.get("switch_name")),
        }
        if site:
            by_site[site].append(rec)
        if sw:
            by_switch[sw].append(rec)
    return {"by_site": by_site, "by_switch": by_switch}


def suggest_visio_placement(row: dict, index: dict) -> tuple[str, str, str]:
    """Return (site_or_folder, page, evidence)."""
    ap = _clean(row.get("dnac_ap_name"))
    site = _site_token(ap)
    sw = _clean(row.get("dnac_switch") or row.get("trusted_switch")).upper()

    candidates: list[dict] = []
    if sw and sw in index.get("by_switch", {}):
        candidates = index["by_switch"][sw]
        evidence = f"same switch as other Visio APs ({sw})"
    elif site and site in index.get("by_site", {}):
        candidates = index["by_site"][site]
        evidence = f"same site token ({site})"
    else:
        return site, "", "no Visio peers found for site/switch"

    if not candidates:
        return site, "", evidence

    page_counts = Counter(c["page"] for c in candidates if c["page"])
    folder_counts = Counter(c["folder"] for c in candidates if c["folder"])
    page = page_counts.most_common(1)[0][0] if page_counts else ""
    folder = folder_counts.most_common(1)[0][0] if folder_counts else site
    file_counts = Counter(c["source_file"] for c in candidates if c["source_file"])
    src = file_counts.most_common(1)[0][0] if file_counts else ""
    where = folder or site
    if src:
        evidence = f"{evidence}; example file={Path(src).name}"
    return where, page, evidence


def _flag_yes(value) -> bool:
    return _clean(value).lower() in {"yes", "y", "1", "true"}


def annotate_soft_pair_fields(row: dict) -> None:
    """Bracketed soft-pair labels for 03 Excel (name / port / both)."""
    name_soft = _flag_yes(row.get("soft_hint"))
    port_soft = (
        _clean(row.get("visio_soft_port_link")) == "yes"
        and not _clean(row.get("visio_port"))
        and bool(_clean(row.get("visio_port_candidate")))
    )
    promoted = _clean(row.get("visio_soft_port_link")) == "promoted"
    tags: list[str] = []
    if name_soft:
        tags.append("soft name pair")
    if port_soft:
        tags.append("soft port link")
    if promoted and not port_soft:
        tags.append("soft port link (promoted)")
    if not tags:
        row["soft_pair_category"] = ""
        row["soft_pair_kind"] = ""
        return
    row["soft_pair_kind"] = " + ".join(tags)
    if len(tags) == 1:
        row["soft_pair_category"] = f"Review [{tags[0]}]"
    else:
        row["soft_pair_category"] = "Review [" + "][".join(tags) + "]"


def visio_ip_needs_human_verify(row: dict) -> tuple[bool, str]:
    """Narrow queue: catalog ≠ Visio IP, or crowded box with no IP (not every missing IP)."""
    if not row.get("paired"):
        return False, ""
    trusted = normalize_ip(_clean(row.get("trusted_ip")))
    if not trusted:
        return False, ""
    # Compare uses repaired ``visio_ip`` (082629-style); show raw drawn text in the reason.
    visio = normalize_ip(_clean(row.get("visio_ip")))
    flags = _clean(row.get("visio_ip_flags"))
    reasons: list[str] = []

    if visio and visio != trusted:
        drawn = _clean(row.get("visio_ip_drawn")) or _clean(row.get("visio_ip"))
        reasons.append(f"Visio IP {drawn} ≠ catalog {trusted}")
        if "ip_not_client_segment" in flags:
            reasons.append("drawn IP not on page client subnet — confirm on Visio")
        if "ip_multi_holder_box" in flags and "ip_low_margin" in flags:
            reasons.append("crowded dotted box — confirm which IP belongs to this AP")
        if _clean(row.get("visio_ip_from")).lower() == "glue_reglue":
            reasons.append("IP from in-box reglue")
    elif not visio:
        if "ip_ctn_strict_blank" in flags:
            return False, ""
        crowded = (
            "ip_unread_crowded_box" in flags
            or "ip_skipped_ambiguous" in flags
            or (
                "ip_multi_holder_box" in flags
                and "ip_low_margin" in flags
            )
        )
        if crowded:
            reasons.append(
                "no Visio IP in a crowded dotted box — confirm address on the drawing"
            )

    if not reasons:
        return False, ""
    return True, "; ".join(reasons)


def _missing_ap_icon(row: dict) -> bool:
    layout = _clean(row.get("visio_layout")).casefold()
    icon = _clean(row.get("ap_icon")).casefold()
    if layout.startswith("bad"):
        return True
    return icon == "no"


def _catalog_ip_agrees(row: dict) -> bool:
    """Name+port already matched. IP agrees when both sides are blank or equal."""
    visio_ip = _clean(row.get("visio_ip"))
    trusted = _clean(row.get("trusted_ip")) or _clean(row.get("ip"))
    if not visio_ip or not trusted:
        return True
    return visio_ip.casefold() == trusted.casefold()


def classify_row(row: dict, *, placement_index: dict | None = None) -> dict:
    """Attach alignment_bucket / human_action / suggested placement fields."""
    out = dict(row)
    paired = bool(row.get("paired"))
    soft = bool(row.get("soft_port_hint") or row.get("soft_hint"))
    port_status = _clean(row.get("port_status"))
    sw_status = _clean(row.get("switch_status"))
    rec_ap = _clean(row.get("recommend_visio_ap_name"))
    rec_port = _clean(row.get("recommend_visio_port"))
    alive = is_controller_reachable(row)
    status, status_src = controller_status(row)
    uplink = has_trusted_uplink(row)

    site, page, evidence = ("", "", "")
    if placement_index is not None:
        site, page, evidence = suggest_visio_placement(row, placement_index)

    if (
        _clean(row.get("visio_soft_port_link")) == "yes"
        and not _clean(row.get("visio_port"))
        and _clean(row.get("visio_port_candidate"))
    ):
        human = (
            f"Drawing suggests port {_clean(row.get('visio_port_candidate'))} "
            f"({_clean(row.get('soft_port_reason')) or 'weak geometry on drawing'}). "
            "Confirm on Visio, or re-run with --soft to trust soft port links in step 03."
        )
        out["alignment_bucket"] = "SOFT_VISIO_PORT_REVIEW"
        out["human_action"] = human
        out["recommended_action"] = human
        out["controller_status"] = status
        out["controller_status_source"] = status_src
        out["suggested_visio_site"] = site
        out["suggested_visio_page"] = page
        out["placement_evidence"] = evidence
        return out

    bucket = "REVIEW"
    human = _clean(row.get("recommended_action")) or "Review manually"

    # DNAC/LLDP/NCE are up but point at different switch/ports — the catalog
    # cannot prove which side is right. Never auto-edit or auto-add; keep the
    # original Visio info and ask a person to check on-site.
    src_conflict = _clean(row.get("source_conflict"))
    mac_conflict = _clean(row.get("mac_conflict"))
    reach_split = _clean(row.get("reach_split"))
    if reach_split and not paired:
        bucket = "REACH_SPLIT_REVIEW"
        human = (
            f"Controller status contradicts ({reach_split}). "
            "Sources disagree on up/down — confirm on-site before treating as dead "
            "or adding to Visio."
        )
    elif src_conflict:
        bucket = "SOURCE_CONFLICT_REVIEW"
        human = (
            f"Sources disagree on uplink ({src_conflict}). Do not modify Visio; "
            "keep the original Visio name/port and check on-site before any change."
        )
    elif mac_conflict:
        bucket = "MAC_CONFLICT_REVIEW"
        human = (
            f"{mac_conflict}. The AP on the wire is not the AP any controller "
            "recorded. Do not modify Visio; check on-site which AP this is."
        )
    elif paired:
        ap100 = False
        try:
            ap100 = float(row.get("ap_similarity_pct") or 0) >= 100.0
        except (TypeError, ValueError):
            ap100 = False
        pm = _clean(row.get("visio_pair_method"))
        plt = _clean(row.get("port_linkage_tier"))
        pc = _clean(row.get("visio_pair_confidence"))
        detect_only = bool(visio_pair_detect_only(pm, plt, pc)) if pm else False
        if visio_text_edit_allowed:
            glue_ok, _glue_note = visio_text_edit_allowed(row)
        else:
            glue_ok = (
                bool(visio_link_auto_edit_ok(pm, plt, pc)) if pm else True
            ) and not detect_only
        wants_edit = bool(rec_ap) or (
            rec_port.startswith("Update Visio port to:") and port_status == "differ"
        )
        visio_ip_key = canonical_visio_ip(_clean(row.get("visio_ip")))
        trusted_ip_key = normalize_ip(
            _clean(row.get("trusted_ip")) or _clean(row.get("ip"))
        )
        # Same place through the AP number, plus the same IP and port, is enough
        # to treat the trailing description as a Visio name edit.
        same_through_ap = (
            port_status == "exact"
            and bool(visio_ip_key and trusted_ip_key and visio_ip_key == trusted_ip_key)
            and name_matches_through_ap_index(
                _clean(row.get("visio_ap_name")),
                _clean(row.get("dnac_ap_name")),
            )
        )
        # Name/port recommend only when Visio↔catalog glue is certified/high.
        # A weak or detect-only link does not get its own bucket. The same
        # name, port, and uplink facts choose Aligned, Enable LLDP, or Review.
        # A match through the AP number, with the same IP and port, is enough
        # to edit the trailing Visio description.
        if same_through_ap:
            bucket = "AUTO_EDIT_READY"
            human = (
                "Site, floor, closet, and AP number match, and the IP and port match. "
                "Update the Visio name after the AP number to the catalog name."
            )
        elif wants_edit and glue_ok and not detect_only:
            bucket = "AUTO_EDIT_READY"
            human = "Auto-edit Visio text to match catalog (name and/or port)"
        elif ap100 and port_status == "exact":
            bucket = "ALIGNED"
            human = "No Visio change needed (AP name + port already aligned)"
            # Only hard switch wording mismatch — "close" (ST1↔SWS style) stays ALIGNED
            if sw_status == "differ":
                bucket = "SWITCH_DIFF_REVIEW"
                human = (
                    "AP name + port aligned; switch text differs — review drawing "
                    f"(Visio={_clean(row.get('visio_switch'))} vs "
                    f"catalog={_clean(row.get('dnac_switch'))})"
                )
            if "page_review" in _clean(row.get("visio_ip_flags")).casefold():
                bucket = "VISIO_IP_VERIFY"
                human = (
                    "02a withheld the Visio IP on this page. "
                    "Check the page by hand before treating the AP as aligned."
                )
        elif port_status == "Visio missing":
            bucket = "MANUAL_PORT_ON_VISIO"
            human = (
                "Add port text on Visio for this AP (catalog has "
                f"{_clean(row.get('dnac_port')) or 'no port'}); file not auto-edited"
            )
            if not uplink and alive is True:
                bucket = "ENABLE_LLDP"
                human = (
                    f"Controller status {status or 'reachable'} ({status_src or 'DNAC/NCE'}). "
                    "No trusted CDP/LLDP uplink — enable LLDP neighbor on the access "
                    "switch port. Do not treat this Visio AP as fake/dead."
                )
            elif not uplink and _prefer_nce_for_huawei_visio(row):
                bucket = "ENABLE_LLDP"
                nce_st = _clean(row.get("NCE_reachability") or row.get("NCE_status"))
                human = (
                    "Visio confirmed Huawei — trust NCE. "
                    f"NCE status {nce_st or status or 'present'}; "
                    "no uplink neighbor — enable LLDP. Do not treat as fake."
                )
        elif not uplink and alive is True:
            bucket = "ENABLE_LLDP"
            human = (
                f"Controller status {status or 'reachable'} ({status_src or 'DNAC/NCE'}). "
                "Missing CDP/LLDP uplink — enable LLDP neighbor on access switch. "
                "Do not remove/ignore the Visio AP as fake."
            )
        elif not uplink and _prefer_nce_for_huawei_visio(row):
            # Confirmed Huawei Visio → trust NCE; no neighbor → enable LLDP
            # even when DNAC status made the merged row look "down".
            bucket = "ENABLE_LLDP"
            nce_st = _clean(row.get("NCE_reachability") or row.get("NCE_status"))
            human = (
                "Visio confirmed Huawei — trust NCE (not DNAC). "
                f"NCE status {nce_st or status or 'present'}; "
                "no CDP/LLDP uplink — enable LLDP neighbor on the access "
                "switch port. Leave uplink blank until neighbor appears."
            )
        else:
            bucket = "REVIEW"
            human = _clean(row.get("recommended_action")) or "Paired with differences — review"
    elif soft:
        if rec_ap or rec_port:
            bucket = "VISIO_GLUE_REVIEW"
            human = (
                "Review [soft name pair] — phase 1 plans the Visio text change; "
                "phase 2 writes it when soft is true"
            )
        elif not uplink and alive is True:
            bucket = "ENABLE_LLDP"
            human = (
                f"Soft near-miss; controller {status or 'reachable'}. "
                "No uplink neighbor — enable LLDP; not a fake AP."
            )
        else:
            bucket = "REVIEW"
            human = (
                "Review [soft name pair] — phase 1 plans the Visio text change; "
                "phase 2 writes it when soft is true"
            )
    else:
        # Catalog AP with no Visio pair
        ap = _clean(row.get("dnac_ap_name"))
        # Same hostname already exists as another catalog identity (different
        # IP/MAC) — usually Cisco leftover vs Huawei+LLDP live twin. The other
        # row owns Visio; this is not "enable LLDP" or "add a second shape".
        identity_class = _clean(row.get("identity_class"))
        # Dual-radio sites: Cisco/DNAC-only row may still show LLDP Up while DNAC
        # says Unreachable. Prefer DNAC down → do not add a second shape when the
        # Visio page already carries the Huawei twin.
        dnac_only = _flag_yes(row.get("in_DNAC")) and not _flag_yes(row.get("in_NCE"))
        lldp_only = (
            _flag_yes(row.get("in_LLDP"))
            and not _flag_yes(row.get("in_DNAC"))
            and not _flag_yes(row.get("in_NCE"))
        )
        dnac_st = classify_reach_state(
            _clean(row.get("DNAC_reachability") or row.get("DNAC_status"))
        )
        treat_down = alive is False or (dnac_only and dnac_st == "down")
        tags = _clean(row.get("DNAC_tags") or row.get("tags"))
        tags_l = tags.casefold()
        cross_source_split = (
            identity_class == "split_out_name_ip_mac_conflict"
            and dnac_only
            and dnac_st == "up"
            and "decom" not in tags_l
            and "under maintenance" not in tags_l
        )
        # Stale twin of a same-name split: down/Decom/Under Maintenance, or
        # DNAC-only unreachable (Huawei live twin). Not when DNAC is up and the
        # sibling is a separate LLDP catalog row (Option B).
        stale_twin = bool(
            treat_down
            or "decom" in tags_l
            or "under maintenance" in tags_l
            or (
                dnac_only
                and not _flag_yes(row.get("in_LLDP"))
                and identity_class
                in {"same_source_name_conflict", "split_out_name_ip_mac_conflict"}
                and not cross_source_split
            )
        )
        if identity_class == "same_source_name_conflict" and stale_twin:
            bucket = "SAME_SOURCE_DUP_REVIEW"
            related = _clean(row.get("related_ap_names") or row.get("review_tag"))
            decom = f" Tag: {tags}." if tags else ""
            human = (
                "Same AP name is repeated inside one source (DNAC/NCE/LLDP) with "
                "a different IP/MAC. Keep the live twin that matches Visio/LLDP; "
                "delete this duplicate controller record."
                f"{decom} {related}".strip()
            )
        elif cross_source_split:
            bucket = "SOURCE_CONFLICT_REVIEW"
            related = _clean(row.get("related_ap_names") or row.get("review_tag"))
            human = (
                "Same hostname on DNAC (reachable) and on a separate LLDP catalog "
                "row with a different MAC — usually one Cisco AP, DNAC CDP wrong "
                "and LLDP on the Huawei switch is right. Trust LLDP for port; "
                "fix DNAC MAC/CDP. Not a Cisco→Huawei delete. "
                f"{related}".strip()
            )
        elif identity_class == "split_out_name_ip_mac_conflict" and stale_twin:
            bucket = "IDENTITY_SPLIT_REVIEW"
            related = _clean(row.get("related_ap_names") or row.get("review_tag"))
            human = (
                "Same AP name appears on another catalog row with a different "
                "IP/MAC (Cisco vs Huawei identity split). The live twin already "
                "covers Visio — do not add this row and do not treat it as a "
                "missing CDP/LLDP neighbor. Potential delete: retire this stale "
                f"controller record. {related}".strip()
            )
        elif identity_class in {"same_ip_related", "same_name_ap_needs_person"} and not paired:
            bucket = "SAME_IP_CROSS_NAME_REVIEW"
            related = _clean(row.get("related_ap_names") or row.get("review_tag"))
            human = (
                "Another catalog AP name shares this IP (see DNAC/NCE/LLDP IP in "
                "catalog). Do not add to Visio until you confirm which name is "
                f"live on-site. {related}".strip()
            )
        elif treat_down and not _clean(row.get("reach_split")):
            bucket = "DO_NOT_ADD_UNREACHABLE"
            why = status or "unreachable/down"
            src = status_src or "DNAC/NCE"
            if dnac_only and dnac_st == "down" and alive is True:
                why = _clean(row.get("DNAC_reachability") or row.get("DNAC_status")) or why
                src = "DNAC"
            human = (
                f"AP status {why} ({src}) — no need to add back to Visio map."
            )
        elif alive is True and not uplink:
            # Reachable but no DNAC/LLDP neighbor — enable LLDP first; do not ask to add yet.
            bucket = "ENABLE_LLDP"
            human = (
                f"Controller status {status or 'reachable'} ({status_src or 'DNAC/NCE'}). "
                "AP not on Visio and no DNAC/LLDP uplink — enable LLDP neighbor on the "
                "access switch first. Do not add to Visio until the port is known."
            )
        elif alive is True:
            bucket = "ADD_TO_VISIO"
            human = (
                f"AP reachable/up ({status}; {status_src or 'DNAC/NCE'}) with uplink "
                f"port, but not found on Visio. Recommend add on site/folder "
                f"'{site or _site_token(ap)}' "
                f"page '{page or '(unknown — pick wireless page for that site)'}' "
                f"({evidence}). Switch={_clean(row.get('dnac_switch')) or '-'} "
                f"Port={_clean(row.get('dnac_port')) or '-'}."
            )
        else:
            bucket = "REVIEW"
            human = (
                "AP not paired and controller reachability unknown — review inventory "
                "before adding to Visio."
            )

    out["alignment_bucket"] = bucket
    out["human_action"] = human
    out["controller_status"] = status
    out["controller_status_source"] = status_src
    out["suggested_visio_site"] = site
    out["suggested_visio_page"] = page
    out["placement_evidence"] = evidence
    # Keep recommended_action in sync for Excel readers
    out["recommended_action"] = human
    return out


def classify_visio_only(ap: dict) -> dict:
    name = _clean(ap.get("visio_ap_name") or ap.get("ap_name"))
    return {
        "alignment_bucket": "VISIO_ONLY_REVIEW",
        "human_action": (
            "Visio has this AP but it was not paired to DNAC/LLDP/NCE. "
            "Verify if retired/wrong name, or missing from inventory export."
        ),
        "dnac_ap_name": "",
        "visio_ap_name": name,
        "visio_page": _clean(ap.get("page") or ap.get("visio_page")),
        "visio_source_file": _clean(ap.get("source_file") or ap.get("visio_source_file")),
        "visio_switch": _clean(ap.get("visio_switch") or ap.get("switch_name")),
        "visio_port": _clean(ap.get("visio_port") or ap.get("port")),
        "ap_text": _clean(ap.get("ap_text") or ap.get("text")),
        "page_index": _clean(ap.get("page_index")),
        "ap_shape_id": _clean(ap.get("ap_shape_id") or ap.get("shape_id")),
        "visio_ip": _clean(ap.get("visio_ip")),
        "ap_icon": _clean(ap.get("ap_icon")),
        "visio_layout": _clean(ap.get("visio_layout")),
        "controller_status": "",
        "controller_status_source": "",
        "suggested_visio_site": _folder_hint(ap.get("source_file") or ""),
        "suggested_visio_page": _clean(ap.get("page") or ""),
        "placement_evidence": "",
        "recommended_action": (
            "Visio-only AP — review; not auto-deleted."
        ),
        "reachability": "",
        "paired": False,
    }


def enrich_compare_result(result: dict) -> dict:
    """Mutate result rows with alignment fields; attach worklist lists."""
    visio_aps = []
    # Rebuild placement peers from paired/soft rows + unpaired_visio
    for row in result.get("all_results") or []:
        if row.get("visio_ap_name") or row.get("nearest_visio_ap_name"):
            visio_aps.append(
                {
                    "visio_ap_name": row.get("visio_ap_name") or row.get("nearest_visio_ap_name"),
                    "page": row.get("visio_page"),
                    "source_file": row.get("visio_source_file"),
                    "visio_switch": row.get("visio_switch"),
                }
            )
    for ap in result.get("unpaired_visio") or []:
        visio_aps.append(ap)

    index = build_visio_placement_index(visio_aps)
    enriched = [classify_row(r, placement_index=index) for r in (result.get("all_results") or [])]
    for row in enriched:
        annotate_soft_pair_fields(row)
    for ap in result.get("visio_only_worklist") or []:
        annotate_soft_pair_fields(ap)
    result["all_results"] = enriched

    # Refresh by_sheet lists if present
    if result.get("by_sheet"):
        for sheet, rows in list(result["by_sheet"].items()):
            keys = {(r.get("final_sheet"), r.get("final_row"), r.get("dnac_ap_name")) for r in rows}
            result["by_sheet"][sheet] = [
                r
                for r in enriched
                if (r.get("final_sheet"), r.get("final_row"), r.get("dnac_ap_name")) in keys
            ]

    if result.get("unpaired_dnac") is not None:
        result["unpaired_dnac"] = [r for r in enriched if not r.get("paired")]

    visio_only = [classify_visio_only(ap) for ap in (result.get("unpaired_visio") or [])]
    result["visio_only_worklist"] = visio_only

    # Page-local APx+IP hard-layout outliers + port spacing cosmetics (flag only)
    try:
        from modify_logic import (
            annotate_page_layout_outliers,
            annotate_port_cosmetic_flags,
        )
    except Exception:
        annotate_page_layout_outliers = None  # type: ignore
        annotate_port_cosmetic_flags = None  # type: ignore
    layout_pool = list(enriched) + list(visio_only)
    if annotate_page_layout_outliers:
        annotate_page_layout_outliers(layout_pool)
    if annotate_port_cosmetic_flags:
        annotate_port_cosmetic_flags(layout_pool)
    format_followups = [r for r in layout_pool if r.get("format_followup")]
    port_cosmetics = [r for r in layout_pool if r.get("port_cosmetic_followup")]
    result["format_followups"] = format_followups
    result["port_cosmetic_followups"] = port_cosmetics

    buckets: dict[str, list[dict]] = defaultdict(list)
    for row in enriched:
        buckets[row.get("alignment_bucket") or "REVIEW"].append(row)
    for row in visio_only:
        buckets["VISIO_ONLY_REVIEW"].append(row)
    result["alignment_buckets"] = dict(buckets)
    result["alignment_counts"] = {k: len(v) for k, v in sorted(buckets.items())}
    try:
        from story_03 import apply_story
    except ImportError:
        apply_story = None  # type: ignore
    if apply_story:
        apply_story(result)
    soft_pool = list(result.get("all_results") or []) + list(
        result.get("visio_only_worklist") or []
    )
    for row in soft_pool:
        annotate_soft_pair_fields(row)
        sb = _clean(row.get("story_bucket"))
        if sb.startswith("Review [soft"):
            row["soft_pair_category"] = sb
    result["soft_pair_rows"] = [r for r in soft_pool if _clean(r.get("soft_pair_kind"))]
    try:
        from visio_fix_03 import apply_visio_fix_plan

        apply_visio_fix_plan(result)
        try:
            from story_03 import STORY_REVIEW

            visio_only = list(result.get("visio_only_worklist") or [])
            counts: dict[str, int] = defaultdict(int)
            for row in (result.get("all_results") or []) + visio_only:
                counts[_clean(row.get("bucket") or row.get("story_bucket")) or STORY_REVIEW] += 1
            result["story_counts"] = dict(
                sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))
            )
        except ImportError:
            pass
    except ImportError:
        pass
    return result


_BUCKET_PLAIN = {
    "ALIGNED": ("Aligned — no Visio text change", "ok"),
    "AUTO_EDIT_READY": ("Auto edit ready — run step 04", "action"),
    "SWITCH_DIFF_REVIEW": ("Switch text differs — name/port OK, review switch wording", "review"),
    "ADD_TO_VISIO": (
        "Add to Visio — missing on drawing, controller up, DNAC/LLDP port known",
        "action",
    ),
    "DO_NOT_ADD_UNREACHABLE": ("Do not add — missing on Visio and controller down", "skip"),
    "ENABLE_LLDP": (
        "Enable LLDP — controller up, no DNAC/LLDP uplink neighbor",
        "action",
    ),
    "VISIO_ONLY_REVIEW": ("Visio only — on drawing, not paired to catalog", "review"),
    "SOFT_VISIO_PORT_REVIEW": (
        "Soft Visio port link — drawing suggests a port; confirm or run with --soft",
        "review",
    ),
    "VISIO_IP_VERIFY": (
        "Verify Visio IP on drawing — name paired to catalog; IP not certified",
        "review",
    ),
    "MANUAL_PORT_ON_VISIO": ("Manual port on Visio — no port text to auto-fix", "review"),
    "SOURCE_CONFLICT_REVIEW": (
        "Sources disagree on uplink — do not modify Visio; verify on-site",
        "review",
    ),
    "REACH_SPLIT_REVIEW": (
        "One source up, one source down — do not modify Visio IP or port",
        "review",
    ),
    "MAC_CONFLICT_REVIEW": (
        "Wire MAC matches no controller MAC — do not modify Visio; check on-site",
        "review",
    ),
    "IDENTITY_SPLIT_REVIEW": (
        "Same name, different IP/MAC — sibling already covers Visio; retire stale record",
        "review",
    ),
    "SAME_SOURCE_DUP_REVIEW": (
        "Same name repeated in one source — delete the duplicate controller record",
        "review",
    ),
    "REVIEW": ("Review other — needs human eyes", "review"),
}


WORKLIST_COLS = [
    "alignment_bucket",
    "human_action",
    "format_followup_tag",
    "format_layout",
    "format_page_norm",
    "format_followup_reason",
    "port_cosmetic_tag",
    "port_cosmetic_suggested",
    "port_cosmetic_reason",
    "dnac_ap_name",
    "ap_vendor",
    "visio_ap_name",
    "nearest_visio_ap_name",
    "controller_status",
    "controller_status_source",
    "reachability",
    "DNAC_reachability",
    "NCE_reachability",
    "LLDP_reachability",
    "source_conflict",
    "reach_split",
    "mac_verdict",
    "mac_conflict",
    "identity_class",
    "related_ap_names",
    "review_tag",
    "ap_sources",
    "in_DNAC",
    "in_LLDP",
    "in_NCE",
    "dnac_switch",
    "dnac_port",
    "visio_switch",
    "visio_port",
    "visio_ip",
    "ap_icon",
    "visio_layout",
    "visio_ip_read",
    "visio_ip_shape_id",
    "visio_ip_from",
    "visio_ip_geom",
    "visio_ip_pairing_status",
    "visio_ip_pairing_detail",
    "port_linkage_tier",
    "visio_ip_grade",
    "visio_ip_auto_ok",
    "DNAC_ip",
    "NCE_ip",
    "LLDP_ip",
    "trusted_ip",
    "trusted_ip_source",
    "port_status",
    "switch_status",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "suggested_visio_site",
    "suggested_visio_page",
    "placement_evidence",
    "add_to_visio_note",
    "visio_page",
    "visio_source_file",
    "ap_shape_id",
    "paired",
    "soft_hint",
]

FORMAT_FOLLOWUP_COLS = [
    "format_followup_tag",
    "format_layout",
    "format_page_norm",
    "format_followup_reason",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_page",
    "visio_source_file",
    "ap_shape_id",
    "ap_text",
    "alignment_bucket",
    "human_action",
]

SOFT_PAIR_COLS = [
    "soft_pair_category",
    "soft_pair_kind",
    "soft_path",
    "soft_hint",
    "dnac_ap_name",
    "visio_ap_name",
    "nearest_visio_ap_name",
    "visio_soft_port_link",
    "dnac_port",
    "visio_port",
    "visio_port_candidate",
    "visio_port_candidate_switch",
    "soft_port_reason",
    "port_status",
    "ap_similarity_pct",
    "name_elements_matched",
    "recommend_visio_ap_name",
    "recommend_visio_port",
    "paired",
    "alignment_bucket",
    "human_action",
    "story_bucket",
    "visio_page",
    "visio_source_file",
    "visio_pair_method",
    "port_linkage_tier",
]

PORT_COSMETIC_WORKLIST_COLS = [
    "port_cosmetic_tag",
    "visio_port",
    "port_cosmetic_suggested",
    "port_cosmetic_reason",
    "dnac_port",
    "port_status",
    "visio_ap_name",
    "dnac_ap_name",
    "visio_page",
    "visio_source_file",
    "alignment_bucket",
    "human_action",
]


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
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(48, len(col) + 2))
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(rows) + 1}"


def write_alignment_workbook(path: Path, result: dict, meta: dict | None = None) -> Path:
    """Write dedicated alignment / human worklist Excel."""
    meta = meta or {}
    if "alignment_buckets" not in result:
        enrich_compare_result(result)
    buckets = result.get("alignment_buckets") or {}
    counts = result.get("alignment_counts") or {}
    format_followups = list(result.get("format_followups") or [])
    port_cosmetics = list(result.get("port_cosmetic_followups") or [])
    all_rows = list(result.get("all_results") or []) + list(result.get("visio_only_worklist") or [])
    total = len(all_rows)
    auto_n = int(counts.get("AUTO_EDIT_READY") or 0)
    human_n = total - auto_n - int(counts.get("ALIGNED") or 0)

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "Alignment worklist — Visio vs DNAC / LLDP / NCE"
    summary["A1"].font = BOLD
    summary["A2"] = (
        "What this file is: planning view of catalog vs Visio. "
        "It does NOT edit drawings by itself."
    )
    summary["A2"].fill = FILL_NOTE
    summary.merge_cells("A2:D2")
    summary["A3"] = _clean(meta.get("stamp"))
    summary["A5"] = "Pipeline status"
    summary["A5"].font = BOLD
    summary["A6"] = f"Compared / listed APs: {total}"
    summary["A7"] = f"Already OK (Aligned): {counts.get('ALIGNED') or 0}"
    summary["A7"].fill = FILL_OK
    summary["A8"] = f"Auto-edit ready (run 04): {auto_n}"
    summary["A8"].fill = FILL_WARN
    summary["A9"] = (
        f"Switch wording only (name/port OK): {counts.get('SWITCH_DIFF_REVIEW') or 0}"
    )
    summary["A10"] = f"Need human follow-up (other buckets): {max(0, human_n)}"
    summary["A11"] = f"Visio format follow-up (page layout outliers): {len(format_followups)}"
    if format_followups:
        summary["A11"].fill = FILL_WARN
    summary["A12"] = (
        f"Port cosmetic follow-up (e.g. TE2/0/ 48 spacing): {len(port_cosmetics)}"
    )
    if port_cosmetics:
        summary["A12"].fill = FILL_WARN

    summary["A14"] = "What to do next (suggested order)"
    summary["A14"].font = BOLD
    next_steps = [
        "1. Open sheet Auto edit ready → run scripts/04_update_visio_drawings.py when ready.",
        "2. Open Add to Visio → humans add shapes (not automated).",
        "3. Open Enable LLDP → fix uplink neighbor on access switches.",
        "4. Open Switch diff review → optional switch-text cleanup (AP name/port already OK).",
        "5. Open Visio format follow-up → Visio editors align hard layout "
        "(e.g. remove forced newline before IP) with peers on the same page.",
        "6. Open Port cosmetic follow-up → Visio editors remove extra spaces "
        "(e.g. TE2/0/ 48 → TE2/0/48); flag only, not auto-edited.",
        "7. Review Visio only / Review other / Do not add as needed.",
    ]
    for i, line in enumerate(next_steps, 15):
        summary.cell(i, 1, line)

    start = 15 + len(next_steps) + 1
    summary.cell(start, 1, "Bucket").font = BOLD
    summary.cell(start, 2, "Count").font = BOLD
    summary.cell(start, 3, "Plain-English meaning").font = BOLD
    summary.cell(start, 4, "Who acts").font = BOLD
    who = {
        "ok": "None",
        "action": "Ops / auto step 04",
        "review": "Human review",
        "skip": "Usually skip",
    }
    row_i = start + 1
    for name, count in sorted(counts.items(), key=lambda x: (-x[1], x[0])):
        plain, kind = _BUCKET_PLAIN.get(name, (name, "review"))
        summary.cell(row_i, 1, name)
        cell = summary.cell(row_i, 2, count)
        summary.cell(row_i, 3, plain)
        summary.cell(row_i, 4, who.get(kind, "Human"))
        if name == "ALIGNED":
            cell.fill = FILL_OK
        elif name in {"ADD_TO_VISIO", "ENABLE_LLDP", "AUTO_EDIT_READY"}:
            cell.fill = FILL_WARN
        elif name in {"DO_NOT_ADD_UNREACHABLE", "VISIO_ONLY_REVIEW"}:
            cell.fill = FILL_BAD
        row_i += 1
    if format_followups:
        summary.cell(row_i, 1, "VISIO_FORMAT_FOLLOWUP")
        cell = summary.cell(row_i, 2, len(format_followups))
        cell.fill = FILL_WARN
        summary.cell(
            row_i,
            3,
            "Page-local APx+IP hard layout differs from peers (data often OK)",
        )
        summary.cell(row_i, 4, "Visio editor")
        row_i += 1
    if port_cosmetics:
        summary.cell(row_i, 1, "PORT_COSMETIC_SPACING")
        cell = summary.cell(row_i, 2, len(port_cosmetics))
        cell.fill = FILL_WARN
        summary.cell(
            row_i,
            3,
            "Visio port has extra spaces (e.g. TE2/0/ 48); identity often already OK",
        )
        summary.cell(row_i, 4, "Visio editor")

    # Optional: top pages with format follow-ups
    if format_followups:
        row_i += 2
        summary.cell(row_i, 1, "Top pages with format follow-ups").font = BOLD
        row_i += 1
        top = Counter(
            (
                f"{_clean(r.get('visio_source_file'))} | {_clean(r.get('visio_page'))}"
                for r in format_followups
            )
        )
        for label, n in top.most_common(8):
            summary.cell(row_i, 1, label)
            summary.cell(row_i, 2, n)
            row_i += 1

    summary.column_dimensions["A"].width = 72
    summary.column_dimensions["B"].width = 12
    summary.column_dimensions["C"].width = 70
    summary.column_dimensions["D"].width = 18

    _write_sheet(wb, "All alignment", all_rows, WORKLIST_COLS)
    for key, title in (
        ("ADD_TO_VISIO", "Add to Visio"),
        ("DO_NOT_ADD_UNREACHABLE", "Do not add"),
        ("ENABLE_LLDP", "Enable LLDP"),
        ("VISIO_ONLY_REVIEW", "Visio only"),
        ("SOURCE_CONFLICT_REVIEW", "Source conflict"),
        ("REACH_SPLIT_REVIEW", "One up one down"),
        ("MAC_CONFLICT_REVIEW", "MAC conflict"),
        ("IDENTITY_SPLIT_REVIEW", "Same name IP-MAC split"),
        ("SAME_SOURCE_DUP_REVIEW", "Same-source name repeat"),
        ("AUTO_EDIT_READY", "Auto edit ready"),
        ("MANUAL_PORT_ON_VISIO", "Manual port on Visio"),
        ("SWITCH_DIFF_REVIEW", "Switch diff review"),
        ("ALIGNED", "Aligned"),
        ("REVIEW", "Review other"),
    ):
        _write_sheet(wb, title, buckets.get(key) or [], WORKLIST_COLS)
    _write_sheet(wb, "Visio format follow-up", format_followups, FORMAT_FOLLOWUP_COLS)
    _write_sheet(wb, "Port cosmetic follow-up", port_cosmetics, PORT_COSMETIC_WORKLIST_COLS)

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
        return path
    except PermissionError:
        from datetime import datetime

        alt = path.with_name(f"{path.stem}_{datetime.now().strftime('%H%M%S')}{path.suffix}")
        wb.save(alt)
        return alt


def write_alignment_logs(stem: Path, result: dict, meta: dict | None = None) -> tuple[Path, Path]:
    meta = meta or {}
    if "alignment_buckets" not in result:
        enrich_compare_result(result)
    format_followups = list(result.get("format_followups") or [])
    port_cosmetics = list(result.get("port_cosmetic_followups") or [])
    payload = {
        "generated_at": meta.get("stamp"),
        "purpose": "Alignment record: what differs between Visio and DNAC/LLDP/NCE",
        "counts": result.get("alignment_counts") or {},
        "format_followup_count": len(format_followups),
        "port_cosmetic_count": len(port_cosmetics),
        "notes": meta.get("notes") or [],
        "format_followups": [
            {
                "format_followup_tag": r.get("format_followup_tag"),
                "format_layout": r.get("format_layout"),
                "format_page_norm": r.get("format_page_norm"),
                "format_followup_reason": r.get("format_followup_reason"),
                "visio_ap_name": r.get("visio_ap_name") or r.get("nearest_visio_ap_name"),
                "dnac_ap_name": r.get("dnac_ap_name"),
                "visio_page": r.get("visio_page"),
                "visio_source_file": r.get("visio_source_file"),
                "ap_shape_id": r.get("ap_shape_id"),
            }
            for r in format_followups
        ],
        "port_cosmetic_followups": [
            {
                "port_cosmetic_tag": r.get("port_cosmetic_tag"),
                "visio_port": r.get("visio_port"),
                "port_cosmetic_suggested": r.get("port_cosmetic_suggested"),
                "port_cosmetic_reason": r.get("port_cosmetic_reason"),
                "dnac_port": r.get("dnac_port"),
                "visio_ap_name": r.get("visio_ap_name") or r.get("nearest_visio_ap_name"),
                "dnac_ap_name": r.get("dnac_ap_name"),
                "visio_page": r.get("visio_page"),
                "visio_source_file": r.get("visio_source_file"),
            }
            for r in port_cosmetics
        ],
        "buckets": {
            name: [
                {
                    "alignment_bucket": r.get("alignment_bucket"),
                    "dnac_ap_name": r.get("dnac_ap_name"),
                    "visio_ap_name": r.get("visio_ap_name") or r.get("nearest_visio_ap_name"),
                    "controller_status": r.get("controller_status"),
                    "controller_status_source": r.get("controller_status_source"),
                    "human_action": r.get("human_action"),
                    "suggested_visio_site": r.get("suggested_visio_site"),
                    "suggested_visio_page": r.get("suggested_visio_page"),
                    "dnac_switch": r.get("dnac_switch"),
                    "dnac_port": r.get("dnac_port"),
                    "visio_source_file": r.get("visio_source_file"),
                    "visio_page": r.get("visio_page"),
                    "format_followup_tag": r.get("format_followup_tag"),
                    "format_layout": r.get("format_layout"),
                    "format_page_norm": r.get("format_page_norm"),
                    "port_cosmetic_tag": r.get("port_cosmetic_tag"),
                }
                for r in rows
            ]
            for name, rows in (result.get("alignment_buckets") or {}).items()
        },
    }
    stem = Path(stem)
    stem.parent.mkdir(parents=True, exist_ok=True)
    json_path = stem.with_suffix(".json")
    txt_path = stem.with_suffix(".txt")
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    lines = [
        f"Alignment worklist — {meta.get('stamp') or ''}",
        "Visio vs DNAC / LLDP / NCE",
        "",
        "Counts:",
    ]
    for name, count in sorted((result.get("alignment_counts") or {}).items()):
        plain = _BUCKET_PLAIN.get(name, (name, ""))[0]
        lines.append(f"  {name}: {count}  ({plain})")
    lines.append(f"  VISIO_FORMAT_FOLLOWUP: {len(format_followups)}")
    lines.append(f"  PORT_COSMETIC_SPACING: {len(port_cosmetics)}")
    lines.append("")
    if format_followups:
        lines.append(f"## VISIO_FORMAT_FOLLOWUP ({len(format_followups)})")
        for r in format_followups[:500]:
            ap = r.get("visio_ap_name") or r.get("dnac_ap_name") or "?"
            lines.append(
                f"- {ap} | {r.get('visio_page')} | {r.get('format_layout')} "
                f"vs norm {r.get('format_page_norm')}: {r.get('format_followup_reason')}"
            )
        lines.append("")
    if port_cosmetics:
        lines.append(f"## PORT_COSMETIC_SPACING ({len(port_cosmetics)})")
        for r in port_cosmetics[:500]:
            ap = r.get("visio_ap_name") or r.get("dnac_ap_name") or "?"
            lines.append(
                f"- {ap} | {r.get('visio_page')} | {r.get('visio_port')!r} → "
                f"{r.get('port_cosmetic_suggested')!r}"
            )
        lines.append("")
    for name in (
        "ADD_TO_VISIO",
        "DO_NOT_ADD_UNREACHABLE",
        "ENABLE_LLDP",
        "VISIO_ONLY_REVIEW",
        "AUTO_EDIT_READY",
        "MANUAL_PORT_ON_VISIO",
    ):
        rows = (result.get("alignment_buckets") or {}).get(name) or []
        if not rows:
            continue
        lines.append(f"## {name} ({len(rows)})")
        for r in rows[:500]:
            ap = r.get("dnac_ap_name") or r.get("visio_ap_name") or "?"
            lines.append(f"- {ap}: {r.get('human_action')}")
        if len(rows) > 500:
            lines.append(f"  ... and {len(rows) - 500} more")
        lines.append("")
    txt_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return json_path, txt_path


_LIGHT_HEADER_FILLS = frozenset({"FFF2CC", "D9D9D9", "FCE4D6", "EDEDED"})


def _header_font_for_fill(hex_color: str) -> Font:
    if hex_color.upper() in _LIGHT_HEADER_FILLS:
        return Font(bold=True, color="000000")
    return Font(bold=True, color="FFFFFF")


def _build_col_header_map(
    groups: tuple[tuple[str, str, tuple[str, ...]], ...],
) -> dict[str, tuple[str, str]]:
    out: dict[str, tuple[str, str]] = {}
    for title, color, names in groups:
        for name in names:
            out[name] = (title, color)
    return out


def _iter_merged_header_groups(
    cols: list[str],
    col_map: dict[str, tuple[str, str]],
) -> list[tuple[str, str, list[str]]]:
    default = ("Other", "D9D9D9")
    groups: list[tuple[str, str, list[str]]] = []
    for col in cols:
        title, color = col_map.get(col, default)
        if groups and groups[-1][0] == title and groups[-1][1] == color:
            groups[-1][2].append(col)
        else:
            groups.append((title, color, [col]))
    return groups


def write_03_grouped_table(
    ws,
    rows: list[dict],
    cols: list[str],
    col_map: dict[str, tuple[str, str]],
    *,
    cell_value,
) -> None:
    """Row 1 = merged group banners; row 2 = column names; data from row 3."""
    groups = _iter_merged_header_groups(cols, col_map)
    col_start = 1
    for title, color, group_cols in groups:
        n = len(group_cols)
        col_end = col_start + n - 1
        fill = PatternFill("solid", fgColor=color)
        hfont = _header_font_for_fill(color)
        if n > 1:
            ws.merge_cells(start_row=1, start_column=col_start, end_row=1, end_column=col_end)
        top = ws.cell(1, col_start, title)
        top.fill = fill
        top.font = hfont
        top.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for merge_col in range(col_start, col_end + 1):
            if merge_col != col_start:
                extra = ws.cell(1, merge_col)
                extra.fill = fill
        for i, col in enumerate(group_cols):
            ci = col_start + i
            sub = ws.cell(2, ci, col)
            sub.fill = fill
            sub.font = hfont
            sub.alignment = Alignment(vertical="center", wrap_text=True)
        col_start = col_end + 1

    for ri, row in enumerate(rows, 3):
        for ci, col in enumerate(cols, 1):
            ws.cell(ri, ci, cell_value(row.get(col, "")))

    for i, col in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(46, max(14, len(col) + 2))
    ws.freeze_panes = "A3"
    if cols:
        last_row = max(len(rows) + 2, 2)
        ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}{last_row}"


MAIN_03_BANNER_GROUPS: tuple[tuple[str, str, tuple[str, ...]], ...] = (
    (
        "What to do first",
        "1F4E79",
        ("bucket", "controller_tags", "compare_flags", "migration_confidence", "story_detail"),
    ),
    (
        "Planned Visio text fix (step 04)",
        "375623",
        (
            "visio_fix_ready",
            "visio_problem_types",
            "visio_fix_ap_name",
            "visio_fix_ip",
            "visio_fix_port",
            "visio_fix_note",
        ),
    ),
    (
        "Compared to last catalog run",
        "BF8F00",
        (
            "catalog_delta",
            "delta_status",
            "delta_ap_name",
            "delta_ip",
            "delta_port",
            "prior_run_at",
        ),
    ),
    (
        "Which AP (catalog ↔ Visio)",
        "7F7F7F",
        (
            "dnac_ap_name",
            "DNAC_name",
            "NCE_name",
            "LLDP_name",
            "visio_ap_name",
            "same_ip_visio_name",
            "paired",
        ),
    ),
    (
        "Up or down (controllers & LLDP)",
        "7030A0",
        (
            "controller_status",
            "controller_status_source",
            "DNAC_reachability",
            "NCE_reachability",
            "LLDP_reachability",
            "in_DNAC",
            "in_NCE",
            "in_LLDP",
        ),
    ),
    (
        "Controller lifecycle tags (per source)",
        "C65911",
        ("DNAC_tags", "NCE_tags", "LLDP_tags"),
    ),
    (
        "IP addresses",
        "2E75B6",
        (
            "trusted_ip",
            "visio_ip",
            "DNAC_ip",
            "NCE_ip",
            "LLDP_ip",
            "DNAC_mac",
            "NCE_mac",
            "LLDP_mac",
        ),
    ),
    (
        "Ports on drawing vs catalog",
        "808000",
        ("dnac_port", "visio_port", "port_status", "lldp_contradiction", "source_identity_mismatch"),
    ),
    (
        "Migration twin",
        "44546A",
        ("migration_with", "place_match", "description_note"),
    ),
    (
        "Compared to last Visio inventory",
        "E2A03F",
        ("visio_inventory_delta",),
    ),
    (
        "Export collection days",
        "C00000",
        ("dnac_export_day", "nce_export_day", "lldp_export_day"),
    ),
    ("Where on the drawing", "A6A6A6", ("visio_page", "visio_source_file")),
    ("Technical class (for step 05)", "404040", ("alignment_bucket", "human_action")),
    (
        "Compare match quality",
        "757575",
        (
            "match",
            "ap_similarity_pct",
            "switch_status",
            "source_conflict",
            "mac_conflict",
            "identity_class",
        ),
    ),
    (
        "Suggested Visio name/port",
        "548235",
        (
            "recommend_visio_ap_name",
            "recommend_visio_port",
            "visio_pair_method",
            "port_linkage_tier",
        ),
    ),
    (
        "Soft hints (confirm on drawing)",
        "FFF2CC",
        (
            "soft_hint",
            "soft_pair_category",
            "soft_pair_kind",
            "nearest_visio_ap_name",
            "soft_path",
            "visio_soft_port_link",
            "visio_port_candidate",
            "visio_port_candidate_switch",
            "soft_port_reason",
        ),
    ),
    ("Trace to source row", "D9D9D9", ("final_sheet", "final_row")),
)

MAIN_03_COL_HEADER = _build_col_header_map(MAIN_03_BANNER_GROUPS)

CHANGES_PRIOR_BANNER_GROUPS: tuple[tuple[str, str, tuple[str, ...]], ...] = (
    (
        "Which AP (catalog ↔ Visio)",
        "7F7F7F",
        ("dnac_ap_name", "visio_ap_name", "bucket"),
    ),
    (
        "Compared to last catalog run",
        "BF8F00",
        (
            "prior_run_at",
            "catalog_delta",
            "delta_status",
            "delta_ap_name",
            "delta_ip",
            "delta_port",
        ),
    ),
    ("Technical class (for step 05)", "404040", ("alignment_bucket",)),
)

CHANGES_PRIOR_COL_HEADER = _build_col_header_map(CHANGES_PRIOR_BANNER_GROUPS)

VISIO_INV_DELTA_BANNER_GROUPS: tuple[tuple[str, str, tuple[str, ...]], ...] = (
    ("Visio name on drawing", "A6A6A6", ("visio_ap_name",)),
    ("Catalog AP name", "7F7F7F", ("dnac_ap_name",)),
    ("Compared to last Visio inventory", "E2A03F", ("visio_inventory_delta",)),
)

VISIO_INV_DELTA_COL_HEADER = _build_col_header_map(VISIO_INV_DELTA_BANNER_GROUPS)

SOFT_PAIR_BANNER_GROUPS: tuple[tuple[str, str, tuple[str, ...]], ...] = (
    (
        "Why this soft row",
        "FFF2CC",
        ("soft_pair_category", "soft_pair_kind", "soft_path", "soft_hint"),
    ),
    (
        "Which AP (catalog ↔ Visio)",
        "7F7F7F",
        ("dnac_ap_name", "visio_ap_name", "nearest_visio_ap_name"),
    ),
    (
        "Soft port hint",
        "808000",
        (
            "visio_soft_port_link",
            "dnac_port",
            "visio_port",
            "visio_port_candidate",
            "visio_port_candidate_switch",
            "soft_port_reason",
            "port_status",
        ),
    ),
    ("Match strength", "757575", ("ap_similarity_pct", "name_elements_matched")),
    (
        "Suggested Visio name/port",
        "548235",
        ("recommend_visio_ap_name", "recommend_visio_port"),
    ),
    ("Paired on drawing?", "2E75B6", ("paired",)),
    (
        "Technical class & story",
        "404040",
        ("alignment_bucket", "human_action", "story_bucket"),
    ),
    (
        "Where on the drawing",
        "A6A6A6",
        ("visio_page", "visio_source_file", "visio_pair_method", "port_linkage_tier"),
    ),
)

SOFT_PAIR_COL_HEADER = _build_col_header_map(SOFT_PAIR_BANNER_GROUPS)


def write_03_report(path: Path, result: dict, stats: dict, save_fn) -> Path:
    """Single 03 workbook. Column ``bucket`` is the label to act on."""
    from story_03 import (
        STORY_ACTIVE,
        STORY_ALIGNED,
        STORY_BOTH_UP,
        STORY_SHARED_IP_MIGRATION_LIVE,
        STORY_REVIEW_WEAK_GLUE,
        STORY_CHECK_TAG,
        STORY_DEAD,
        STORY_ENABLE_LLDP,
        STORY_MIGRATION_NEW,
        STORY_MIGRATION_NEW_POTENTIAL,
        STORY_MIGRATION_OLD,
        STORY_MIGRATION_OLD_POTENTIAL,
        STORY_MIGRATION_SAME_ROW,
        STORY_MIGRATION_BOTH_OFFLINE,
        STORY_PENDING_VISIO,
        STORY_REVIEW,
        STORY_REVIEW_STATUS_SPLIT,
        STORY_REVIEW_SOURCE_IDENTITY,
        STORY_REVIEW_SAME_IP_VISIO_NAME,
        STORY_SOFT_NAME_AND_PORT,
        STORY_SOFT_NAME_PAIR,
        STORY_SOFT_VISIO_PORT,
        STORY_VISIO_ONLY,
    )
    note = PatternFill("solid", fgColor="DEEBF7")
    main_cols = [
        "bucket",
        "controller_tags",
        "compare_flags",
        "DNAC_tags",
        "NCE_tags",
        "LLDP_tags",
        "reach_split",
        "migration_confidence",
        "visio_fix_ready",
        "visio_problem_types",
        "visio_fix_ap_name",
        "visio_fix_ip",
        "visio_fix_port",
        "visio_fix_note",
        "story_detail",
        "catalog_delta",
        "delta_status",
        "delta_ap_name",
        "delta_ip",
        "delta_port",
        "prior_run_at",
        "dnac_ap_name",
        "DNAC_name",
        "NCE_name",
        "LLDP_name",
        "visio_ap_name",
        "same_ip_visio_name",
        "paired",
        "controller_status",
        "controller_status_source",
        "DNAC_reachability",
        "NCE_reachability",
        "LLDP_reachability",
        "in_DNAC",
        "in_NCE",
        "in_LLDP",
        "trusted_ip",
        "visio_ip",
        "ap_icon",
        "visio_layout",
        "DNAC_ip",
        "NCE_ip",
        "LLDP_ip",
        "DNAC_mac",
        "NCE_mac",
        "LLDP_mac",
        "dnac_port",
        "visio_port",
        "port_status",
        "lldp_contradiction",
        "source_identity_mismatch",
        "migration_with",
        "place_match",
        "description_note",
        "visio_inventory_delta",
        "dnac_export_day",
        "nce_export_day",
        "lldp_export_day",
        "visio_page",
        "visio_source_file",
        "alignment_bucket",
        "human_action",
        "match",
        "ap_similarity_pct",
        "switch_status",
        "source_conflict",
        "mac_conflict",
        "identity_class",
        "recommend_visio_ap_name",
        "recommend_visio_port",
        "visio_pair_method",
        "port_linkage_tier",
        "soft_hint",
        "soft_pair_category",
        "soft_pair_kind",
        "nearest_visio_ap_name",
        "soft_path",
        "visio_soft_port_link",
        "visio_port_candidate",
        "visio_port_candidate_switch",
        "soft_port_reason",
        "final_sheet",
        "final_row",
    ]
    front = main_cols[: main_cols.index("alignment_bucket")]
    sheets = (
        ("Migration old", STORY_MIGRATION_OLD),
        ("Migration new", STORY_MIGRATION_NEW),
        ("Potential mig old", STORY_MIGRATION_OLD_POTENTIAL),
        ("Potential mig new", STORY_MIGRATION_NEW_POTENTIAL),
        ("Migration same row", STORY_MIGRATION_SAME_ROW),
        ("Migration both offline", STORY_MIGRATION_BOTH_OFFLINE),
        ("Dead AP", STORY_DEAD),
        ("Active add Visio", STORY_ACTIVE),
        ("Check Visio tag", STORY_CHECK_TAG),
        ("Enable LLDP", STORY_ENABLE_LLDP),
        ("Visio only", STORY_VISIO_ONLY),
        ("Review both up", STORY_BOTH_UP),
        ("Review shared IP mig", STORY_SHARED_IP_MIGRATION_LIVE),
        ("Review weak link", STORY_REVIEW_WEAK_GLUE),
        ("Review status split", STORY_REVIEW_STATUS_SPLIT),
        ("Review source identity", STORY_REVIEW_SOURCE_IDENTITY),
        ("Review same IP Visio name", STORY_REVIEW_SAME_IP_VISIO_NAME),
        ("Aligned", STORY_ALIGNED),
        ("Pending Visio edit", STORY_PENDING_VISIO),
        ("Soft name pair", STORY_SOFT_NAME_PAIR),
        ("Soft port link", STORY_SOFT_VISIO_PORT),
        ("Soft name and port", STORY_SOFT_NAME_AND_PORT),
        ("Review", STORY_REVIEW),
    )

    def cell_value(value):
        if isinstance(value, bool):
            return "yes" if value else "no"
        if isinstance(value, (dict, list, set)):
            return ""
        return "" if value is None else value

    def write_table(ws, rows: list[dict], cols: list[str], col_map: dict[str, tuple[str, str]]) -> None:
        write_03_grouped_table(ws, rows, cols, col_map, cell_value=cell_value)

    pool = list(result.get("all_results") or []) + list(result.get("visio_only_worklist") or [])
    for row in pool:
        if not row.get("bucket"):
            row["bucket"] = row.get("story_bucket") or ""

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "03 catalog vs Visio"
    summary["A1"].font = BOLD
    summary["A2"] = (
        "Use column bucket for what to do now; catalog_delta columns compare name/IP/port/status vs prior run only. "
        "migration_confidence (firm/potential) applies on migration buckets only. "
        "visio_fix_ready=yes (green columns on All APs) flags step 04 text fixes, usually with Aligned or Pending. "
        "alignment_bucket is the technical class for step 05. "
        "Row 1 = colored group, row 2 = field name."
    )
    summary["A2"].fill = note
    summary.merge_cells("A2:D2")
    summary["A4"] = "Bucket"
    summary["B4"] = "Count"
    summary["C4"] = "No Visio text problem"
    summary["D4"] = "Visio text problem (planned)"
    summary["A4"].font = BOLD
    summary["B4"].font = BOLD
    summary["C4"].font = BOLD
    summary["D4"].font = BOLD
    story_visio_health = result.get("story_visio_text_health") or {}
    row_i = 5
    for name, count in (result.get("story_counts") or {}).items():
        summary.cell(row_i, 1, name)
        summary.cell(row_i, 2, count)
        health = story_visio_health.get(name) or {}
        summary.cell(row_i, 3, health.get("ok", 0))
        summary.cell(row_i, 4, health.get("problem", 0))
        row_i += 1
    pool_for_counts = list(result.get("all_results") or []) + list(
        result.get("visio_only_worklist") or []
    )
    enable_sheet_n = sum(
        1
        for row in pool_for_counts
        if _clean(row.get("story_bucket")).startswith("Enable LLDP")
        or _clean(row.get("bucket")).startswith("Enable LLDP")
    )
    missing_icon_n = sum(
        1
        for row in pool_for_counts
        if "missing AP icon" in _clean(row.get("bucket"))
    )
    catalog_n = sum(1 for row in pool_for_counts if _clean(row.get("dnac_ap_name")))
    visio_only_n = sum(
        1
        for row in pool_for_counts
        if not _clean(row.get("dnac_ap_name")) and _clean(row.get("visio_ap_name"))
    )
    row_i += 1
    summary.cell(row_i, 1, "Enable LLDP sheet rows").font = BOLD
    summary.cell(row_i, 2, enable_sheet_n)
    row_i += 1
    summary.cell(row_i, 1, "  of which missing AP icon")
    summary.cell(row_i, 2, missing_icon_n)
    row_i += 1
    summary.cell(
        row_i,
        1,
        "Enable LLDP Summary count uses the full bucket. The Enable LLDP sheet also includes the missing-icon rows.",
    )
    summary.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=4)
    row_i += 1
    summary.cell(row_i, 1, "All APs rows").font = BOLD
    summary.cell(row_i, 2, len(pool_for_counts))
    row_i += 1
    summary.cell(row_i, 1, "  catalog rows")
    summary.cell(row_i, 2, catalog_n)
    row_i += 1
    summary.cell(row_i, 1, "  Visio-only rows")
    summary.cell(row_i, 2, visio_only_n)
    row_i += 1
    summary.cell(
        row_i,
        1,
        "03 All APs includes catalog rows and Visio-only rows. 04 All APs is the catalog action list.",
    )
    summary.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=4)
    row_i += 2
    summary.cell(row_i, 1, "Controller export collection day").font = BOLD
    row_i += 1
    export_status = _clean(result.get("export_collection_status") or "unknown").lower()
    export_note = _clean(result.get("mixed_export_summary") or "")
    if not export_note:
        export_note = (
            "DNAC / NCE / LLDP export collection day unknown (re-run step 01)."
        )
        export_status = "unknown"
    export_cell = summary.cell(row_i, 1, export_note)
    export_cell.alignment = Alignment(wrap_text=True, vertical="top")
    summary.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=4)
    export_fill = FILL_OK if export_status == "same" else FILL_BAD if export_status == "mixed" else FILL_WARN
    export_cell.fill = export_fill
    if export_status == "mixed":
        row_i += 1
        hint = summary.cell(
            row_i,
            1,
            "compare_flags shows mixed export days only on rows that use LLDP and DNAC/NCE "
            "(or status split / LLDP contradicts a source). Run-level warning stays above.",
        )
        hint.alignment = Alignment(wrap_text=True, vertical="top")
        summary.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=4)
        row_i += 1
    row_i += 1
    folder_warnings = [
        str(item).strip()
        for item in (result.get("drawing_folder_warnings") or [])
        if str(item).strip()
    ]
    summary.cell(row_i, 1, "Site folders with more than one unmarked drawing").font = BOLD
    row_i += 1
    if folder_warnings:
        for warning in folder_warnings:
            cell = summary.cell(row_i, 1, warning)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.fill = FILL_WARN
            summary.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=4)
            row_i += 1
        hold = summary.cell(
            row_i,
            1,
            "Those site folders still have more than one unmarked drawing. Mark or remove the older drawing when you can. Apply still writes the ready rows on the drawings that were read.",
        )
        hold.alignment = Alignment(wrap_text=True, vertical="top")
        summary.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=4)
        row_i += 1
    else:
        summary.cell(row_i, 1, "None. Each site folder read for this compare has one unmarked drawing.")
        row_i += 1
    row_i += 1
    cd = result.get("catalog_delta_counts") or {}
    summary.cell(row_i, 1, "Vs prior Record run").font = BOLD
    row_i += 1
    if not cd:
        summary.cell(row_i, 1, "No prior Record yet. The next 03 run compares status, name, IP, and port.")
        row_i += 2
    else:
        summary.cell(row_i, 1, result.get("prior_run_at") or "")
        row_i += 1
        for label, key in (
            ("Changed (status / name / IP / port)", "changed"),
            ("New since prior", "new"),
            ("Removed since prior", "removed"),
            ("Unchanged", "same"),
        ):
            summary.cell(row_i, 1, label)
            summary.cell(row_i, 2, cd.get(key, 0))
            row_i += 1
        row_i += 1
    vfc = result.get("visio_fix_type_counts") or {}
    vready = int(result.get("visio_fix_ready_count") or 0)
    if vready or vfc:
        summary.cell(row_i, 1, "Visio fix ready (04)").font = BOLD
        row_i += 1
        summary.cell(row_i, 1, "Rows flagged visio_fix_ready")
        summary.cell(row_i, 2, vready)
        row_i += 1
        pending_ready = int(result.get("visio_fix_ready_pending") or 0)
        pending_count = int(result.get("pending_count") or 0)
        pending_not_ready = int(result.get("pending_not_ready_count") or 0)
        ready_other = result.get("visio_fix_ready_other") or {}
        summary.cell(row_i, 1, "Pending to modify in Visio")
        summary.cell(row_i, 2, pending_count)
        row_i += 1
        summary.cell(row_i, 1, "  Pending and visio_fix_ready")
        summary.cell(row_i, 2, pending_ready)
        row_i += 1
        summary.cell(row_i, 1, "  Pending, step 04 will not write")
        summary.cell(row_i, 2, pending_not_ready)
        row_i += 1
        other_total = sum(int(v or 0) for v in ready_other.values())
        summary.cell(row_i, 1, "  visio_fix_ready, bucket is not Pending")
        summary.cell(row_i, 2, other_total)
        row_i += 1
        for bucket_name, count in sorted(ready_other.items()):
            summary.cell(row_i, 1, f"    {bucket_name}")
            summary.cell(row_i, 2, int(count or 0))
            row_i += 1
        for label, key in (
            ("ap_name", "ap_name"),
            ("ap_ip", "ap_ip"),
            ("ap_port", "ap_port"),
            ("path_separators", "path_separators"),
        ):
            summary.cell(row_i, 1, f"  problem: {label}")
            summary.cell(row_i, 2, vfc.get(key, 0))
            row_i += 1
        row_i += 1
    summary.cell(row_i, 1, "Pairing counts").font = BOLD
    row_i += 1
    for sheet, item in (stats or {}).items():
        summary.cell(row_i, 1, sheet)
        summary.cell(row_i, 2, item.get("paired"))
        summary.cell(row_i, 3, item.get("dnac_names"))
        row_i += 1
    soft_n = len(result.get("soft_pair_rows") or [])
    if soft_n:
        summary.cell(row_i, 1, "Soft pairs (name / port hints)").font = BOLD
        row_i += 1
        summary.cell(row_i, 1, "Rows on Soft pairs sheet")
        summary.cell(row_i, 2, soft_n)
        row_i += 2
    summary.column_dimensions["A"].width = 78
    summary.column_dimensions["B"].width = 16

    write_table(wb.create_sheet("All APs"), pool, main_cols, MAIN_03_COL_HEADER)
    for title, bucket in sheets:
        write_table(
            wb.create_sheet(title[:31]),
            [r for r in pool if r.get("bucket") == bucket or r.get("story_bucket") == bucket],
            front,
            MAIN_03_COL_HEADER,
        )
    write_table(
        wb.create_sheet("Visio fix ready"),
        [
            r
            for r in pool
            if str(r.get("visio_fix_ready") or "").lower() in {"yes", "y", "true", "1"}
        ],
        front,
        MAIN_03_COL_HEADER,
    )
    write_table(
        wb.create_sheet("LLDP contradicts"),
        [r for r in pool if _clean(r.get("lldp_contradiction"))],
        front,
        MAIN_03_COL_HEADER,
    )
    changes = []
    for row in result.get("catalog_delta_rows") or []:
        item = dict(row)
        item["bucket"] = item.get("bucket") or item.get("story_bucket") or ""
        changes.append(item)
    write_table(
        wb.create_sheet("Changes vs prior"),
        changes,
        [
            "dnac_ap_name",
            "visio_ap_name",
            "bucket",
            "prior_run_at",
            "catalog_delta",
            "delta_status",
            "delta_ap_name",
            "delta_ip",
            "delta_port",
            "alignment_bucket",
        ],
        CHANGES_PRIOR_COL_HEADER,
    )
    write_table(
        wb.create_sheet("Visio inventory delta"),
        list(result.get("visio_inventory_delta") or []),
        ["visio_ap_name", "dnac_ap_name", "visio_inventory_delta"],
        VISIO_INV_DELTA_COL_HEADER,
    )
    soft_rows = list(result.get("soft_pair_rows") or [])
    for r in soft_rows:
        if not r.get("bucket"):
            r["bucket"] = r.get("story_bucket") or r.get("soft_pair_category") or ""
    write_table(wb.create_sheet("Soft pairs"), soft_rows, SOFT_PAIR_COLS, SOFT_PAIR_COL_HEADER)
    return save_fn(wb, Path(path))
