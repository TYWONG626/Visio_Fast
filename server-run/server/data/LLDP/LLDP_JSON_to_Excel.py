# -*- coding: utf-8 -*-
"""LLDP_JSON_to_Excel — convert any lldp-job JSON to Excel (same layout as LLDP_job_65.xlsx).

Supports both schemas:
  - Flat collector job:  { "collector_job_id", "devices": [...] }
  - Export wrapper:      { "collection_job_id", "lldp_document": { "devices": [...] } }

Usage
-----
  python LLDP_JSON_to_Excel.py
      → prompts for JSON file name (e.g. lldp-job-65.json or lldp-job-217.json)

  python LLDP_JSON_to_Excel.py --json lldp-job-217.json
  python LLDP_JSON_to_Excel.py --json lldp-job-217.json --out LLDP_job_217.xlsx
  python LLDP_JSON_to_Excel.py --json lldp-job-65.json --switch-map PATH.xlsx

Switch name
-----------
The job JSON has the switch IP (target_ip) but not the hostname. Each run
fills Switch name from the NCE and DNAC folders beside this LLDP folder
(Access / core / aggregation — not AP rows), then remembers every
IP in switch_ip_names.json. A later JSON still receives names learned before.
--switch-map still overrides those names.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
SWITCH_CACHE = HERE / "switch_ip_names.json"
DEFAULT_SWITCH_MAP = HERE / "lldp-job-65_with_switch_name_power.xlsx"
IP_RE = re.compile(r"^\d{1,3}(?:\.\d{1,3}){3}$")
AP_TOKEN_RE = re.compile(r"(?i)(?:^|[_/\-])AP(?:[-_]?\d{1,3}|_[A-Za-z])")
STACK_MEMBER_RE = re.compile(r"(?i)[_-]stacking[-_]?\d+$")
NAME_HEADERS = ("name", "hostname", "device name", "switch name")
IP_HEADERS = (
    "manage ip address",
    "manage ip",
    "public network ip address",
    "ip address",
    "switch ip",
    "ip",
)

BOLD = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
NOTE_FILL = PatternFill("solid", fgColor="DEEBF7")

IFACE_HEADER_RE = re.compile(
    r"(?m)^(?P<iface>\S+) has (?P<count>\d+) neighbor\(s\)(?P<colon>:)?\s*$"
)
FIELD_RE = re.compile(r"^(?P<key>[A-Za-z][A-Za-z0-9 /()_.+-]*?)\s*:\s*(?P<val>.*)$")

RAW_FIELD_MAP = {
    "Neighbor index": "neighbor_index",
    "Chassis type": "chassis_id_type",
    "Chassis ID": "chassis_id",
    "Port ID subtype": "remote_interface_id_type",
    "Port ID": "remote_interface",
    "Port description": "port_description",
    "System name": "system_name",
    "System description": "system_description",
    "System capabilities supported": "capabilities_supported",
    "System capabilities enabled": "capabilities_enabled",
    "Management address type": "management_address_type",
    "Management address": "management_address",
    "Expired time": "expires_in_seconds",
    "Port VLAN ID(PVID)": "port_vlan_id",
    "Port and Protocol VLAN ID(PPVID)": "ppvid",
    "Port and Protocol VLAN supported": "ppvlan_supported",
    "Port and Protocol VLAN enabled": "ppvlan_enabled",
    "Auto-negotiation supported": "autoneg_supported",
    "Auto-negotiation enabled": "autoneg_enabled",
    "OperMau": "oper_mau",
    "Link aggregation supported": "lag_supported",
    "Link aggregation enabled": "lag_enabled",
    "Aggregation port ID": "lag_port_id",
    "Maximum frame Size": "max_frame_size",
    "Discovered time": "discovered_at",
    "Power port class": "power_port_class",
    "PSE power supported": "pse_power_supported",
    "PSE power enabled": "pse_power_enabled",
    "PSE pairs control ability": "pse_pairs_control_ability",
    "Power pairs": "power_pairs",
    "Port power classification": "port_power_classification",
    "Power type": "power_type",
    "Power source": "power_source",
    "Power priority": "power_priority",
    "PD requested power value": "pd_requested_power_value",
    "PSE allocated power value": "pse_allocated_power_value",
    "PD requested power mode A value": "pd_requested_power_mode_a_value",
    "PD requested power mode B value": "pd_requested_power_mode_b_value",
    "Power class ext": "power_class_ext",
    "Power type ext": "power_type_ext",
    "PSE allocated power mode A value": "pse_allocated_power_mode_a_value",
    "PSE allocated power mode B value": "pse_allocated_power_mode_b_value",
    "PSE maximum available power": "pse_maximum_available_power",
    "PSE power pairs ext": "pse_power_pairs_ext",
    "PSE powering status": "pse_powering_status",
    "PSE Autoclass support": "pse_autoclass_support",
    "PD 4PID": "pd_4pid",
    "PD Load": "pd_load",
    "PD powered status": "pd_powered_status",
    "Dual-signature power Classx mode A": "dual_signature_power_classx_mode_a",
    "Dual-signature power Classx mode B": "dual_signature_power_classx_mode_b",
    "Power down request": "power_down_request",
    "Power down time": "power_down_time",
    "Power capability": "power_capability",
    "Power-up mode": "power_up_mode",
}

POWER_KEYS = [
    "power_type",
    "power_source",
    "power_priority",
    "pd_requested_power_value",
    "pse_allocated_power_value",
    "pd_requested_power_mode_a_value",
    "pd_requested_power_mode_b_value",
    "power_port_class",
    "pse_power_supported",
    "pse_power_enabled",
    "pse_pairs_control_ability",
    "power_pairs",
    "port_power_classification",
    "power_class_ext",
    "power_type_ext",
    "pse_allocated_power_mode_a_value",
    "pse_allocated_power_mode_b_value",
    "pse_maximum_available_power",
    "pse_power_pairs_ext",
    "pse_powering_status",
    "pse_autoclass_support",
    "pd_4pid",
    "pd_load",
    "pd_powered_status",
    "dual_signature_power_classx_mode_a",
    "dual_signature_power_classx_mode_b",
    "power_down_request",
    "power_down_time",
    "power_capability",
    "power_up_mode",
]

DEVICES_COLS = [
    "switch_name",
    "switch_ip",
    "collected_at",
    "interface_count",
    "neighbor_count",
    "job_id",
    "reason",
    "raw_commands",
    "has_interface_status_cli",
    "has_port_config_cli",
    "has_poe_cli",
]

PORTS_COLS = [
    "switch_name",
    "switch_ip",
    "local_interface",
    "neighbor_count",
    "admin_status",
    "oper_status",
    "protocol_status",
    "oper_mau",
    "autoneg_supported",
    "autoneg_enabled",
    "speed",
    "duplex",
    "port_description_config",
    "port_vlan_id",
    "max_frame_size",
    "lag_enabled",
    "lag_port_id",
    "lldp_system_name",
    "lldp_chassis_id",
    "lldp_chassis_id_type",
    "lldp_remote_interface",
    "lldp_remote_interface_type",
    "lldp_port_description",
    "lldp_management_ipv4",
    "lldp_management_addresses",
    "lldp_capabilities_enabled",
    "lldp_system_description",
    "lldp_expires_in_seconds",
    "lldp_discovered_at",
    "lldp_neighbor_index",
    *POWER_KEYS,
    "collected_at",
    "data_notes",
]

NEIGHBORS_COLS = [
    "switch_name",
    "switch_ip",
    "local_interface",
    "system_name",
    "chassis_id",
    "chassis_id_type",
    "remote_interface",
    "remote_interface_id_type",
    "port_description",
    "management_ipv4",
    "management_addresses",
    "capabilities_enabled",
    "system_description",
    "expires_in_seconds",
    "port_vlan_id",
    "discovered_at",
    "neighbor_index",
    "collected_at",
    *POWER_KEYS,
    "oper_mau",
    "autoneg_supported",
    "autoneg_enabled",
]

STATUS_CMDS = re.compile(
    r"(?i)display\s+interface|show\s+interfaces?\b|show\s+ip\s+interface\s+brief"
)
CONFIG_CMDS = re.compile(
    r"(?i)display\s+current-configuration|display\s+this|show\s+running-config|show\s+interfaces?\s+\S+\s+switchport"
)
POE_CMDS = re.compile(r"(?i)display\s+poe|show\s+power\s+inline|show\s+poe")


def clean(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def dash_none(val: str) -> str:
    s = clean(val)
    if s in {"", "--", "-"}:
        return ""
    return s


def parse_expires(val: str) -> str:
    s = dash_none(val)
    if not s:
        return ""
    m = re.match(r"^(\d+)\s*s?$", s, re.I)
    return m.group(1) if m else s


def parse_oper_mau(oper_mau: str) -> tuple[str, str]:
    s = dash_none(oper_mau)
    if not s:
        return "", ""
    sm = re.search(r"(?i)speed\s*\(([^)]+)\)", s)
    dm = re.search(r"(?i)duplex\s*\(([^)]+)\)", s)
    return (sm.group(1).strip() if sm else ""), (dm.group(1).strip() if dm else "")


def format_mgmt_addresses(raw) -> tuple[str, str]:
    if not raw:
        return "", ""
    if isinstance(raw, list):
        parts = []
        ipv4 = ""
        for item in raw:
            if isinstance(item, dict):
                t = item.get("type") or ""
                a = item.get("address") or ""
                parts.append(f"{t} {a}".strip())
                if str(t).upper() == "IPV4" and a and not ipv4:
                    ipv4 = a
            else:
                parts.append(str(item))
        return ipv4, "; ".join(p for p in parts if p)
    if isinstance(raw, str):
        ipv4 = ""
        m = re.search(r"\b(\d{1,3}(?:\.\d{1,3}){3})\b", raw)
        if m:
            ipv4 = m.group(1)
        return ipv4, raw
    return "", str(raw)


def unwrap_job_payload(raw: dict) -> tuple[dict, list[str]]:
    """Normalize flat and wrapped export JSON to a single job payload with devices[]."""
    notes: list[str] = []
    if not isinstance(raw, dict):
        raise SystemExit("JSON root must be an object")

    if isinstance(raw.get("lldp_document"), dict) and (
        "devices" in raw["lldp_document"] or "failed" in raw["lldp_document"]
    ):
        data = dict(raw["lldp_document"])
        notes.append("Detected export wrapper: using lldp_document as job payload.")
        if not data.get("collector_job_id") and raw.get("collection_job_id") is not None:
            data["collector_job_id"] = raw["collection_job_id"]
        return data, notes

    if "devices" in raw:
        return raw, notes

    # Soft fallbacks for other nestings
    for key in ("document", "job", "result", "data", "payload"):
        nested = raw.get(key)
        if isinstance(nested, dict) and "devices" in nested:
            notes.append(f"Detected nested payload under '{key}'.")
            data = dict(nested)
            if not data.get("collector_job_id"):
                for jk in ("collector_job_id", "collection_job_id", "job_id"):
                    if raw.get(jk) is not None:
                        data["collector_job_id"] = raw[jk]
                        break
            return data, notes

    raise SystemExit(
        "No devices[] found. Expected flat {devices: [...]} or "
        "{lldp_document: {devices: [...]}}."
    )


def resolve_job_id(data: dict, raw: dict | None = None) -> str:
    for src in (data, raw or {}):
        for key in ("collector_job_id", "collection_job_id", "job_id"):
            val = src.get(key)
            if val is not None and str(val).strip() != "":
                return str(val)
    return ""


def default_out_name(json_path: Path, job_id: str) -> Path:
    if job_id:
        return HERE / f"LLDP_job_{job_id}.xlsx"
    stem = json_path.stem
    m = re.search(r"(\d+)", stem)
    if m:
        return HERE / f"LLDP_job_{m.group(1)}.xlsx"
    return HERE / f"{stem}.xlsx"


def prompt_json_path() -> Path:
    print("LLDP JSON → Excel")
    print(f"Folder: {HERE}")
    print()
    json_files = sorted(HERE.glob("*.json"))
    if json_files:
        print("JSON files here:")
        for p in json_files:
            print(f"  - {p.name}")
        print()
    while True:
        name = input("Enter JSON file name (e.g. lldp-job-217.json): ").strip().strip('"').strip("'")
        if not name:
            print("Please type a file name.")
            continue
        path = Path(name)
        if not path.is_absolute():
            path = HERE / path
        if not path.suffix:
            path = path.with_suffix(".json")
        if path.is_file():
            return path
        print(f"Not found: {path}")
        print("Try again (file must be in the LLDP folder, or give a full path).")


def _ip_key(value) -> str:
    text = re.sub(r"\s+", "", str(value or "").replace("\t", "").strip().strip('"'))
    return text if IP_RE.fullmatch(text) else ""


def _header_key(value) -> str:
    text = str(value or "").replace("\t", " ").replace("_", " ").strip().strip('"').lower()
    return re.sub(r"\s+", " ", text)


def _cell_text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\t", " ").strip().strip('"')).strip()


def _switch_label(name: str) -> str:
    """One hostname per stack. NCE lists stacking-1 and stacking-2 on the same IP."""
    text = _cell_text(name)
    stripped = STACK_MEMBER_RE.sub("", text).strip("-_ ")
    return stripped or text


def _is_ap_inventory_row(name: str, role: str, family: str, device_type: str) -> bool:
    if role.casefold() == "ap":
        return True
    blob = f"{family} {device_type}".casefold()
    if "unified ap" in blob or "access point" in blob:
        return True
    if AP_TOKEN_RE.search(name):
        return True
    if re.search(r"(?i)^AP[-_]?\d|unified\s*ap", name):
        return True
    return False


def _load_switch_cache() -> dict[str, str]:
    if not SWITCH_CACHE.is_file():
        return {}
    try:
        raw = json.loads(SWITCH_CACHE.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    out: dict[str, str] = {}
    if not isinstance(raw, dict):
        return out
    for key, value in raw.items():
        if str(key).startswith("_"):
            continue
        ip = _ip_key(key)
        name = _switch_label(str(value or ""))
        if ip and name:
            out[ip] = name
    return out


def _save_switch_cache(mapping: dict[str, str]) -> None:
    payload = {ip: mapping[ip] for ip in sorted(mapping)}
    SWITCH_CACHE.write_text(json.dumps(payload, indent=2), encoding="utf-8")


def _table_rows(path: Path) -> list[dict]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        text = path.read_text(encoding="utf-8-sig", errors="replace")
        reader = csv.reader(text.splitlines())
        try:
            header = next(reader)
        except StopIteration:
            return []
        keys = [_header_key(h) for h in header]
        rows = []
        for row in reader:
            item = {}
            for i, key in enumerate(keys):
                if key:
                    item[key] = row[i] if i < len(row) else ""
            if any(_cell_text(v) for v in item.values()):
                rows.append(item)
        return rows
    if suffix not in {".xlsx", ".xlsm"}:
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = wb[wb.sheetnames[0]]
        iterator = sheet.iter_rows(values_only=True)
        header = next(iterator, None)
        if not header:
            return []
        keys = [_header_key(h) for h in header]
        rows = []
        for row in iterator:
            if not row or all(v is None or _cell_text(v) == "" for v in row):
                continue
            item = {}
            for i, key in enumerate(keys):
                if key:
                    item[key] = row[i] if i < len(row) else ""
            rows.append(item)
        return rows
    finally:
        wb.close()


def _pick_cell(row: dict, *names: str) -> str:
    for name in names:
        if name in row and _cell_text(row[name]):
            return _cell_text(row[name])
    return ""


def _names_from_table(path: Path) -> dict[str, str]:
    """IP → switch hostname from one NCE or DNAC export. AP rows are skipped."""
    out: dict[str, str] = {}
    for row in _table_rows(path):
        name = _switch_label(_pick_cell(row, *NAME_HEADERS))
        if not name:
            continue
        role = _pick_cell(row, "role")
        family = _pick_cell(row, "device family")
        device_type = _pick_cell(row, "device type")
        if _is_ap_inventory_row(name, role, family, device_type):
            continue
        for key in IP_HEADERS:
            ip = _ip_key(row.get(key))
            if ip:
                out[ip] = name
    return out


def _inventory_files() -> list[Path]:
    found: list[Path] = []
    for folder in (HERE.parent / "NCE", HERE.parent / "DNAC"):
        if not folder.is_dir():
            continue
        for path in folder.rglob("*"):
            if not path.is_file() or path.name.startswith("~$"):
                continue
            if path.suffix.lower() in {".csv", ".xlsx", ".xlsm"}:
                found.append(path)
    return sorted(found, key=lambda p: p.stat().st_mtime)


def collect_switch_names(override: Path | None = None) -> tuple[dict[str, str], list[str]]:
    """Names learned earlier, then every NCE/DNAC export, then an optional workbook.

    Newer inventory files replace an older name for the same IP. An IP that
    disappears from the latest export keeps the name already in the cache.
    The combined map is written back to switch_ip_names.json.
    """
    notes: list[str] = []
    mapping = _load_switch_cache()
    cached = len(mapping)
    used = 0
    for path in _inventory_files():
        try:
            got = _names_from_table(path)
        except Exception as exc:
            notes.append(f"Skipped {path.name}: {exc}")
            continue
        if not got:
            continue
        mapping.update(got)
        used += 1
    for candidate in (
        HERE / "lldp-job-65_with_switch_name_power.xlsx",
        DEFAULT_SWITCH_MAP,
    ):
        if candidate.is_file():
            extra = load_switch_map(candidate)
            if extra:
                mapping.update(extra)
                notes.append(f"Also used switch workbook {candidate}")
    if override is not None and override.is_file():
        extra = load_switch_map(override)
        if extra:
            mapping.update(extra)
            notes.append(f"Switch map override: {override}")
    if mapping:
        _save_switch_cache(mapping)
    notes.insert(
        0,
        f"Switch names: {len(mapping)} IP(s) from {used} NCE/DNAC file(s); "
        f"cache already had {cached}. Saved {SWITCH_CACHE.name}.",
    )
    return mapping, notes


def load_switch_map(path: Path | None) -> dict[str, str]:
    if path is None or not path.is_file():
        return {}
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet = wb["Devices"] if "Devices" in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = sheet.iter_rows(values_only=True)
    header = next(rows, None)
    if not header:
        wb.close()
        return {}
    cols = {str(h).strip().lower(): i for i, h in enumerate(header) if h is not None}

    def _col(*names: str) -> int | None:
        for n in names:
            if n in cols:
                return cols[n]
        return None

    name_i = _col("switch name", "switch_name", "hostname")
    ip_i = _col("switch ip", "switch_ip", "ip")
    out: dict[str, str] = {}
    if name_i is None or ip_i is None:
        wb.close()
        return out
    for row in rows:
        ip = _ip_key(row[ip_i])
        name = _switch_label(str(row[name_i] or ""))
        if ip and name:
            out[ip] = name
    wb.close()
    return out


def _is_field_line(line: str) -> bool:
    m = FIELD_RE.match(line.rstrip())
    if not m:
        return False
    key = m.group("key").strip()
    if key.lower().startswith("technical support"):
        return False
    if key.lower().startswith("copyright"):
        return False
    return key in RAW_FIELD_MAP or len(key) <= 48


def parse_field_block(text: str) -> dict[str, str]:
    result: dict[str, str] = {}
    current_key = None
    current_val: list[str] = []

    def flush() -> None:
        nonlocal current_key, current_val
        if not current_key:
            return
        mapped = RAW_FIELD_MAP.get(
            current_key, re.sub(r"[^A-Za-z0-9]+", "_", current_key).strip("_").lower()
        )
        val = "\n".join(current_val).strip()
        if mapped == "expires_in_seconds":
            val = parse_expires(val)
        elif mapped in {
            "port_vlan_id",
            "ppvid",
            "ppvlan_supported",
            "ppvlan_enabled",
            "chassis_id",
            "system_name",
            "port_description",
            "remote_interface",
        }:
            val = dash_none(val)
        result[mapped] = val
        current_key = None
        current_val = []

    for raw_line in (text or "").splitlines():
        line = raw_line.rstrip()
        if not line.strip():
            continue
        if _is_field_line(line):
            m = FIELD_RE.match(line)
            assert m
            flush()
            current_key = m.group("key").strip()
            current_val = [m.group("val").rstrip()]
        elif current_key:
            current_val.append(line.strip())
    flush()

    if result.get("management_address"):
        t = result.get("management_address_type") or ""
        a = result["management_address"]
        result["management_ipv4"] = (
            a if (not t or t.upper() == "IPV4") else result.get("management_ipv4", "")
        )
        if t and a:
            result["management_addresses"] = f"{t} {a}".strip()
        else:
            result["management_addresses"] = a
    return result


def parse_raw_lldp_neighbor(output: str) -> dict[str, list[dict]]:
    text = output or ""
    headers = list(IFACE_HEADER_RE.finditer(text))
    by_iface: dict[str, list[dict]] = defaultdict(list)
    for i, match in enumerate(headers):
        iface = match.group("iface")
        count = int(match.group("count"))
        start = match.end()
        end = headers[i + 1].start() if i + 1 < len(headers) else len(text)
        body = text[start:end]
        if count <= 0:
            by_iface.setdefault(iface, [])
            continue
        parts = re.split(r"(?m)(?=^Neighbor index\s*:)", body)
        for part in parts:
            part = part.strip()
            if not part:
                continue
            fields = parse_field_block(part)
            if not fields:
                continue
            fields["local_interface"] = iface
            by_iface[iface].append(fields)
        if not by_iface[iface] and count > 0:
            fields = parse_field_block(body)
            if fields:
                fields["local_interface"] = iface
                by_iface[iface].append(fields)
    return dict(by_iface)


def structured_neighbor_to_dict(n: dict) -> dict:
    ipv4, mgmt = format_mgmt_addresses(n.get("management_addresses"))
    caps = n.get("capabilities_enabled")
    if isinstance(caps, list):
        caps = ", ".join(str(c) for c in caps)
    caps_sup = n.get("capabilities_supported")
    if isinstance(caps_sup, list):
        caps_sup = ", ".join(str(c) for c in caps_sup)
    return {
        "local_interface": n.get("local_interface") or "",
        "neighbor_index": str(n.get("neighbor_index") or ""),
        "chassis_id_type": n.get("chassis_id_type") or "",
        "chassis_id": n.get("chassis_id") or "",
        "remote_interface_id_type": n.get("remote_interface_id_type") or "",
        "remote_interface": n.get("remote_interface") or "",
        "port_description": n.get("port_description") or "",
        "system_name": n.get("system_name") or "",
        "system_description": n.get("system_description") or "",
        "capabilities_supported": caps_sup or "",
        "capabilities_enabled": caps or "",
        "management_ipv4": ipv4,
        "management_addresses": mgmt,
        "expires_in_seconds": str(n.get("expires_in_seconds") or ""),
        "port_vlan_id": "" if n.get("port_vlan_id") in (None, "", "--") else str(n.get("port_vlan_id")),
        "discovered_at": n.get("discovered_at") or "",
    }


def merge_neighbor(structured: dict | None, raw: dict | None) -> dict:
    out: dict = {}
    if structured:
        out.update(structured)
    if raw:
        for k, v in raw.items():
            if v in (None, ""):
                continue
            if k not in out or out.get(k) in (None, ""):
                out[k] = v
            elif k in POWER_KEYS or k in {
                "oper_mau",
                "autoneg_supported",
                "autoneg_enabled",
                "max_frame_size",
                "lag_enabled",
                "lag_port_id",
                "lag_supported",
            }:
                out[k] = v
    return out


def detect_cli_coverage(raw_outputs: list) -> dict[str, bool | str]:
    cmds = []
    for item in raw_outputs or []:
        if isinstance(item, dict) and item.get("command"):
            cmds.append(str(item["command"]))
    blob = "\n".join(cmds)
    return {
        "raw_commands": "; ".join(cmds),
        "has_interface_status_cli": bool(STATUS_CMDS.search(blob)),
        "has_port_config_cli": bool(CONFIG_CMDS.search(blob)),
        "has_poe_cli": bool(POE_CMDS.search(blob)),
    }


def build_rows(data: dict, switch_map: dict[str, str]) -> tuple[list[dict], list[dict], list[dict], list[str]]:
    notes: list[str] = []
    job_id = resolve_job_id(data)
    reason = (data.get("request") or {}).get("reason") or ""
    devices_rows: list[dict] = []
    ports_rows: list[dict] = []
    neighbors_rows: list[dict] = []

    missing_names = 0
    for dev in data.get("devices") or []:
        ip = _ip_key(dev.get("target_ip")) or str(dev.get("target_ip") or "").strip()
        name = switch_map.get(_ip_key(ip)) or switch_map.get(ip) or ""
        if not name:
            missing_names += 1
        collected = dev.get("collected_at") or ""
        detail = dev.get("detail") or {}
        raw_outputs = dev.get("raw_outputs") or []
        coverage = detect_cli_coverage(raw_outputs)

        raw_by_iface: dict[str, list[dict]] = {}
        for item in raw_outputs:
            if not isinstance(item, dict):
                continue
            cmd = (item.get("command") or "").lower()
            if cmd == "display lldp neighbor" or cmd.endswith("lldp neighbor"):
                if "brief" in cmd:
                    continue
                parsed = parse_raw_lldp_neighbor(item.get("output") or "")
                for iface, lst in parsed.items():
                    raw_by_iface.setdefault(iface, []).extend(lst)

        struct_ifaces = {
            (i.get("local_interface") or ""): int(i.get("neighbor_count") or 0)
            for i in (detail.get("interfaces") or [])
            if i.get("local_interface")
        }
        struct_neighbors: dict[str, list[dict]] = defaultdict(list)
        for n in detail.get("neighbors") or []:
            iface = n.get("local_interface") or ""
            if iface:
                struct_neighbors[iface].append(structured_neighbor_to_dict(n))

        all_ifaces = sorted(
            set(struct_ifaces) | set(raw_by_iface) | set(struct_neighbors),
            key=lambda s: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", s)],
        )

        neighbor_total = 0
        for iface in all_ifaces:
            s_list = struct_neighbors.get(iface) or []
            r_list = raw_by_iface.get(iface) or []
            merged_list: list[dict] = []
            n_pairs = max(len(s_list), len(r_list), 0)
            if n_pairs == 0:
                merged_list = []
            else:
                for idx in range(n_pairs):
                    s = s_list[idx] if idx < len(s_list) else None
                    r = r_list[idx] if idx < len(r_list) else None
                    merged_list.append(merge_neighbor(s, r))

            n_count = struct_ifaces.get(iface)
            if n_count is None:
                n_count = len(merged_list)
            neighbor_total += int(n_count)

            primary = merged_list[0] if merged_list else {}
            speed, duplex = parse_oper_mau(primary.get("oper_mau") or "")
            note_bits = []
            if not coverage["has_interface_status_cli"]:
                note_bits.append("no interface-status CLI in JSON (OperMau from LLDP only)")
            if not coverage["has_port_config_cli"]:
                note_bits.append("no port-config CLI in JSON")
            if not primary and n_count == 0:
                note_bits.append("no LLDP neighbor")

            port_row = {
                "switch_name": name,
                "switch_ip": ip,
                "local_interface": iface,
                "neighbor_count": n_count,
                "admin_status": "",
                "oper_status": "",
                "protocol_status": "",
                "oper_mau": primary.get("oper_mau") or "",
                "autoneg_supported": primary.get("autoneg_supported") or "",
                "autoneg_enabled": primary.get("autoneg_enabled") or "",
                "speed": speed,
                "duplex": duplex,
                "port_description_config": "",
                "port_vlan_id": primary.get("port_vlan_id") or "",
                "max_frame_size": primary.get("max_frame_size") or "",
                "lag_enabled": primary.get("lag_enabled") or "",
                "lag_port_id": primary.get("lag_port_id") or "",
                "lldp_system_name": primary.get("system_name") or "",
                "lldp_chassis_id": primary.get("chassis_id") or "",
                "lldp_chassis_id_type": primary.get("chassis_id_type") or "",
                "lldp_remote_interface": primary.get("remote_interface") or "",
                "lldp_remote_interface_type": primary.get("remote_interface_id_type") or "",
                "lldp_port_description": primary.get("port_description") or "",
                "lldp_management_ipv4": primary.get("management_ipv4") or "",
                "lldp_management_addresses": primary.get("management_addresses") or "",
                "lldp_capabilities_enabled": primary.get("capabilities_enabled") or "",
                "lldp_system_description": clean(primary.get("system_description") or ""),
                "lldp_expires_in_seconds": primary.get("expires_in_seconds") or "",
                "lldp_discovered_at": primary.get("discovered_at") or "",
                "lldp_neighbor_index": primary.get("neighbor_index") or "",
                "collected_at": collected,
                "data_notes": "; ".join(note_bits),
            }
            for pk in POWER_KEYS:
                port_row[pk] = primary.get(pk) or ""
            ports_rows.append(port_row)

            for nb in merged_list:
                nrow = {
                    "switch_name": name,
                    "switch_ip": ip,
                    "local_interface": iface,
                    "system_name": nb.get("system_name") or "",
                    "chassis_id": nb.get("chassis_id") or "",
                    "chassis_id_type": nb.get("chassis_id_type") or "",
                    "remote_interface": nb.get("remote_interface") or "",
                    "remote_interface_id_type": nb.get("remote_interface_id_type") or "",
                    "port_description": nb.get("port_description") or "",
                    "management_ipv4": nb.get("management_ipv4") or "",
                    "management_addresses": nb.get("management_addresses") or "",
                    "capabilities_enabled": nb.get("capabilities_enabled") or "",
                    "system_description": clean(nb.get("system_description") or ""),
                    "expires_in_seconds": nb.get("expires_in_seconds") or "",
                    "port_vlan_id": nb.get("port_vlan_id") or "",
                    "discovered_at": nb.get("discovered_at") or "",
                    "neighbor_index": nb.get("neighbor_index") or "",
                    "collected_at": collected,
                    "oper_mau": nb.get("oper_mau") or "",
                    "autoneg_supported": nb.get("autoneg_supported") or "",
                    "autoneg_enabled": nb.get("autoneg_enabled") or "",
                }
                for pk in POWER_KEYS:
                    nrow[pk] = nb.get(pk) or ""
                neighbors_rows.append(nrow)

        devices_rows.append(
            {
                "switch_name": name,
                "switch_ip": ip,
                "collected_at": collected,
                "interface_count": len(all_ifaces),
                "neighbor_count": int(detail.get("neighbor_count") or neighbor_total),
                "job_id": job_id,
                "reason": reason,
                **coverage,
            }
        )

    if missing_names:
        notes.append(
            f"{missing_names} device(s) have no Switch name. "
            "Add that switch to the NCE or DNAC device export, or pass --switch-map."
        )
    notes.append(
        "This JSON only includes LLDP neighbor CLI. "
        "PoE power comes from LLDP power TLVs. "
        "Full interface status / port config need extra collector commands."
    )
    return devices_rows, ports_rows, neighbors_rows, notes


def _write_sheet(wb: Workbook, title: str, columns: list[str], rows: list[dict], index: int | None = None):
    if index is None:
        ws = wb.create_sheet(title)
    else:
        ws = wb.create_sheet(title, index)
    for col, name in enumerate(columns, 1):
        cell = ws.cell(1, col, name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for r_i, row in enumerate(rows, 2):
        for c_i, name in enumerate(columns, 1):
            ws.cell(r_i, c_i, row.get(name, ""))
    for col, name in enumerate(columns, 1):
        width = min(48, max(12, len(name) + 2))
        if "description" in name or "notes" in name:
            width = 40
        if "system_name" in name or "switch_name" in name:
            width = 32
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(1, len(rows) + 1)}"
    ws.freeze_panes = "A2"
    return ws


def write_workbook(
    out: Path,
    devices: list[dict],
    ports: list[dict],
    neighbors: list[dict],
    notes: list[str],
    meta: dict,
) -> Path:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "LLDP job → Excel (per-port LLDP + PoE from neighbor TLVs)"
    summary["A1"].font = BOLD
    summary["A2"] = f"JSON: {meta.get('json', '')}"
    summary["A3"] = f"Switch map: {meta.get('switch_map', '') or '(none)'}"
    summary["A4"] = f"Job id: {meta.get('job_id', '')}"
    summary["A5"] = f"Devices: {len(devices)}   Ports: {len(ports)}   Neighbors: {len(neighbors)}"
    summary["A7"] = "Coverage notes"
    summary["A7"].font = BOLD
    for i, note in enumerate(notes, 8):
        summary.cell(i, 1, note)
        summary.cell(i, 1).fill = NOTE_FILL
    summary.column_dimensions["A"].width = 110

    _write_sheet(wb, "Ports", PORTS_COLS, ports, 0)
    _write_sheet(wb, "Neighbors", NEIGHBORS_COLS, neighbors, 1)
    _write_sheet(wb, "Devices", DEVICES_COLS, devices, 2)
    wb.move_sheet(summary, offset=len(wb.sheetnames) - 1)

    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out)
        return out
    except PermissionError:
        alt = out.with_name(f"{out.stem}_new{out.suffix}")
        wb.save(alt)
        print(f"Excel is open; saved as {alt}")
        return alt


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--json",
        default="",
        help="lldp-job-*.json path (if omitted, you will be prompted)",
    )
    parser.add_argument(
        "--switch-map",
        default="",
        help="Optional Excel with Devices!Switch name + Switch IP (overrides NCE/DNAC)",
    )
    parser.add_argument(
        "--out",
        default="",
        help="Output Excel path (default: LLDP_job_<id>.xlsx next to this script)",
    )
    args = parser.parse_args(argv)

    if args.json:
        json_path = Path(args.json)
        if not json_path.is_absolute():
            json_path = HERE / json_path
        if not json_path.suffix:
            json_path = json_path.with_suffix(".json")
        if not json_path.is_file():
            raise SystemExit(f"JSON not found: {json_path}")
    else:
        json_path = prompt_json_path()

    switch_map_path = Path(args.switch_map) if args.switch_map else None
    if switch_map_path is not None and not switch_map_path.is_absolute():
        switch_map_path = HERE / switch_map_path

    with json_path.open(encoding="utf-8") as f:
        raw = json.load(f)

    data, schema_notes = unwrap_job_payload(raw)
    job_id = resolve_job_id(data, raw)

    if args.out:
        out_path = Path(args.out)
        if not out_path.is_absolute():
            out_path = HERE / out_path
    else:
        out_path = default_out_name(json_path, job_id)

    print(f"JSON:       {json_path}")
    print(f"Output:     {out_path}")
    print(f"Job id:     {job_id or '(unknown)'}")
    for note in schema_notes:
        print("NOTE:", note)

    switch_map, map_notes = collect_switch_names(switch_map_path)
    for note in map_notes:
        print("NOTE:", note)
    named_preview = sum(1 for dev in data.get("devices") or [] if switch_map.get(_ip_key(dev.get("target_ip"))))
    device_count = len(data.get("devices") or [])
    print(f"Switch names for this job: {named_preview}/{device_count}")

    devices, ports, neighbors, notes = build_rows(data, switch_map)
    notes = schema_notes + map_notes + notes
    for note in notes:
        print("NOTE:", note)

    saved = write_workbook(
        out_path,
        devices,
        ports,
        neighbors,
        notes,
        {
            "json": str(json_path),
            "switch_map": (
                f"NCE/DNAC device exports + {SWITCH_CACHE.name}"
                + (f" + {switch_map_path}" if switch_map_path else "")
            ),
            "job_id": job_id,
        },
    )
    print(f"Devices:   {len(devices)}")
    print(f"Ports:     {len(ports)}")
    print(f"Neighbors: {len(neighbors)}")
    print(f"Wrote:     {saved}")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    raise SystemExit(main())
