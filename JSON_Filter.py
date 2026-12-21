#!/usr/bin/env python3
"""Standalone CLI export processor (stdlib only) — full switch-command coverage.

Combines exact filter/contract behavior with the universal family parser
(tables, config, Huawei/Cisco logs, block parser, long-line ladder).
Structures only paired ``command`` + ``output`` capture units; validates
``parse_ok`` / ``confidence`` on registered command families.

Does not import or depend on any other project script (engine is inlined).

Configuration (edit below or use CLI flags):
    IP, COMMAND — optional filters (empty = no filter)
    MAX_LEN — short one-line outputs are left unchanged
    OUTPUT_MODE — ``full`` (default) or ``exports_only``
    HIDE_DEVICE_SUMMARY_WHEN_NO_COMMAND_MATCH — drop brief/detail if filter matches 0 outputs

Usage::
    python cli_export_tool.py collection.json -o out.json
    python cli_export_tool.py collection.json --command "display lldp neighbor brief"
    python cli_export_tool.py --self-test
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Callable

# ── user defaults ──────────────────────────────────────────────────────────

IP = "10.240.1.116", "10.240.200.117"      # e.g. "10.240.1.116" or "10.240.1.116, 10.240.200.117"
COMMAND = "display lldp neighbor"           # e.g. "display lldp neighbor, display logbuffer, show ip arp*"
MAX_LEN = 120                               # one-line strings longer than this are always sliced
PART_MAX = 80                               # target max length per chunk when word-wrapping       
OUTPUT_MODE = "full"  # ``full`` | ``exports_only``
HIDE_DEVICE_SUMMARY_WHEN_NO_COMMAND_MATCH = True

_COMMAND_KEYS = frozenset({"command", "Command", "cli_command"})
_OUTPUT_KEYS = frozenset({"output", "stdout", "stderr", "cli_output", "text", "response"})
_VENDOR_KEYS = frozenset({"vendor", "device_vendor", "os", "platform", "network_os"})


def detect_vendor_hint(node: dict[str, Any], command: str) -> str:
    for key in _VENDOR_KEYS:
        if key in node and isinstance(node[key], str):
            v = node[key].strip().casefold()
            if "cisco" in v or "ios" in v or "nx-os" in v:
                return "cisco"
            if "huawei" in v:
                return "huawei"
    cmd = normalize_command(command)
    if cmd.startswith("display "):
        return "huawei"
    if cmd.startswith("show "):
        return "cisco"
    return "unknown"


# ── regex / helpers ───────────────────────────────────────────────────────

KEY_RE = re.compile(
    r"(?P<key>[A-Za-z][A-Za-z0-9 ._()\/,\-]*?[A-Za-z0-9)])\s*:\s*"
)
HEADING_RE = re.compile(r"^.+\s+has\s+\d+\s+\S+\s*:?\s*$")
GAP_RE = re.compile(r"\s{2,}")
LOG_LINE_RE = re.compile(
    r"^(?P<time>(?:[A-Z][a-z]{2}\s+\d{1,2}\s+\d{4}|\d{4}-\d{2}-\d{2})"
    r"[ T]\d{2}:\d{2}:\d{2}\S*)\s+(?P<host>\S+)\s+(?P<message>.+)$"
)
LOG_START_RE = re.compile(
    r"(?:[A-Z][a-z]{2}\s+\d{1,2}\s+\d{4}|\d{4}-\d{2}-\d{2})"
    r"[ T]\d{2}:\d{2}:\d{2}\S*\s+\S+\s+%"
)
EVENT_RE = re.compile(
    r"^%%\d+(?P<module>[A-Za-z0-9]+)/(?P<severity>\d+)/"
    r"(?P<name>[A-Za-z0-9_]+)(?:\((?P<flag>[A-Za-z])\))?:(?P<body>.*)$"
)
CISCO_LOG_RE = re.compile(
    r"^(?:\d{4}\s+)?\*?"
    r"(?P<time>(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
    r"\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?)"
    r"(?:\s+(?P<tz>[A-Z]{2,5}))?"
    r"\s*:\s*"
    r"(?P<message>%.+)$"
)
CISCO_EVENT_RE = re.compile(
    r"^%(?P<module>[A-Z0-9_]+)-(?P<severity>\d)-(?P<name>[A-Z0-9_]+):(?P<body>.*)$"
)
EQ_RE = re.compile(r"(?:^|,\s+)(?P<key>[A-Za-z][A-Za-z0-9 _./()-]{0,40}?)\s*=\s*")
HYPHEN_EQ_RE = re.compile(r"(?:^|-)(?P<key>[A-Za-z][A-Za-z0-9_]{0,24})\s*=\s*")
KV_INLINE_RE = re.compile(
    r"^([A-Za-z][A-Za-z0-9 _.\-/()]{0,40}?)\s*[:=]\s*(.*)$"
)
SENTENCE_RE = re.compile(r"(?<=[.!?])\s+(?=[A-Z])")
IS_SPLIT_RE = re.compile(r",\s+(?=[A-Za-z][^,]{0,48}?\s+is\s+)")
IS_CLAUSE_RE = re.compile(r"^(?P<key>.{1,48}?)\s+is\s+(?P<value>\S.*)$")
CLAUSE_RE = re.compile(
    r",\s+(?=(?:and|but|or|which|that|while|where|when|because|so|then|yet)\b)",
    re.IGNORECASE,
)
TIME_TAIL_RE = re.compile(
    r"^(?P<head>.+?),\s*(?P<key>[A-Za-z][^:]{0,40}):\s*"
    r"(?P<value>(?:\d{4}-\d{2}-\d{2}|\d{1,2}:\d{2}:\d{2})\S*.*)$"
)
CONFIG_SEP_RE = re.compile(r"^(?:#|!)+$")
CONFIG_LINE_RE = re.compile(
    r"^(?:interface |ip |ipv6 |vlan |hostname |sysname |router |"
    r"access-list |line |spanning|snmp|ntp|logging|username |banner |"
    r"route-map |class-map |policy-map |local-user |aaa|acl |"
    r"traffic|port-?mirroring|undo |no |shutdown|switchport|"
    r"speed |duplex )",
    re.IGNORECASE,
)
TARGET_IP_RE = re.compile(
    r"^(?:(?:25[0-5]|2[0-4]\d|1?\d?\d)(?:\.(?:25[0-5]|2[0-4]\d|1?\d?\d)){3}|[\da-fA-F:]+)$"
)
_TIME_BEFORE = re.compile(r"\d{1,2}")
_TIME_AFTER = re.compile(r"\d{2}")

# ── IP / command filter ────────────────────────────────────────────────────


def normalize_target_ip(ip: str) -> str:
    text = ip.strip()
    if not TARGET_IP_RE.fullmatch(text):
        raise ValueError(f"not a valid target IP: {ip!r}")
    return text


def parse_target_ips(text: str) -> list[str]:
    if not text or not str(text).strip():
        return []
    return [normalize_target_ip(p) for p in re.split(r"[\s,;]+", str(text).strip()) if p]


def parse_commands(text: str) -> list[str]:
    if not text or not str(text).strip():
        return []
    return [re.sub(r"\s+", " ", p).strip() for p in re.split(r"[,;]+", text) if p.strip()]


def normalize_command(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip()).casefold()


def command_matches(command: Any, patterns: list[str]) -> bool:
    if not patterns or not isinstance(command, str):
        return False
    cmd = normalize_command(command)
    for pattern in patterns:
        pat = normalize_command(pattern)
        if not pat:
            continue
        if pat.endswith("*"):
            base = pat[:-1].rstrip()
            if cmd == base or cmd.startswith(f"{base} "):
                return True
        elif cmd == pat:
            return True
    return False


def resolve_target_ips(cli_values: list[str] | None) -> list[str]:
    if cli_values is not None:
        ips: list[str] = []
        for value in cli_values:
            ips.extend(parse_target_ips(value))
        return list(dict.fromkeys(ips))
    for env_key in ("PRESSOR_TARGET_IP", "TARGET_IP"):
        cand = os.environ.get(env_key)
        if cand:
            return list(dict.fromkeys(parse_target_ips(cand)))
    if isinstance(IP, (list, tuple)):
        collected: list[str] = []
        for item in IP:
            collected.extend(parse_target_ips(str(item)))
        return list(dict.fromkeys(collected))
    return list(dict.fromkeys(parse_target_ips(str(IP))))


def resolve_target_commands(cli_values: list[str] | None) -> list[str]:
    if cli_values is not None:
        commands: list[str] = []
        for value in cli_values:
            commands.extend(parse_commands(value))
        return list(dict.fromkeys(commands))
    for env_key in ("PRESSOR_COMMAND", "TARGET_COMMAND", "COMMAND"):
        cand = os.environ.get(env_key)
        if cand:
            return list(dict.fromkeys(parse_commands(cand)))
    if isinstance(COMMAND, (list, tuple)):
        collected: list[str] = []
        for item in COMMAND:
            collected.extend(parse_commands(str(item)))
        return list(dict.fromkeys(collected))
    return list(dict.fromkeys(parse_commands(str(COMMAND))))


# ── universal switch-output engine (from command_json_slicer_universal) ──
# ===================== command family registry (vendor aliases) =====================

# Order matters: more specific patterns before general ones.
_FAMILY_RULES: list[tuple[str, re.Pattern[str]]] = [
    (
        "lldp_neighbor_brief",
        re.compile(
            r"^(?:display|show)\s+(?:lldp\s+)?neighbors?\s+brief\b",
            re.IGNORECASE,
        ),
    ),
    (
        "lldp_neighbor",
        re.compile(
            r"^(?:display|show)\s+(?:lldp\s+)?neighbors?(?:\s+detail)?\b",
            re.IGNORECASE,
        ),
    ),
    (
        "cdp_neighbor",
        re.compile(r"^show\s+cdp\s+neighbors?(?:\s+detail|\s+brief)?\b", re.IGNORECASE),
    ),
    (
        "arp",
        re.compile(
            r"^(?:display\s+arp|show\s+(?:ip\s+)?arp(?:\s+\S+)?)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "mac_table",
        re.compile(
            r"^(?:display\s+mac-address|show\s+mac\s+address-table)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "interface_brief",
        re.compile(
            r"^(?:display|show)\s+(?:ip\s+)?interface\s+brief\b",
            re.IGNORECASE,
        ),
    ),
    (
        "interface",
        re.compile(
            r"^(?:display|show)\s+(?:ip\s+)?interface\s+\S+",
            re.IGNORECASE,
        ),
    ),
    (
        "logbuffer",
        re.compile(
            r"^(?:display\s+logbuffer|show\s+logging(?:\s+|$)|show\s+log)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "port_vlan",
        re.compile(r"^display\s+port\s+vlan\b", re.IGNORECASE),
    ),
    (
        "transceiver",
        re.compile(r"^display\s+transceiver\b", re.IGNORECASE),
    ),
    (
        "running_config",
        re.compile(
            r"^(?:display\s+current-configuration|show\s+running-config)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "version",
        re.compile(r"^(?:display\s+version|show\s+version)\b", re.IGNORECASE),
    ),
    (
        "route_table",
        re.compile(
            r"^(?:display\s+ip\s+routing-table|show\s+ip\s+route)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "bgp",
        re.compile(r"^(?:display\s+bgp|show\s+(?:ip\s+)?bgp)\b", re.IGNORECASE),
    ),
    (
        "vlan",
        re.compile(r"^(?:display\s+vlan|show\s+vlan)\b", re.IGNORECASE),
    ),
    (
        "stp",
        re.compile(
            r"^(?:display\s+stp|show\s+spanning-tree)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "generic_cli",
        re.compile(
            r"^(?:display|show|get|terminal|ping|tracert|telnet|ssh)\s+\S",
            re.IGNORECASE,
        ),
    ),
]

_TABLE_FIRST_FAMILIES = frozenset({
    "arp",
    "mac_table",
    "lldp_neighbor_brief",
    "interface_brief",
    "cdp_neighbor",
    "vlan",
    "route_table",
})

_CONFIG_FAMILIES = frozenset({"running_config"})

_BLOCK_FAMILIES = frozenset({
    "lldp_neighbor",
    "interface",
    "logbuffer",
    "port_vlan",
    "transceiver",
    "version",
    "bgp",
    "stp",
    "generic_cli",
})


def classify_command(command: str) -> str:
    """Map Huawei/Cisco/alias command strings to a parser family."""
    cmd = normalize_command(command)
    if not cmd:
        return "unknown"
    for family, pattern in _FAMILY_RULES:
        if pattern.search(cmd):
            return family
    return "unknown"


def _tag_family(result: Any, family: str, command: str | None) -> Any:
    if family in ("unknown",) or not isinstance(result, dict):
        return result
    if "cli_family" in result:
        return result
    tagged = dict(result)
    tagged["cli_family"] = family
    if command:
        tagged["cli_command"] = command.strip()
    return tagged


def parse_table_driven(text: str) -> dict[str, Any] | None:
    """Extract every space/dash-aligned table in the text."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    tables: list[dict[str, Any]] = []
    cursor = 0
    first_table_at: int | None = None
    while cursor < len(lines):
        while cursor < len(lines) and not lines[cursor].strip():
            cursor += 1
        if cursor >= len(lines):
            break
        table, nxt = try_table(lines, cursor)
        if table is not None and (table.get("rows") or table.get("columns")):
            if first_table_at is None:
                first_table_at = cursor
            tables.append(table)
            cursor = nxt
        else:
            cursor += 1
    if not tables:
        return None
    out: dict[str, Any] = {"tables": tables}
    if first_table_at and first_table_at > 0:
        head = "\n".join(lines[:first_table_at])
        if head.strip():
            header = structure_text(head)
            if header is not None:
                out["header"] = header
    tail_start = cursor
    while tail_start < len(lines) and not lines[tail_start].strip():
        tail_start += 1
    if tail_start < len(lines):
        tail = "\n".join(lines[tail_start:])
        if tail.strip():
            footer = structure_text(tail)
            if footer is not None:
                out["footer"] = footer
    return out


def _parse_by_family(family: str, text: str) -> Any | None:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if family in _CONFIG_FAMILIES and is_config_block(lines):
        return slice_config(lines)
    if family in _TABLE_FIRST_FAMILIES:
        tabled = parse_table_driven(text)
        if tabled is not None:
            return tabled
    if family in _BLOCK_FAMILIES or family in _CONFIG_FAMILIES:
        structured = structure_text_for_family(family, text)
        if structured is not None:
            return structured
    if family in _TABLE_FIRST_FAMILIES:
        structured = structure_text_for_family(family, text)
        if structured is not None:
            return structured
    return None


def parse_cli_output(command: str, value: str) -> Any:
    """Parse one CLI **output** string; ``command`` is the user's typed CLI."""
    stripped = value.strip()
    if stripped[:1] in "{[:":
        try:
            parsed = json.loads(value)
        except json.JSONDecodeError:
            parsed = None
        if isinstance(parsed, (dict, list)):
            return parsed
    if not stripped:
        return value

    family = classify_command(command)
    if family == "unknown":
        family = "generic_cli"

    if "\n" not in value and len(value) <= MAX_LEN:
        return value

    parsed = _parse_by_family(family, value)
    if parsed is not None:
        return _tag_family(parsed, family, command)

    if "\n" in value:
        structured = structure_text_for_family(family, value)
        if structured is not None:
            return _tag_family(structured, family, command)
        return slice_multiline(value)
    return slice_line(value)


# ===================== CLI capture units (command + output) =====================


def _match_dict_key(node: dict[str, Any], names: frozenset[str]) -> str | None:
    lowered = {name.casefold() for name in names}
    for key in node:
        if key.casefold() in lowered:
            return key
    return None


def command_field(node: dict[str, Any]) -> tuple[str, str] | None:
    """Return ``(key, cli_string)`` when this object records a user-typed command."""
    key = _match_dict_key(node, _COMMAND_KEYS)
    if key is None:
        return None
    raw = node.get(key)
    if not isinstance(raw, str):
        return None
    text = raw.strip()
    if not text:
        return None
    return key, text


def output_payload_field(node: dict[str, Any]) -> str | None:
    """Return the dict key that holds CLI output text to slice."""
    return _match_dict_key(node, _OUTPUT_PAYLOAD_KEYS)


def is_cli_capture_unit(node: dict[str, Any]) -> bool:
    """True when ``command`` and ``output`` (or alias) sit in the same object."""
    if command_field(node) is None:
        return False
    return output_payload_field(node) is not None


def catalog_cli_commands(document: Any) -> dict[str, Any]:
    """Scan capture units; do not treat nested log ``Command=`` fields as units."""
    counts: dict[str, int] = {}
    families: dict[str, int] = {}

    def walk(node: Any) -> None:
        if isinstance(node, dict):
            if is_cli_capture_unit(node):
                pair = command_field(node)
                if pair is not None:
                    _key, cmd = pair
                    counts[cmd] = counts.get(cmd, 0) + 1
                    fam = classify_command(cmd)
                    families[fam] = families.get(fam, 0) + 1
            for value in node.values():
                walk(value)
        elif isinstance(node, list):
            for item in node:
                walk(item)

    walk(document)
    return {
        "cli_command_strings": sorted(counts),
        "cli_command_counts": counts,
        "cli_families": families,
        "capture_units": sum(counts.values()),
    }


def _transform_output_payload(command: str, payload: Any) -> Any:
    if isinstance(payload, str):
        return parse_cli_output(command, payload)
    return payload


# ===================== string helpers =====================

def is_dash(text: str) -> bool:
    s = text.strip()
    return len(s) >= 3 and s.count("-") >= len(s) * 0.8


def indent_of(line: str) -> int:
    return len(line) - len(line.lstrip(" "))


def colon_pad(text: str) -> int:
    m = re.search(r" *:", text)
    return 0 if m is None else m.group(0).count(" ")


def pad_before(text: str, match: re.Match[str]) -> int:
    cursor = match.start() + len(match.group("key"))
    pad = 0
    while cursor < len(text) and text[cursor] == " ":
        pad += 1
        cursor += 1
    return pad


def boundary_ok(text: str, start: int) -> bool:
    if start == 0:
        return True
    i = start - 1
    spaces = 0
    while i >= 0 and text[i] == " ":
        spaces += 1
        i -= 1
    if i < 0:
        return True
    if text[i] == ":":
        return False
    if text[i] == ",":
        return True
    return spaces >= 2


def later_ok(text: str, start: int, pad: int) -> bool:
    if pad >= 1:
        return True
    i = start - 1
    gap = 0
    while i >= 0 and text[i] == " ":
        gap += 1
        i -= 1
    return gap >= 2


def is_time_colon(text: str, pos: int) -> bool:
    before = text[max(0, pos - 2):pos]
    if not _TIME_BEFORE.fullmatch(before):
        return False
    return bool(_TIME_AFTER.match(text[pos + 1:pos + 3]))


def field_matches(text: str) -> list[tuple[int, str, str]]:
    if HEADING_RE.match(text):
        return []
    found: list[tuple[int, int, str, int]] = []
    cursor = 0
    while cursor < len(text):
        m = KEY_RE.search(text, cursor)
        if m is None:
            break
        colon_idx = m.start() + m.group(0).index(":")
        if is_time_colon(text, colon_idx):
            cursor = m.start() + 1
            continue
        key = re.sub(r"\s+", " ", m.group("key")).strip(" ,")
        pad = pad_before(text, m)
        if (
            not key
            or not re.search(r"[A-Za-z)]$", key)
            or re.search(r"\d{4,}", key)
            or not boundary_ok(text, m.start())
        ):
            cursor = m.start() + 1
            continue
        found.append((m.start(), m.end(), key, pad))
        cursor = m.end()
    if found and found[0][0] == 0:
        found = [found[0]] + [it for it in found[1:] if later_ok(text, it[0], it[3])]
    pairs: list[tuple[int, str, str]] = []
    for i, (start, end, key, _pad) in enumerate(found):
        value_end = found[i + 1][0] if i + 1 < len(found) else len(text)
        pairs.append((start, key, text[end:value_end].strip(" ,")))
    return pairs


def pairs_from_matches(matched: list[tuple[int, str, str]]) -> list[tuple[str, str]]:
    pairs: list[tuple[str, str]] = []
    for _start, key, value in matched:
        timed = TIME_TAIL_RE.match(value)
        if timed and ":" not in timed.group("head"):
            pairs.append((key, timed.group("head").strip(" ,")))
            pairs.append((timed.group("key").strip(), timed.group("value").strip()))
        else:
            pairs.append((key, value))
    return pairs


def structure_detail(line: str) -> Any:
    clauses = IS_SPLIT_RE.split(line)
    if len(clauses) >= 2:
        facts: dict[str, Any] = {}
        for clause in clauses:
            m = IS_CLAUSE_RE.match(clause.strip())
            if not m or "." in m.group("key"):
                return line
            facts[m.group("key").strip()] = clean_value(m.group("value").strip())
        return facts
    timed = TIME_TAIL_RE.match(line)
    if timed and ":" not in timed.group("head"):
        return {
            "detail": timed.group("head").strip(),
            timed.group("key").strip(): clean_value(timed.group("value").strip()),
        }
    return line


def clean_value(value: str) -> Any:
    text = value.strip()
    if text in ("", "--"):
        return None
    if text == "Yes":
        return True
    if text == "No":
        return False
    if re.fullmatch(r"-?(?:0|[1-9]\d*)", text):
        return int(text)
    if re.fullmatch(r"-?(?:0|[1-9]\d*)\.\d+", text):
        number = float(text)
        if text == format(number, "f").rstrip("0").rstrip("."):
            return number
    return text


def clean_attr(value: str) -> Any:
    text = value.strip().rstrip(",").rstrip(";").strip()
    if len(text) >= 2 and text[0] == text[-1] and text[0] in "\"'":
        text = text[1:-1]
    if text in ("-", "--"):
        return None
    return clean_value(text)


def split_unquoted(text: str, separator: str) -> list[str]:
    parts: list[str] = []
    buf: list[str] = []
    quote = ""
    for char in text:
        if quote:
            buf.append(char)
            if char == quote:
                quote = ""
            continue
        if char in "\"'":
            quote = char
            buf.append(char)
            continue
        if char == separator:
            parts.append("".join(buf))
            buf = []
            continue
        buf.append(char)
    parts.append("".join(buf))
    return parts


def _split_top(text: str, sep: str) -> list[str]:
    """Split on literal `sep`, keeping quotes and brackets intact."""
    parts: list[str] = []
    buf: list[str] = []
    depth = 0
    quote = ""
    openers, closers = set("([{<"), set(")]}>")
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        if quote:
            buf.append(ch)
            if ch == quote:
                quote = ""
            i += 1
            continue
        if ch in "\"'`":
            quote = ch
            buf.append(ch)
            i += 1
            continue
        if ch in openers:
            depth += 1
            buf.append(ch)
            i += 1
            continue
        if ch in closers:
            depth = max(0, depth - 1)
            buf.append(ch)
            i += 1
            continue
        if depth == 0 and text.startswith(sep, i):
            parts.append("".join(buf))
            buf = []
            i += len(sep)
            continue
        buf.append(ch)
        i += 1
    parts.append("".join(buf))
    return parts


def equals_pairs(text: str, pattern: re.Pattern[str]) -> dict[str, Any]:
    matches = [
        m for m in pattern.finditer(text)
        if text[: m.start()].count('"') % 2 == 0
        and text[: m.start()].count("'") % 2 == 0
    ]
    pairs: dict[str, Any] = {}
    for i, m in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        pairs[m.group("key").strip()] = clean_attr(text[m.end():end])
    return pairs


def colon_pairs(text: str) -> dict[str, Any]:
    pairs: dict[str, Any] = {}
    for part in split_unquoted(text, ";"):
        piece = part.strip()
        if not piece:
            continue
        key, sep, value = piece.partition(":")
        if not sep or not re.fullmatch(r"[A-Za-z][A-Za-z0-9 _./()-]{0,40}", key.strip()):
            return {}
        pairs[key.strip()] = clean_attr(value)
    return pairs


def summary_and_params(text: str) -> tuple[str, str]:
    m = re.match(r"^(?P<summary>.*)\s\((?P<params>.*)\)\s*$", text.strip())
    if not m:
        return text.strip(), ""
    return m.group("summary").strip(), m.group("params").strip()


def parameter_pairs(text: str) -> dict[str, Any]:
    if not text:
        return {}
    if ";" in text:
        paired = colon_pairs(text)
        if paired:
            return paired
    parts = [p.strip() for p in split_unquoted(text, ",") if p.strip()]
    if len(parts) >= 2:
        combined: dict[str, Any] = {}
        ok = True
        for part in parts:
            m = KV_INLINE_RE.match(part)
            if not m:
                ok = False
                break
            combined[m.group(1).strip()] = clean_attr(m.group(2))
        if ok and combined:
            return combined
    return equals_pairs(text, EQ_RE)


# ===================== log parsing (Huawei + Cisco) =====================

def _parse_event_body(entry: dict[str, Any], body: str) -> None:
    prefix, separator, rest = body.partition(";")
    attributes = equals_pairs(prefix, HYPHEN_EQ_RE) if separator else {}
    summary, params = summary_and_params(rest if separator else body)
    paired = parameter_pairs(params)
    if paired:
        attributes.update(paired)
        if summary:
            entry["summary"] = summary
    elif params:
        entry["summary"] = f"{summary} ({params})".strip()
    elif summary:
        entry["summary"] = summary
    if attributes:
        entry["attributes"] = attributes


def parse_log(match: re.Match[str]) -> dict[str, Any] | None:
    message = match.group("message").strip()
    event = EVENT_RE.match(message)
    if event is None and "%%" not in message:
        return None
    entry: dict[str, Any] = {"time": match.group("time"), "host": match.group("host")}
    if event is None:
        entry["message"] = message
        return entry
    entry["vendor"] = "huawei"
    entry["module"] = event.group("module")
    entry["severity"] = int(event.group("severity"))
    entry["event"] = event.group("name")
    if event.group("flag"):
        entry["flag"] = event.group("flag")
    _parse_event_body(entry, event.group("body"))
    return entry


def parse_cisco_log(match: re.Match[str]) -> dict[str, Any] | None:
    message = match.group("message").strip()
    entry: dict[str, Any] = {"time": match.group("time")}
    if match.group("tz"):
        entry["timezone"] = match.group("tz")
    event = CISCO_EVENT_RE.match(message)
    if event is None:
        entry["message"] = message
        return entry
    entry["vendor"] = "cisco"
    entry["module"] = event.group("module")
    entry["severity"] = int(event.group("severity"))
    entry["event"] = event.group("name")
    _parse_event_body(entry, event.group("body"))
    return entry


def log_entries(line: str) -> list[dict[str, Any]]:
    starts = [m.start() for m in LOG_START_RE.finditer(line)]
    if starts and starts[0] == 0 and len(starts) > 1:
        entries = []
        for i, start in enumerate(starts):
            end = starts[i + 1] if i + 1 < len(starts) else len(line)
            m = LOG_LINE_RE.match(line[start:end].strip())
            if m:
                parsed = parse_log(m)
                if parsed:
                    entries.append(parsed)
        return entries
    m = LOG_LINE_RE.match(line)
    if m:
        parsed = parse_log(m)
        return [parsed] if parsed else []
    m = CISCO_LOG_RE.match(line)
    if m:
        parsed = parse_cisco_log(m)
        return [parsed] if parsed else []
    return []


# ===================== config block detection =====================

def is_config_block(lines: list[str]) -> bool:
    hits = seps = 0
    for line in lines:
        s = line.strip()
        if not s:
            continue
        if CONFIG_SEP_RE.match(s):
            seps += 1
        elif CONFIG_LINE_RE.match(s):
            hits += 1
    return seps >= 1 and hits >= 2


def slice_config(lines: list[str]) -> dict[str, Any]:
    sections: list[dict[str, Any]] = []
    current: list[str] = []
    for line in lines:
        if CONFIG_SEP_RE.match(line.strip()):
            if any(l.strip() for l in current):
                sections.append({"lines": current})
                current = []
            continue
        current.append(line.rstrip())
    if any(l.strip() for l in current):
        sections.append({"lines": current})
    cleaned: list[dict[str, Any]] = []
    for sec in sections:
        body = sec["lines"]
        while body and not body[0].strip():
            body = body[1:]
        while body and not body[-1].strip():
            body = body[:-1]
        if body:
            cleaned.append({"lines": body})
    return {"config": cleaned}


# ===================== universal single-line ladder =====================

def _wrap_words(text: str, width: int) -> list[str]:
    words = text.split()
    if not words:
        return [text]
    out: list[str] = []
    cur = words[0]
    for w in words[1:]:
        if len(cur) + 1 + len(w) <= width:
            cur = f"{cur} {w}"
        else:
            out.append(cur)
            cur = w
    out.append(cur)
    return out


def _try_embedded_json(text: str) -> Any | None:
    s = text.strip()
    if s[:1] not in ("{", "["):
        return None
    try:
        parsed = json.loads(s)
    except json.JSONDecodeError:
        return None
    return parsed if isinstance(parsed, (dict, list)) else None


def _try_log(text: str) -> dict[str, Any] | None:
    entries = log_entries(text)
    if not entries:
        return None
    return entries[0] if len(entries) == 1 else {"entries": entries}


def _try_key_value_line(text: str) -> dict[str, Any] | None:
    matches = field_matches(text)
    if len(matches) < 2:
        return None
    result: dict[str, Any] = {}
    if matches[0][0] > 0:
        prefix = text[: matches[0][0]].strip(" \t,;|")
        if prefix:
            result["prefix"] = prefix
    result["fields"] = {k: clean_value(v) for _s, k, v in matches}
    return result


def _try_token_pairs(text: str) -> dict[str, Any] | None:
    tokens = text.split()
    if len(tokens) < 2:
        return None
    pairs: dict[str, Any] = {}
    for tok in tokens:
        m = KV_INLINE_RE.match(tok)
        if not m:
            return None
        pairs[m.group(1)] = clean_value(m.group(2))
    return {"fields": pairs}


def _try_delimiter(text: str, sep: str) -> dict[str, Any] | None:
    parts = [p.strip() for p in _split_top(text, sep) if p.strip()]
    if len(parts) < 2 or any(len(p) > PART_MAX for p in parts):
        return None
    return {"parts": parts}


def _try_brackets(text: str) -> dict[str, Any] | None:
    segments: list[str] = []
    depth = 0
    quote = ""
    start = 0
    groups = 0
    i, n = 0, len(text)
    openers, closers = set("([{<"), set(")]}>")
    while i < n:
        ch = text[i]
        if quote:
            if ch == quote:
                quote = ""
            i += 1
            continue
        if ch in "\"'`":
            quote = ch
            i += 1
            continue
        if ch in openers:
            depth += 1
            i += 1
            continue
        if ch in closers:
            depth = max(0, depth - 1)
            if depth == 0:
                j = i + 1
                while j < n and text[j] in " ,;|":
                    j += 1
                segments.append(text[start:j].strip(" ,;|"))
                start = j
                groups += 1
                i = j
                continue
            i += 1
            continue
        i += 1
    if groups < 2:
        return None
    if start < n:
        tail = text[start:].strip(" ,;|")
        if tail:
            segments.append(tail)
    segments = [s for s in segments if s]
    return {"parts": segments} if len(segments) >= 2 else None


def _try_clauses(text: str) -> dict[str, Any] | None:
    for regex in (IS_SPLIT_RE, CLAUSE_RE):
        hits = [m.start() for m in regex.finditer(text)]
        if not hits:
            continue
        parts: list[str] = []
        prev = 0
        for start in hits:
            parts.append(text[prev:start].strip())
            prev = start + 1
            while prev < len(text) and text[prev] == " ":
                prev += 1
        parts.append(text[prev:].strip())
        parts = [p for p in parts if p]
        if len(parts) >= 2:
            return {"parts": parts}
    return None


def _try_sentences(text: str) -> dict[str, Any] | None:
    parts = [p.strip() for p in SENTENCE_RE.split(text) if p.strip()]
    return {"parts": parts} if len(parts) >= 2 else None


def slice_line(text: str) -> Any:
    """Guaranteed slicer for one long line — never returns the input."""
    rules = (
        _try_embedded_json,
        _try_log,
        _try_key_value_line,
        _try_token_pairs,
        lambda t: _try_delimiter(t, " | "),
        lambda t: _try_delimiter(t, " ; "),
        lambda t: _try_delimiter(t, "; "),
        lambda t: _try_delimiter(t, "\t"),
        _try_brackets,
        _try_clauses,
        _try_sentences,
    )
    for rule in rules:
        r = rule(text)
        if r is not None:
            return r
    return {"wrapped": _wrap_words(text, PART_MAX)}


def slice_multiline(value: str) -> Any:
    lines = value.split("\n")
    if all(len(l) <= MAX_LEN for l in lines):
        return value
    return {"lines": [
        line if len(line) <= MAX_LEN else slice_line(line)
        for line in lines
    ]}


# ===================== tables =====================

def column_spans(header: str) -> list[tuple[int, int, str]]:
    names = [p.strip() for p in GAP_RE.split(header.rstrip()) if p.strip()]
    found: list[tuple[int, str]] = []
    search = 0
    for name in names:
        start = header.find(name, search)
        if start < 0:
            start = search
        found.append((start, name))
        search = start + len(name)
    spans: list[tuple[int, int, str]] = []
    for i, (start, name) in enumerate(found):
        end = found[i + 1][0] if i + 1 < len(found) else max(len(header), start + len(name))
        spans.append((start, end, name))
    return spans


def refine_spans(
    header: str,
    rows: list[str],
    spans: list[tuple[int, int, str]],
) -> list[tuple[int, int, str]]:
    if not rows:
        return spans
    refined: list[tuple[int, int, str]] = []
    for start, end, name in spans:
        groups: list[list[str]] = []
        ok = True
        for row in rows:
            cell = row[start:end] if start < len(row) else ""
            parts = [p.strip() for p in GAP_RE.split(cell) if p.strip()]
            if len(parts) < 2:
                ok = False
                break
            groups.append(parts)
        if not ok or any(len(g) != len(groups[0]) for g in groups):
            refined.append((start, end, name))
            continue
        count = len(groups[0])
        words = name.split()
        if len(words) < count:
            refined.append((start, end, name))
            continue
        names = words[: count - 1] + [" ".join(words[count - 1:])]
        header_cell = header[start:end]
        points = [start]
        search = 0
        located = True
        for sub in names[1:]:
            at = header_cell.find(sub, search)
            if at < 0:
                located = False
                break
            points.append(start + at)
            search = at + len(sub)
        if not located:
            refined.append((start, end, name))
            continue
        for i, sub in enumerate(names):
            sub_start = points[i]
            sub_end = points[i + 1] if i + 1 < len(points) else end
            refined.append((sub_start, sub_end, sub))
    return refined


def slice_row(line: str, spans: list[tuple[int, int, str]]) -> dict[str, Any]:
    row: dict[str, Any] = {}
    for i, (start, end, name) in enumerate(spans):
        cell = line[start:] if i == len(spans) - 1 else line[start:end]
        row[name] = clean_value(cell.strip())
    return row


def try_table(lines: list[str], index: int) -> tuple[dict[str, Any] | None, int]:
    header = lines[index].rstrip("\n")
    stripped = header.strip()
    if not stripped or field_matches(stripped) or log_entries(stripped) or HEADING_RE.match(stripped):
        return None, index
    nxt = index + 1
    while nxt < len(lines) and not lines[nxt].strip():
        nxt += 1
    if nxt < len(lines) and is_dash(lines[nxt]):
        return _dash_table(header, lines, nxt + 1)
    return _spaced_table(lines, index)


def _dash_table(header: str, lines: list[str], start: int) -> tuple[dict[str, Any] | None, int]:
    spans = column_spans(header)
    if len(spans) < 2:
        return None, start
    rows: list[str] = []
    cursor = start
    while cursor < len(lines) and lines[cursor].strip() and not is_dash(lines[cursor]):
        if field_matches(lines[cursor].strip()) or log_entries(lines[cursor].strip()):
            break
        rows.append(lines[cursor].rstrip("\n"))
        cursor += 1
    spans = refine_spans(header, rows, spans)
    records = [slice_row(row, spans) for row in rows]
    return {"columns": [name for _s, _e, name in spans], "rows": records}, cursor


def _spaced_table(lines: list[str], index: int) -> tuple[dict[str, Any] | None, int]:
    header = lines[index].strip()
    columns = [p.strip() for p in GAP_RE.split(header) if p.strip()]
    if len(columns) < 2 or ":" in header:
        return None, index
    rows = []
    cursor = index + 1
    while cursor < len(lines) and lines[cursor].strip():
        stripped = lines[cursor].strip()
        if field_matches(stripped) or log_entries(stripped) or is_dash(stripped) or ":" in stripped:
            break
        parts = [p.strip() for p in GAP_RE.split(stripped) if p.strip()]
        if len(parts) < 2 or len(parts) > len(columns):
            break
        row = {columns[i]: clean_value(parts[i]) if i < len(parts) else None
               for i in range(len(columns))}
        rows.append(row)
        cursor += 1
    if not rows:
        return None, index
    return {"columns": columns, "rows": rows}, cursor


# ===================== block parser =====================

def new_block() -> dict[str, Any]:
    return {
        "title": "",
        "records": [{"fields": {}}],
        "sections": [],
        "entries": [],
        "details": [],
        "open_key": None,
        "open_indent": 0,
        "open_wide": False,
    }


def block_has_content(block: dict[str, Any]) -> bool:
    return bool(
        block["title"] or block["entries"] or block["details"]
        or block["sections"]
        or any(rec["fields"] for rec in block["records"])
    )


def render_block(block: dict[str, Any]) -> dict[str, Any] | None:
    if not block_has_content(block):
        return None
    rendered: dict[str, Any] = {}
    if block["title"]:
        rendered["title"] = block["title"]
    records = [r for r in block["records"] if r["fields"]]
    if records:
        rendered["records"] = records
    if block["sections"]:
        rendered["sections"] = [
            {"title": s["title"], **({"fields": s["fields"]} if s["fields"] else {})}
            for s in block["sections"]
        ]
    if block["entries"]:
        rendered["entries"] = block["entries"]
    if block["details"]:
        rendered["details"] = block["details"]
    return rendered or None


def promote_title(block: dict[str, Any], key: str) -> str:
    m = re.match(r"^(?P<name>\S+)\s+(?P<rest>.+)$", key)
    if m and not block["title"] and re.search(r"\d", m.group("name")) and "/" in m.group("name"):
        block["title"] = m.group("name")
        return m.group("rest")
    return key


def put_field(block: dict[str, Any], key: str, value: Any, indent: int) -> None:
    target = block["sections"][-1] if block["sections"] and indent > 0 else None
    if target is None:
        record = block["records"][-1]
        if key in record["fields"]:
            record = {"fields": {}}
            block["records"].append(record)
        record["fields"][key] = value
        block["open_record"] = record
        return
    if key in target["fields"]:
        target = {"title": target["title"], "fields": {}}
        block["sections"].append(target)
    target["fields"][key] = value
    block["open_record"] = target


def append_value(block: dict[str, Any], text: str) -> None:
    holder = block.get("open_record")
    key = block.get("open_key")
    fields = None
    if isinstance(holder, dict) and "fields" in holder:
        fields = holder["fields"]
    elif block["records"] and key in block["records"][-1]["fields"]:
        fields = block["records"][-1]["fields"]
    if fields is None or key not in fields:
        block["title"] = text if not block["title"] else block["title"] + "\n" + text
        return
    cur = fields[key]
    fields[key] = text if cur is None else f"{cur}\n{text}"


def keep_wide(block: dict[str, Any], lines: list[str], index: int, stripped: str) -> bool:
    if not block.get("open_wide") or not block.get("open_key"):
        return False
    if HEADING_RE.match(stripped) or log_entries(stripped) or is_section_line(lines, index):
        return False
    m = field_matches(stripped)
    if m and m[0][0] == 0 and colon_pad(stripped) >= 1:
        return False
    if len(m) == 1 and m[0][0] == 0 and m[0][2] == "":
        return False
    return True


def is_section_line(lines: list[str], index: int) -> bool:
    stripped = lines[index].strip()
    if not stripped or field_matches(stripped) or log_entries(stripped) \
            or is_dash(stripped) or HEADING_RE.match(stripped):
        return False
    nxt = index + 1
    while nxt < len(lines) and not lines[nxt].strip():
        nxt += 1
    if nxt >= len(lines):
        return False
    if indent_of(lines[nxt]) <= indent_of(lines[index]):
        return False
    m = field_matches(lines[nxt].strip())
    return bool(m) and m[0][0] == 0


def parse_blocks(lines: list[str]) -> list[dict[str, Any]]:
    blocks: list[dict[str, Any]] = []
    block = new_block()
    index = 0

    def finish() -> None:
        nonlocal block
        block["open_key"] = None
        block["open_wide"] = False
        rendered = render_block(block)
        if rendered:
            blocks.append(rendered)
        block = new_block()

    while index < len(lines):
        if not lines[index].strip():
            index += 1
            continue
        if is_dash(lines[index]):
            index += 1
            continue
        table, nxt = try_table(lines, index)
        if table is not None:
            finish()
            blocks.append({"table": table})
            index = nxt
            continue
        stripped = lines[index].strip()
        indent = indent_of(lines[index])
        logs = log_entries(stripped)
        if logs:
            block["open_key"] = None
            block["open_wide"] = False
            block["entries"].extend(logs)
            index += 1
            continue
        if HEADING_RE.match(stripped):
            finish()
            block["title"] = stripped.rstrip(":")
            index += 1
            continue
        if keep_wide(block, lines, index, stripped):
            append_value(block, stripped)
            index += 1
            continue
        matched = field_matches(stripped)
        if len(matched) == 1 and matched[0][0] == 0 and matched[0][2] == "":
            block["open_key"] = None
            block["open_wide"] = False
            block["sections"].append({"title": matched[0][1], "fields": {}})
            index += 1
            continue
        if matched and matched[0][0] != 0:
            block["open_key"] = None
            block["open_wide"] = False
            block["details"].append(structure_detail(stripped))
            index += 1
            continue
        if matched and matched[0][0] == 0:
            stored = ""
            for key, raw in pairs_from_matches(matched):
                stored = promote_title(block, key)
                put_field(block, stored, clean_value(raw), indent)
            block["open_key"] = stored or None
            block["open_indent"] = indent
            block["open_wide"] = colon_pad(stripped) >= 3
            index += 1
            continue
        if is_section_line(lines, index):
            block["open_key"] = None
            block["open_wide"] = False
            block["sections"].append({"title": stripped, "fields": {}})
            index += 1
            continue
        if re.search(r"\bis\b", stripped):
            block["open_key"] = None
            block["open_wide"] = False
            block["details"].append(structure_detail(stripped))
            index += 1
            continue
        if block["open_key"] is not None and indent >= block["open_indent"]:
            append_value(block, stripped)
            index += 1
            continue
        # Universal fallback: never leave a long line unsliced
        if len(stripped) > MAX_LEN:
            finish()
            blocks.append(slice_line(stripped))
            index += 1
            continue
        if block_has_content(block):
            finish()
        block["title"] = stripped if not block["title"] else block["title"] + "\n" + stripped
        index += 1
    finish()
    return blocks


# ===================== text structuring =====================

def looks_like_command(lines: list[str], blocks: list[dict[str, Any]]) -> bool:
    aligned = compact = logs = config_lines = 0
    for line in lines:
        s = line.strip()
        if not s:
            continue
        if log_entries(s):
            logs += 1
        matched = field_matches(s)
        if matched and matched[0][0] == 0 and colon_pad(s) >= 2:
            aligned += 1
        elif matched and matched[0][0] == 0:
            compact += 1
        if CONFIG_LINE_RE.match(s):
            config_lines += 1
    if logs or aligned >= 2 or compact >= 3 or config_lines >= 3:
        return True
    return any(
        "table" in block or "entries" in block or "config" in block
        for block in blocks
    )


def structure_text(text: str) -> dict[str, Any] | None:
    return structure_text_for_family("generic_cli", text)


def structure_text_for_family(family: str, text: str) -> dict[str, Any] | None:
    """Shape-based CLI parse; known families may accept weaker CLI signals."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if family in _CONFIG_FAMILIES and is_config_block(lines):
        return slice_config(lines)
    blocks = parse_blocks(lines)
    if not blocks:
        return None
    heading_lines = sum(
        1 for line in lines if line.strip() and HEADING_RE.match(line.strip())
    )
    family_trust = family in (
        _BLOCK_FAMILIES | _TABLE_FIRST_FAMILIES | _CONFIG_FAMILIES
    )
    if family in ("lldp_neighbor", "lldp_neighbor_brief") and heading_lines >= 1:
        return blocks[0] if len(blocks) == 1 else {"blocks": blocks}
    if looks_like_command(lines, blocks):
        return blocks[0] if len(blocks) == 1 else {"blocks": blocks}
    if family_trust:
        return blocks[0] if len(blocks) == 1 else {"blocks": blocks}
    return None


def transform_document(document: Any) -> Any:
    return _transform_node(document)




def structure_switch_output(command: str, text: str) -> Any:
    return parse_cli_output(command, text)

class Route:
    __slots__ = ("parser_id", "vendor", "pattern", "parse", "validate")

    def __init__(
        self,
        parser_id: str,
        vendor: str,
        pattern: re.Pattern[str],
        parse: ParserFn,
        validate: ValidatorFn,
    ) -> None:
        self.parser_id = parser_id
        self.vendor = vendor
        self.pattern = pattern
        self.parse = parse
        self.validate = validate


def _is_dash(text: str) -> bool:
    s = text.strip()
    return len(s) >= 3 and s.count("-") >= len(s) * 0.8


def field_pairs(text: str) -> list[tuple[str, str]]:
    """Key/value tuples for legacy block helpers (uses the strict ``field_matches``)."""
    return pairs_from_matches(field_matches(text))


def clean_value(value: str) -> Any:
    text = value.strip()
    if text in ("", "--"):
        return None
    if text == "Yes":
        return True
    if text == "No":
        return False
    if re.fullmatch(r"-?(?:0|[1-9]\d*)", text):
        return int(text)
    return text


def column_table(lines: list[str]) -> dict[str, Any] | None:
    if not lines:
        return None
    header = lines[0].strip()
    if ":" in header or len(header) < 3:
        return None
    columns = [p.strip() for p in GAP_RE.split(header) if p.strip()]
    if len(columns) < 2:
        return None
    start = 1
    if len(lines) > 1 and _is_dash(lines[1]):
        start = 2
    rows: list[dict[str, Any]] = []
    for line in lines[start:]:
        stripped = line.strip()
        if not stripped or _is_dash(stripped):
            break
        parts = [p.strip() for p in GAP_RE.split(stripped) if p.strip()]
        if len(parts) < 2:
            break
        row = {columns[i]: clean_value(parts[i]) if i < len(parts) else None for i in range(len(columns))}
        rows.append(row)
    if not rows and not any(HEADING_RE.match(l.strip()) for l in lines):
        return None
    return {"columns": columns, "rows": rows}


def parse_block_output(text: str) -> dict[str, Any] | None:
    lines = text.replace("\r\n", "\n").split("\n")
    blocks: list[dict[str, Any]] = []
    current: dict[str, Any] = {"title": None, "fields": {}, "headings": []}
    open_key: str | None = None
    open_indent = 0

    def flush() -> None:
        nonlocal current
        if current["title"] or current["fields"] or current["headings"]:
            blocks.append({k: v for k, v in current.items() if v})
        current = {"title": None, "fields": {}, "headings": []}

    for raw in lines:
        if not raw.strip():
            continue
        if _is_dash(raw):
            continue
        stripped = raw.strip()
        indent = len(raw) - len(raw.lstrip(" "))
        if HEADING_RE.match(stripped):
            flush()
            current["title"] = stripped.rstrip(":")
            continue
        matched = field_pairs(stripped)
        if matched:
            flush()
            current = {"title": None, "fields": {}, "headings": []}
            for key, val in matched:
                current["fields"][key] = clean_value(val)
            open_key = matched[-1][0]
            open_indent = indent
            continue
        if open_key and indent > open_indent and open_key in current.get("fields", {}):
            prev = current["fields"][open_key]
            current["fields"][open_key] = f"{prev}\n{stripped}" if prev else stripped
            continue
        if HEADING_RE.match(stripped):
            current.setdefault("headings", []).append(stripped.rstrip(":"))
        elif current["fields"] or current["title"]:
            blocks.append(current)
            current = {"title": stripped, "fields": {}, "headings": []}
    flush()
    if not blocks:
        return None
    return {"blocks": blocks} if len(blocks) > 1 else blocks[0]


def parse_logbuffer(text: str) -> dict[str, Any] | None:
    lines = text.replace("\r\n", "\n").split("\n")
    header: dict[str, Any] = {}
    entries: list[dict[str, Any]] = []
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        matched = field_pairs(stripped)
        if matched and not entries:
            for key, val in matched:
                header[key] = clean_value(val)
            continue
        ent = parse_log_line(stripped)
        if ent:
            entries.append(ent)
    if not header and not entries:
        return None
    out: dict[str, Any] = {}
    if header:
        out["header"] = header
    if entries:
        out["entries"] = entries
    return out or None


def parse_log_line(line: str) -> dict[str, Any] | None:
    m = LOG_LINE_RE.match(line)
    if not m:
        m2 = CISCO_LOG_RE.match(line)
        if not m2:
            return None
        msg = m2.group("message").strip()
        ev = CISCO_EVENT_RE.match(msg)
        entry: dict[str, Any] = {"time": m2.group("time"), "vendor": "cisco"}
        if ev:
            entry["module"] = ev.group("module")
            entry["severity"] = int(ev.group("severity"))
            entry["event"] = ev.group("name")
            entry["body"] = ev.group("body")
        else:
            entry["message"] = msg
        return entry
    msg = m.group("message").strip()
    ev = EVENT_RE.match(msg)
    entry = {"time": m.group("time"), "host": m.group("host"), "vendor": "huawei"}
    if ev:
        entry["module"] = ev.group("module")
        entry["severity"] = int(ev.group("severity"))
        entry["event"] = ev.group("name")
        if ev.group("flag"):
            entry["flag"] = ev.group("flag")
        entry["body"] = ev.group("body")
    else:
        entry["message"] = msg
    return entry


def parse_lldp_brief(text: str) -> dict[str, Any] | None:
    lines = [l for l in text.replace("\r\n", "\n").split("\n") if l.strip()]
    table = column_table(lines)
    if table:
        return {"table": table}
    return parse_block_output(text)


def parse_lldp_detail(text: str) -> dict[str, Any] | None:
    blk = parse_block_output(text)
    if blk:
        return blk
    headings = [l.strip() for l in lines if HEADING_RE.match(l.strip())] if (lines := text.splitlines()) else []
    if headings:
        return {"headings": headings}
    return None


def parse_arp(text: str) -> dict[str, Any] | None:
    lines = [l for l in text.replace("\r\n", "\n").split("\n") if l.strip() and not _is_dash(l)]
    table = column_table(lines)
    return {"table": table} if table else None


def parse_interface(text: str) -> dict[str, Any] | None:
    return parse_block_output(text)


def val_nonempty_table(result: dict[str, Any], _raw: str) -> tuple[bool, list[str]]:
    t = result.get("table") or {}
    if t.get("rows") or t.get("columns"):
        return True, []
    if result.get("tables"):
        return True, []
    if "blocks" in result or "fields" in result or "records" in result:
        return True, []
    return False, ["expected table or block fields"]


def _count_parsed_fields(result: dict[str, Any]) -> int:
    total = 0
    if isinstance(result.get("fields"), dict):
        total += len(result["fields"])
    blocks = result.get("blocks")
    items: list[dict[str, Any]] = blocks if isinstance(blocks, list) else [result]
    for block in items:
        if not isinstance(block, dict):
            continue
        for rec in block.get("records") or []:
            if isinstance(rec, dict) and isinstance(rec.get("fields"), dict):
                total += len(rec["fields"])
        if isinstance(block.get("fields"), dict):
            total += len(block["fields"])
    return total


def val_blocks_or_headings(result: dict[str, Any], raw: str) -> tuple[bool, list[str]]:
    if _count_parsed_fields(result) > 0:
        return True, []
    if result.get("blocks") or result.get("fields") or result.get("headings"):
        return True, []
    if HEADING_RE.search(raw.replace("\r\n", "\n")):
        return False, ["LLDP neighbor heading without parsed fields"]
    if result.get("sections") or result.get("entries"):
        return True, []
    if result.get("title") and not result.get("details"):
        return False, ["title-only LLDP block"]
    if result.get("title"):
        return True, []
    return False, ["expected LLDP detail blocks"]


def val_log(result: dict[str, Any], _raw: str) -> tuple[bool, list[str]]:
    if result.get("header") or result.get("entries"):
        return True, []
    if result.get("records") or result.get("blocks"):
        return True, []
    return False, ["expected log header or entries"]


def val_interface(result: dict[str, Any], raw: str) -> tuple[bool, list[str]]:
    if not raw.strip():
        return True, []
    if result.get("blocks") or result.get("fields") or result.get("records") or result.get("sections"):
        return True, []
    return False, ["expected interface fields"]


def val_passthrough(result: dict[str, Any], _raw: str) -> tuple[bool, list[str]]:
    return bool(result), []


ROUTES: list[Route] = [
    Route(
        "huawei_lldp_neighbor_brief",
        "huawei",
        re.compile(r"^display\s+lldp\s+neighbor\s+brief\b", re.I),
        parse_lldp_brief,
        val_nonempty_table,
    ),
    Route(
        "cisco_lldp_neighbor_brief",
        "cisco",
        re.compile(r"^show\s+lldp\s+neighbors?\s+brief\b", re.I),
        parse_lldp_brief,
        val_nonempty_table,
    ),
    Route(
        "huawei_lldp_neighbor",
        "huawei",
        re.compile(r"^display\s+lldp\s+neighbor(?:\s+detail)?\b", re.I),
        parse_lldp_detail,
        val_blocks_or_headings,
    ),
    Route(
        "cisco_lldp_neighbor",
        "cisco",
        re.compile(r"^show\s+lldp\s+neighbors?(?:\s+detail)?\b", re.I),
        parse_lldp_detail,
        val_blocks_or_headings,
    ),
    Route(
        "huawei_arp",
        "huawei",
        re.compile(r"^display\s+arp\b", re.I),
        parse_arp,
        val_nonempty_table,
    ),
    Route(
        "cisco_arp",
        "cisco",
        re.compile(r"^show\s+(?:ip\s+)?arp\b", re.I),
        parse_arp,
        val_nonempty_table,
    ),
    Route(
        "huawei_logbuffer",
        "huawei",
        re.compile(r"^display\s+logbuffer\b", re.I),
        parse_logbuffer,
        val_log,
    ),
    Route(
        "cisco_logging",
        "cisco",
        re.compile(r"^show\s+logging\b", re.I),
        parse_logbuffer,
        val_log,
    ),
    Route(
        "huawei_interface",
        "huawei",
        re.compile(r"^display\s+interface\s+\S+", re.I),
        parse_interface,
        val_interface,
    ),
    Route(
        "cisco_interface",
        "cisco",
        re.compile(r"^show\s+(?:ip\s+)?interface\s+\S+", re.I),
        parse_interface,
        val_interface,
    ),
]


def resolve_route(command: str, vendor_hint: str) -> Route | None:
    cmd = command.strip()
    for route in ROUTES:
        if route.vendor not in (vendor_hint, "unknown") and vendor_hint != "unknown":
            if route.vendor != vendor_hint:
                continue
        if route.pattern.search(cmd):
            return route
    return None




# ── capture units ──────────────────────────────────────────────────────────


def _match_key(node: dict[str, Any], names: frozenset[str]) -> str | None:
    low = {n.casefold() for n in names}
    for key in node:
        if key.casefold() in low:
            return key
    return None


def command_field(node: dict[str, Any]) -> tuple[str, str] | None:
    key = _match_key(node, _COMMAND_KEYS)
    if key is None or not isinstance(node.get(key), str):
        return None
    text = node[key].strip()
    return (key, text) if text else None


def output_field(node: dict[str, Any]) -> str | None:
    return _match_key(node, _OUTPUT_KEYS)


def is_capture_unit(node: dict[str, Any]) -> bool:
    return command_field(node) is not None and output_field(node) is not None


def process_output(command: str, text: str, parent: dict[str, Any]) -> Any:
    stripped = text.strip()
    if not stripped:
        return text
    if "\n" not in text and len(text) <= MAX_LEN:
        return text

    vendor = detect_vendor_hint(parent, command)
    parsed = parse_cli_output(command, text)
    if not isinstance(parsed, dict):
        return parsed

    route = resolve_route(command, vendor)
    if route:
        ok, errors = route.validate(parsed, text)
        parser_id = route.parser_id
    else:
        ok = any(
            k in parsed
            for k in (
                "blocks", "records", "sections", "entries", "tables", "table",
                "config", "cli_family", "columns", "rows",
            )
        )
        errors = [] if ok else ["structure incomplete"]
        parser_id = parsed.get("cli_family", "generic")

    body = dict(parsed)
    body["parser_id"] = parser_id
    body["vendor"] = vendor
    body["cli_command"] = command
    body["parse_ok"] = ok
    body["confidence"] = "high" if (ok and route) else ("medium" if ok else "low")
    if errors:
        body["errors"] = errors
    return body


# ── filter + transform ─────────────────────────────────────────────────────


def filter_collection(
    document: dict[str, Any],
    target_ips: list[str],
    target_commands: list[str],
) -> tuple[dict[str, Any], dict[str, Any]]:
    ip_set = set(target_ips) if target_ips else set()
    cmd_patterns = target_commands
    meta: dict[str, Any] = {
        "target_ips": sorted(ip_set),
        "commands": list(cmd_patterns),
        "matched_devices": 0,
        "matched_outputs": 0,
        "parse_failures": [],
        "found": False,
    }
    filtered: dict[str, Any] = {}
    for key, value in document.items():
        if key == "query":
            continue
        if isinstance(value, dict) and isinstance(value.get("devices"), list):
            section, dev_n, out_n = filter_section(value, ip_set, cmd_patterns)
            filtered[key] = section
            if dev_n:
                meta["matched_devices"] += dev_n
            meta["matched_outputs"] += out_n
        else:
            filtered[key] = value
    meta["found"] = meta["matched_outputs"] > 0
    if (
        HIDE_DEVICE_SUMMARY_WHEN_NO_COMMAND_MATCH
        and cmd_patterns
        and meta["matched_outputs"] == 0
    ):
        for section in filtered.values():
            if isinstance(section, dict):
                for device in section.get("devices") or []:
                    if isinstance(device, dict):
                        device.pop("brief", None)
                        device.pop("detail", None)
    return filtered, meta


def filter_section(
    section: dict[str, Any],
    ip_set: set[str],
    cmd_patterns: list[str],
) -> tuple[dict[str, Any], int, int]:
    devices_in = section.get("devices") or []
    kept_devices: list[Any] = []
    output_count = 0
    for device in devices_in:
        if not isinstance(device, dict):
            continue
        if ip_set and device.get("target_ip") not in ip_set:
            continue
        dev = dict(device)
        outputs = dev.get("raw_outputs")
        if not isinstance(outputs, list):
            kept_devices.append(dev)
            continue
        if cmd_patterns:
            outputs = [
                o
                for o in outputs
                if isinstance(o, dict) and command_matches(o.get("command"), cmd_patterns)
            ]
        else:
            outputs = [o for o in outputs if isinstance(o, dict)]
        dev["raw_outputs"] = outputs
        output_count += len(outputs)
        kept_devices.append(dev)
    out = dict(section)
    out["devices"] = kept_devices
    return out, len(kept_devices), output_count


def transform_capture_units(document: dict[str, Any], query: dict[str, Any]) -> dict[str, Any]:
    failures: list[dict[str, Any]] = []

    def walk(node: Any) -> Any:
        if isinstance(node, dict):
            if is_capture_unit(node):
                pair = command_field(node)
                out_key = output_field(node)
                assert pair and out_key
                _ck, cmd = pair
                raw = node.get(out_key)
                if isinstance(raw, str):
                    structured = process_output(cmd, raw, node)
                    if isinstance(structured, dict) and not structured.get("parse_ok", True):
                        failures.append({"command": cmd, "errors": structured.get("errors", [])})
                    node = {**node, out_key: structured}
                result = dict(node)
                for k, v in node.items():
                    if k == out_key or k == _ck:
                        continue
                    result[k] = walk(v)
                return result
            return {k: walk(v) for k, v in node.items()}
        if isinstance(node, list):
            return [walk(x) for x in node]
        return node

    out = walk(document)
    query["parse_failures"] = failures
    return out


def catalog_commands(document: dict[str, Any]) -> dict[str, Any]:
    counts: dict[str, int] = {}
    parsers: dict[str, int] = {}

    def walk(node: Any) -> None:
        if isinstance(node, dict):
            if is_capture_unit(node):
                pair = command_field(node)
                if pair:
                    cmd = pair[1]
                    counts[cmd] = counts.get(cmd, 0) + 1
                    route = resolve_route(cmd, detect_vendor_hint(node, cmd))
                    pid = route.parser_id if route else "unregistered"
                    parsers[pid] = parsers.get(pid, 0) + 1
            for v in node.values():
                walk(v)
        elif isinstance(node, list):
            for i in node:
                walk(i)

    walk(document)
    return {
        "cli_command_strings": sorted(counts),
        "cli_command_counts": counts,
        "parser_ids": parsers,
        "capture_units": sum(counts.values()),
    }


def exports_only_view(document: dict[str, Any]) -> dict[str, Any]:
    sections: dict[str, Any] = {}
    for name, section in document.items():
        if not isinstance(section, dict) or not isinstance(section.get("devices"), list):
            continue
        devices = []
        for dev in section["devices"]:
            if not isinstance(dev, dict):
                continue
            devices.append({
                "target_ip": dev.get("target_ip"),
                "raw_outputs": dev.get("raw_outputs", []),
            })
        sections[name] = {"devices": devices}
    return sections


def process(
    document: dict[str, Any],
    *,
    target_ips: list[str] | None = None,
    target_commands: list[str] | None = None,
    slice_outputs: bool = True,
    include_query: bool = True,
    output_mode: str | None = None,
) -> Any:
    ips = list(target_ips or [])
    cmds = list(target_commands or [])
    filtered, query = filter_collection(document, ips, cmds)
    query["cli_catalog"] = catalog_commands(filtered)
    if slice_outputs:
        filtered = transform_capture_units(filtered, query)
    mode = output_mode or OUTPUT_MODE
    body = exports_only_view(filtered) if mode == "exports_only" else filtered
    if not include_query:
        return body
    return {"query": query, **body}


def load_document(path: Path) -> Any:
    raw = path.read_text(encoding="utf-8-sig")
    if raw.lstrip()[:1] in "{[":
        return json.loads(raw)
    return raw


def run_self_test() -> int:
    samples = [
        (
            "display lldp neighbor brief",
            "Local Interface    Neighbor Dev   Neighbor Intf\n"
            "------------------------------------------------\n"
            "GE1/0/1           SW2              GE1/0/2\n",
            "huawei_lldp_neighbor_brief",
        ),
        (
            "display lldp neighbor",
            "GE1/0/1 has 1 neighbor(s):\n\nNeighbor index : 1\nChassis type : macAddress\n",
            "huawei_lldp_neighbor",
        ),
        (
            "show lldp neighbors brief",
            "Device ID        Local Intf     Hold-time  Capability\n"
            "Router           Gi0/1          120        B,R\n",
            "cisco_lldp_neighbor_brief",
        ),
    ]
    failed = 0
    for cmd, text, expect_parser in samples:
        parent = {"command": cmd, "output": text}
        result = process_output(cmd, text, parent)
        pid = result.get("parser_id", "") or result.get("cli_family", "")
        ok = result.get("parse_ok", False)
        fam = result.get("cli_family", "")
        ok_match = (
            pid == expect_parser
            or fam == expect_parser
            or fam == expect_parser.replace("huawei_", "").replace("cisco_", "")
            or pid == fam
        )
        if not ok_match or not ok:
            print(f"FAIL {cmd!r}: parser_id={pid!r} parse_ok={ok}")
            failed += 1
        else:
            print(f"OK   {cmd!r} -> {pid}")
    return 1 if failed else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Standalone CLI export JSON processor.")
    parser.add_argument("input", nargs="?", help="Collection JSON path")
    parser.add_argument("-o", "--output", help="Write result here (stdout if omitted)")
    parser.add_argument("--ip", action="append", help="Filter target_ip (repeatable)")
    parser.add_argument("--command", action="append", help="Exact CLI command filter (repeatable)")
    parser.add_argument("--no-slice", action="store_true", help="Filter only; do not structure output")
    parser.add_argument(
        "--mode",
        choices=("full", "exports_only"),
        default=None,
        help="full document or raw_outputs-only view",
    )
    parser.add_argument("--self-test", action="store_true", help="Run built-in parser checks")
    args = parser.parse_args(argv)

    if args.self_test:
        return run_self_test()

    if not args.input:
        parser.error("input file required (unless --self-test)")

    ips = resolve_target_ips(args.ip if args.ip is not None else None)
    cmds = resolve_target_commands(args.command if args.command is not None else None)
    doc = load_document(Path(args.input))
    if not isinstance(doc, dict):
        print("Input must be a JSON object.", file=sys.stderr)
        return 2
    result = process(
        doc,
        target_ips=ips,
        target_commands=cmds,
        slice_outputs=not args.no_slice,
        include_query=True,
        output_mode=args.mode,
    )
    text = json.dumps(result, indent=2, ensure_ascii=False) + "\n"
    if args.output:
        Path(args.output).write_text(text, encoding="utf-8")
    else:
        sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
