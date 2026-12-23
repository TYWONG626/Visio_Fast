# -*- coding: utf-8 -*-
"""Refuse a DNAC, NCE, or LLDP file that is in the wrong field."""
from __future__ import annotations

import csv
import hashlib
from pathlib import Path

from openpyxl import load_workbook


def _text(value) -> str:
    return str(value or "").strip()


def _fold(value) -> str:
    return _text(value).casefold()


def _file_digest(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def _csv_headers(path: Path) -> list[str]:
    with path.open(encoding="utf-8-sig", newline="") as fh:
        return [_text(cell) for cell in next(csv.reader(fh), [])]


def _xlsx_sheets(path: Path) -> list[str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _xlsx_headers(path: Path, sheet_name: str | None = None) -> list[str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name and sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
        else:
            sheet = wb[wb.sheetnames[0]]
        row = next(sheet.iter_rows(values_only=True), [])
        return [_text(cell) for cell in row]
    finally:
        wb.close()


def _headers(path: Path) -> list[str]:
    suffix = path.suffix.casefold()
    if suffix in {".xlsx", ".xlsm"}:
        return _xlsx_headers(path)
    if suffix == ".csv":
        return _csv_headers(path)
    return []


def _header_set(headers: list[str]) -> set[str]:
    return {_fold(name) for name in headers if _fold(name)}


def _looks_like_dnac(headers: set[str]) -> bool:
    if "device name" not in headers:
        return False
    return bool(headers & {"device family", "reachability", "ap ethernet mac address", "mac address"})


def _looks_like_nce(path: Path, headers: set[str]) -> bool:
    if path.suffix.casefold() in {".xlsx", ".xlsm"}:
        sheets = {_fold(name) for name in _xlsx_sheets(path)}
        if "nce ap with lldp" in sheets:
            return True
        if "neighbors" in sheets:
            return False
    if "device name" in headers:
        return False
    has_name = bool(headers & {"name", "hostname", "ap_name", "ap name"})
    has_nce = bool(headers & {"manage ip address", "device type", "role", "esn", "mac address"})
    return has_name and has_nce


def _looks_like_lldp(path: Path) -> bool:
    if path.suffix.casefold() not in {".xlsx", ".xlsm"}:
        return False
    sheets = _xlsx_sheets(path)
    if "Neighbors" not in sheets:
        return False
    headers = _header_set(_xlsx_headers(path, "Neighbors"))
    return {"switch_name", "local_interface", "system_name"} <= headers


def source_upload_error(dnac: Path, nce: Path, lldp: Path) -> str:
    """Return a clear refusal, or an empty string when the three files match their fields."""
    for label, path, allowed in (
        ("DNAC", dnac, {".csv", ".xlsx", ".xlsm"}),
        ("NCE", nce, {".csv", ".xlsx", ".xlsm"}),
        ("LLDP", lldp, {".xlsx", ".xlsm"}),
    ):
        if not path.is_file():
            return f"{label} file is missing."
        if path.suffix.casefold() not in allowed:
            return f"{label} file type is not accepted: {path.name}"

    try:
        dnac_headers = _header_set(_headers(dnac))
        nce_headers = _header_set(_headers(nce))
    except Exception as exc:
        return f"Cannot read the DNAC or NCE file: {exc}"

    if not _looks_like_dnac(dnac_headers):
        if _looks_like_nce(dnac, dnac_headers):
            return "The DNAC field has an NCE file. Upload the DNAC Devices export in the DNAC field."
        try:
            dnac_is_lldp = _looks_like_lldp(dnac)
        except Exception:
            dnac_is_lldp = False
        if dnac_is_lldp:
            return "The DNAC field has an LLDP file. Upload the DNAC Devices export in the DNAC field."
        return "The DNAC field is not a DNAC Devices export. The file needs a Device Name column."

    if _looks_like_dnac(nce_headers):
        return "The NCE field has a DNAC file. Upload the NCE export in the NCE field."
    try:
        nce_is_lldp = _looks_like_lldp(nce)
    except Exception:
        nce_is_lldp = False
    if nce_is_lldp:
        return "The NCE field has an LLDP file. Upload the NCE export in the NCE field."
    if not _looks_like_nce(nce, nce_headers):
        return "The NCE field is not an NCE export. The file needs a Name column and an NCE column such as Manage IP Address."

    try:
        if not _looks_like_lldp(lldp):
            if _looks_like_dnac(_header_set(_headers(lldp))):
                return "The LLDP field has a DNAC file. Upload the LLDP neighbors Excel in the LLDP field."
            if _looks_like_nce(lldp, _header_set(_headers(lldp))):
                return "The LLDP field has an NCE file. Upload the LLDP neighbors Excel in the LLDP field."
            return "The LLDP field is not the neighbors Excel. The workbook needs a Neighbors sheet."
    except Exception as exc:
        return f"Cannot read the LLDP file: {exc}"

    digests = {
        "DNAC": _file_digest(dnac),
        "NCE": _file_digest(nce),
        "LLDP": _file_digest(lldp),
    }
    if len(set(digests.values())) < 3:
        same = [name for name, digest in digests.items() if list(digests.values()).count(digest) > 1]
        return "The same file was uploaded in more than one field: " + ", ".join(same) + "."
    return ""
