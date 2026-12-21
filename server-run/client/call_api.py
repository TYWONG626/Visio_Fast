"""API Test client — call the AP Catalog vs Visio pipeline API (two-phase).

Before phase 1, raw files in inputs/ are dated and archived (see prepare_inputs.py).
DNAC is stored as-is. LLDP JSON is converted to Excel. NCE is glued to that LLDP Excel.
Mixed collection days are allowed. The newest file of each source is uploaded.

Phase 1 (compare):  upload visio.zip + the three dated files → 01→03 → download Excel.
Phase 2 (apply):    send the compare job_id + your choices → 04→05 → download edited Visio.

Usage
-----
    # Full two-phase flow (default): runs phase 1, pauses for review, then phase 2 with --all
    python call_api.py

    # Phase 1 only (just get the Excel to review)
    python call_api.py --phase compare

    # Phase 2 only (reuse a finished compare job_id), choose what to fix
    python call_api.py --phase apply --compare-job c9e2994ae2e3 --categories ap_name,ap_port --site SSP

    # Phase 2 with the default (modify everything, all sites)
    python call_api.py --phase apply --compare-job c9e2994ae2e3

Requires the ``requests`` package:
    pip install requests
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

try:
    import requests
except ImportError:
    print("This script needs the 'requests' package. Install it with:")
    print("    pip install requests")
    sys.exit(1)


# PC name + /route. The Wi-Fi address is not stored here.
DEFAULT_ADDRESS = "http://WORKING:8000/route"
DEFAULT_INPUTS = Path(__file__).resolve().parent / "inputs"


def _address_ok(address: str) -> str:
    """Accept the PC name (or localhost) and require the /route path."""
    base = address.rstrip("/")
    parsed = urlparse(base)
    host = (parsed.hostname or "").strip()
    path = (parsed.path or "").rstrip("/")
    if path != "/route":
        print("Call the server through /route.")
        print("Example: http://WORKING:8000/route")
        sys.exit(1)
    if host not in {"localhost", "127.0.0.1", "::1"} and (
        re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", host) or ":" in host
    ):
        print("Use the server PC name, not its Wi-Fi address.")
        print("Example: http://WORKING:8000/route")
        sys.exit(1)
    return base


def _inputs_ok(inputs: Path) -> tuple[Path, Path, Path, Path]:
    """Convert raw drops into dated files, then return visio + the newest of each source."""
    from prepare_inputs import prepare

    visio = inputs / "visio.zip"
    if not visio.is_file():
        print(f"Missing {visio}")
        sys.exit(1)
    print("Preparing DNAC / NCE / LLDP (date archive, newest file per source) ...")
    prepared = prepare(inputs)
    return visio, prepared.dnac, prepared.nce, prepared.lldp


def _keep_form(keep_for: str, keep_unit: str) -> dict:
    """One number and one unit. Blank means the server keeps the files."""
    if not keep_for:
        return {}
    return {"keep_for": keep_for, "keep_unit": keep_unit}


def start_compare(
    base: str, headers: dict, inputs: Path, soft: bool, allow_mixed: bool,
    keep_for: str, keep_unit: str,
) -> str:
    visio, dnac, nce, lldp = _inputs_ok(inputs)
    print(f"Phase 1 — uploading from {inputs} ...")
    data = {"soft": str(soft).lower(), "allow_mixed": str(allow_mixed).lower()}
    data.update(_keep_form(keep_for, keep_unit))
    with visio.open("rb") as v, dnac.open("rb") as d, nce.open("rb") as n, lldp.open("rb") as l:
        r = requests.post(
            f"{base}/run-to-compare",
            headers=headers,
            files={"visio": (visio.name, v), "dnac": (dnac.name, d),
                    "nce": (nce.name, n), "lldp": (lldp.name, l)},
            data=data,
            timeout=120,
        )
    if r.status_code != 202:
        print(f"Start failed: HTTP {r.status_code}\n{r.text}")
        sys.exit(1)
    body = r.json()
    print(f"  job_id: {body['job_id']}  (phase: compare)")
    return body["job_id"]


def start_apply(
    base: str, headers: dict, compare_job_id: str,
    categories: str, sites: list[str], excludes: list[str],
    soft: bool, allow_mixed: bool, keep_for: str, keep_unit: str,
) -> str:
    print(f"Phase 2 — applying edits on compare job {compare_job_id} ...")
    data = {
        "compare_job_id": compare_job_id,
        "soft": str(soft).lower(),
        "allow_mixed": str(allow_mixed).lower(),
    }
    if categories:
        data["categories"] = categories
    data.update(_keep_form(keep_for, keep_unit))
    # sites/excludes are repeated form fields
    files = []
    for s in sites:
        files.append(("site", (None, s)))
    for s in excludes:
        files.append(("exclude", (None, s)))
    r = requests.post(
        f"{base}/apply-edits",
        headers=headers,
        data=data,
        files=files or None,
        timeout=60,
    )
    if r.status_code != 202:
        print(f"Apply failed: HTTP {r.status_code}\n{r.text}")
        sys.exit(1)
    body = r.json()
    print(f"  job_id: {body['job_id']}  (phase: apply, parent: {compare_job_id})")
    return body["job_id"]


def poll_until_done(base: str, headers: dict, job_id: str, interval: int = 30) -> dict:
    print(f"Polling every {interval}s ...")
    while True:
        try:
            r = requests.get(f"{base}/jobs/{job_id}", headers=headers, timeout=120)
        except requests.RequestException as exc:
            print(f"  status check failed ({type(exc).__name__}); the job is still running. Retrying in {interval}s")
            time.sleep(interval)
            continue
        if r.status_code != 200:
            print(f"Status request failed: HTTP {r.status_code} {r.text}")
            time.sleep(interval)
            continue
        info = r.json()
        status = info["status"]
        elapsed = ""
        if info.get("started_at") and info.get("finished_at"):
            elapsed = f" ({info['finished_at'] - info['started_at']:.0f}s)"
        print(f"  {status}{elapsed}")
        if status in ("done", "failed"):
            return info
        time.sleep(interval)


def show_log_tail(base: str, headers: dict, job_id: str, tail: int = 25) -> None:
    try:
        r = requests.get(
            f"{base}/jobs/{job_id}/log",
            headers=headers,
            params={"tail": 80},
            timeout=120,
        )
    except requests.RequestException as exc:
        print(f"Log request failed ({type(exc).__name__})")
        return
    if r.status_code != 200:
        return
    lines = r.text.splitlines()
    print(f"\n--- log tail ({len(lines)} lines) ---")
    for line in lines[-tail:]:
        print(line)


def download_results(base: str, headers: dict, job_id: str, out: Path) -> None:
    try:
        r = requests.get(f"{base}/jobs/{job_id}/download", headers=headers, timeout=600, stream=True)
    except requests.RequestException as exc:
        print(f"Download failed ({type(exc).__name__}: {exc})")
        return
    if r.status_code != 200:
        print(f"Download failed: HTTP {r.status_code} {r.text}")
        return
    with out.open("wb") as fh:
        for chunk in r.iter_content(1024 * 1024):
            if chunk:
                fh.write(chunk)
    print(f"Saved {out} ({out.stat().st_size:,} bytes)")


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument(
        "--address",
        default=os.environ.get("VISIO_API", DEFAULT_ADDRESS),
        help=f"API base URL. PC name plus /route (default: {DEFAULT_ADDRESS})",
    )
    p.add_argument(
        "--key",
        default=os.environ.get("API_KEY", ""),
        help="API key (X-API-Key header). Or set the API_KEY environment variable.",
    )
    p.add_argument("--inputs", default=str(DEFAULT_INPUTS), help=f"Inputs folder (default: {DEFAULT_INPUTS})")
    p.add_argument("--out", default="", help="Output zip (default: compare.zip / apply.zip)")
    p.add_argument("--interval", type=int, default=30, help="Poll interval seconds (default: 30)")
    p.add_argument("--no-cleanup", action="store_true", help="Do not delete the job on the server after download")

    # Phase control
    p.add_argument("--phase", choices=["both", "compare", "apply"], default="both",
                   help="both = phase 1 then phase 2 (default); compare = phase 1 only; apply = phase 2 only")
    p.add_argument("--compare-job", default="", help="compare job_id (required for --phase apply)")
    # Phase 2 choices
    p.add_argument("--categories", default="",
                   help='Comma-separated fix types: "all" (default), or "ap_name,ap_ip,ap_port,path_separators"')
    p.add_argument("--site", action="append", default=[], help="Limit edits to this site (repeatable)")
    p.add_argument("--exclude", action="append", default=[], help="Skip this site (repeatable)")
    p.add_argument("--no-soft", action="store_true", help="Disable soft pairing/apply")
    p.add_argument("--no-mixed", action="store_true", help="Require DNAC, NCE, and LLDP to be from the same day")
    p.add_argument(
        "--keep-days",
        default="",
        help="Delete server files this many days after the job finishes. Blank = keep. Do not combine with --keep-hours.",
    )
    p.add_argument(
        "--keep-hours",
        default="",
        help="Delete server files this many hours after the job finishes. Blank = keep. Do not combine with --keep-days.",
    )
    p.add_argument(
        "--prepare-only",
        action="store_true",
        help="Convert and archive inputs/by_date, then stop (no server call)",
    )
    args = p.parse_args()

    if args.keep_days and args.keep_hours:
        print("Use --keep-days or --keep-hours, not both.")
        return 1
    if args.keep_hours:
        keep_for, keep_unit = args.keep_hours, "hours"
    elif args.keep_days:
        keep_for, keep_unit = args.keep_days, "days"
    else:
        keep_for, keep_unit = "", ""

    if args.prepare_only:
        from prepare_inputs import prepare

        prepare(Path(args.inputs))
        return 0

    base = _address_ok(args.address)
    key = (args.key or "").strip()
    if not key:
        print("Pass --key, or set the API_KEY environment variable.")
        print("Use the key from the window that started the server.")
        return 1
    headers = {"X-API-Key": key}
    soft = not args.no_soft
    allow_mixed = not args.no_mixed

    # health check
    try:
        h = requests.get(f"{base}/", timeout=10)
        print(f"Server: {h.json().get('service', '?')} — {h.status_code}")
    except Exception as exc:
        print(f"Cannot reach {base}: {exc}")
        return 1

    if args.phase in ("both", "compare"):
        compare_id = start_compare(
            base, headers, Path(args.inputs), soft, allow_mixed, keep_for, keep_unit,
        )
        info = poll_until_done(base, headers, compare_id, interval=args.interval)
        show_log_tail(base, headers, compare_id)
        if info["status"] == "failed":
            print(f"\nPhase 1 failed: {info.get('error', '?')}")
            return 1
        out1 = Path(args.out) if args.out else Path(__file__).resolve().parent / "compare.zip"
        download_results(base, headers, compare_id, out1)
        if not args.no_cleanup:
            # Keep the compare job alive so phase 2 can reuse it.
            print(f"(Keeping compare job {compare_id} on server for phase 2.)")
        if args.phase == "compare":
            print("\nPhase 1 only — done. Review the Excel in compare.zip, then run:")
            print(f'  python call_api.py --phase apply --compare-job {compare_id} --categories ap_name,ap_port')
            return 0

    if args.phase == "apply":
        if not args.compare_job:
            print("--phase apply requires --compare-job <id> from a finished phase 1 run.")
            return 1
        compare_id = args.compare_job

    # Phase 2
    if args.phase in ("both", "apply"):
        apply_id = start_apply(
            base, headers, compare_id,
            categories=args.categories, sites=args.site, excludes=args.exclude,
            soft=soft, allow_mixed=allow_mixed, keep_for=keep_for, keep_unit=keep_unit,
        )
        info = poll_until_done(base, headers, apply_id, interval=args.interval)
        show_log_tail(base, headers, apply_id)
        if info["status"] == "failed":
            print(f"\nPhase 2 failed: {info.get('error', '?')}")
            return 1
        out2 = Path(args.out) if args.out else Path(__file__).resolve().parent / "apply.zip"
        download_results(base, headers, apply_id, out2)
        if not args.no_cleanup:
            requests.delete(f"{base}/jobs/{apply_id}", headers=headers, timeout=30)
            print(f"Deleted apply job {apply_id} on server.")
            requests.delete(f"{base}/jobs/{compare_id}", headers=headers, timeout=30)
            print(f"Deleted compare job {compare_id} on server (temp dir removed).")

    print("Done.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
