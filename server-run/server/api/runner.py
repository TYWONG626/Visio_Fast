"""Run the pipeline against uploaded inputs in a temp working directory.

Two-phase workflow
-----------------
1. **Compare** (``POST /route/run-to-compare``): runs 01 → 02a → 02b → 03 and
   returns the Excel reports for human review. The temp dir is kept on the
   server so phase 2 can resume from 04 without re-running 01–03.
2. **Apply** (``POST /route/apply-edits``): reuses the compare job's temp dir and
   runs 04 → 05 with the caller's chosen fix categories and site filters.
   Returns the edited Visio drawings + the 05 report.

"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path
from typing import Optional

ROOT = Path(__file__).resolve().parent.parent

_LIB = ROOT / "lib"
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))
try:
    from progress import parse_line as _parse_progress_line
except Exception:  # progress is best-effort; never block a job
    def _parse_progress_line(text: str) -> Optional[dict]:
        return None


class Job:
    """In-memory record of one pipeline run."""

    def __init__(self, job_id: str, work_dir: Path, *, phase: str = "full") -> None:
        self.job_id = job_id
        self.work_dir = work_dir
        self.phase = phase              # "compare" | "apply" | "full"
        self.parent_job_id: str = ""     # set when an apply job reuses a compare dir
        # None amount = keep until DELETE. Unit is "days" or "hours", never both.
        self.retain_amount: Optional[int] = None
        self.retain_unit: str = ""
        self.delete_after: Optional[float] = None
        self.status = "queued"          # queued → running → done | failed
        self.started_at: Optional[float] = None
        self.finished_at: Optional[float] = None
        self.error: str = ""
        self.result_zip: Optional[Path] = None
        self.log: list[str] = []
        # Latest structured pipeline event (step / message / done / total).
        self.progress_event: Optional[dict] = None

    def summary(self) -> dict:
        return {
            "job_id": self.job_id,
            "phase": self.phase,
            "parent_job_id": self.parent_job_id or None,
            "status": self.status,
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "error": self.error,
            "result_zip": self.result_zip.name if self.result_zip else None,
            "log_lines": len(self.log),
            "progress": self.log[-1] if self.log else "",
            "progress_event": self.progress_event,
            "keep_for": self.retain_amount,
            "keep_unit": self.retain_unit or None,
            "delete_after": self.delete_after,
        }


# Single-server job store. Fine for one API instance; not safe for multi-process.
_JOBS: dict[str, Job] = {}
_JOBS_LOCK = threading.Lock()


def get_job(job_id: str) -> Optional[Job]:
    return _JOBS.get(job_id)


def list_jobs() -> list[Job]:
    return list(_JOBS.values())


def _next_cdn_version(work_dir: Path) -> Path:
    """Return the first free work/CDN/Vn folder inside the job's temp dir.

    Step 04's default ``--cdn auto`` writes to a hardcoded ``<API>/work/CDN/Vn``
    path that the download zipper never sees. We instead pass an explicit
    ``--cdn <temp>/work/CDN/Vn`` so the snapshot lands inside the job's temp
    dir and is cleaned up with the job.
    """
    root = work_dir / "work" / "CDN"
    root.mkdir(parents=True, exist_ok=True)
    n = 0
    while (root / f"V{n}").exists():
        n += 1
    return root / f"V{n}"


def _iter_edited_visio(cdn_root: Path):
    """Yield (vsdx_path, relative_path_within_its_version_folder) for each
    .vsdx that step 04 actually edited.

    Step 04 writes a ``Name__OLD_<stamp>.vsdx`` backup beside every file it
    edits. A .vsdx that has such an ``__OLD_`` sibling is treated as edited;
    the ``__OLD_`` backups themselves are skipped (audit-only on server).
    """
    if not cdn_root.is_dir():
        return
    versions = [
        version
        for version in cdn_root.iterdir()
        if version.is_dir()
        and version.name.startswith("V")
        and version.name[1:].isdigit()
    ]
    if not versions:
        return
    # One Apply writes one Vn folder. Zip only the newest version so a later
    # Apply does not pack the same edited drawing twice.
    latest = max(versions, key=lambda version: int(version.name[1:]))
    for version in (latest,):
        for path in version.rglob("*.vsdx"):
            name = path.name
            if "__OLD_" in name:
                continue  # pre-edit backup; server-side audit only
            # edited iff a sibling __OLD_ backup exists
            has_old = any(
                p.name.startswith(name[: -len(".vsdx")] + "__OLD_")
                and p.name.endswith(".vsdx")
                for p in path.parent.iterdir()
                if p.is_file()
            )
            if has_old:
                rel = path.relative_to(version)
                yield path, rel


def _zip_outputs(job: Job) -> Path:
    """Zip the relevant outputs from the job's temp dir.

    Compare jobs: only ``Results/`` (the Excel reports for review).
    Apply / full jobs: ``Results/`` + the edited ``.vsdx`` drawings only.

    The full Visio snapshot (5 GB) lives in ``work/CDN/Vn`` inside the temp
    dir, but we only zip the .vsdx files step 04 actually edited (those with a
    ``Name__OLD_<stamp>.vsdx`` sibling). The client already has the unchanged
    files in its original visio.zip, so it merges these few edited files into
    its local tree. ``__OLD_`` backups are kept on the server for audit and
    are NOT included in the download.
    """
    out_zip = job.work_dir / "pipeline_results.zip"
    results = job.work_dir / "Results"
    with zipfile.ZipFile(out_zip, "w") as zf:
        if results.is_dir():
            for path in results.rglob("*"):
                if path.is_file():
                    zf.write(
                        path,
                        path.relative_to(job.work_dir),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )
        if job.phase != "compare":
            cdn = job.work_dir / "work" / "CDN"
            for vsdx, rel in _iter_edited_visio(cdn):
                # A .vsdx is already a zip package. Store the same bytes.
                zf.write(
                    vsdx,
                    Path("drawings") / rel,
                    compress_type=zipfile.ZIP_STORED,
                )
    return out_zip


def _run_pipeline_thread(job: Job, argv: list[str]) -> None:
    job.status = "running"
    job.started_at = time.time()
    try:
        # Stream each printed line into the job log while the pipeline runs.
        # -u / PYTHONUNBUFFERED keeps those lines from sitting in a buffer
        # until the whole step finishes.
        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"
        proc = subprocess.Popen(
            [sys.executable, "-u", str(ROOT / "run_full_pipeline.py"), *argv],
            cwd=str(job.work_dir),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            env=env,
        )
        if proc.stdout is not None:
            for line in proc.stdout:
                text = line.rstrip("\r\n")
                if text:
                    job.log.append(text)
                    event = _parse_progress_line(text)
                    if event is not None:
                        job.progress_event = event
        code = proc.wait()
        if code != 0:
            job.status = "failed"
            job.error = f"pipeline exit code {code}"
        else:
            job.result_zip = _zip_outputs(job)
            job.status = "done"
    except Exception as exc:  # pragma: no cover - defensive
        job.status = "failed"
        job.error = f"{type(exc).__name__}: {exc}"
    finally:
        job.finished_at = time.time()
        _arm_retention(job)


def _arm_retention(job: Job) -> None:
    """Start the delete clock when the caller asked for days or hours."""
    if not job.retain_amount or job.retain_unit not in {"days", "hours"}:
        return
    seconds = job.retain_amount * (86400 if job.retain_unit == "days" else 3600)
    when = time.time() + seconds
    job.delete_after = when
    unit = "day(s)" if job.retain_unit == "days" else "hour(s)"
    job.log.append(
        f"Server files will be deleted {job.retain_amount} {unit} after this job finished."
    )
    if job.parent_job_id:
        parent = get_job(job.parent_job_id)
        if parent is not None:
            parent.retain_amount = job.retain_amount
            parent.retain_unit = job.retain_unit
            parent.delete_after = when


def _safe_extract_zip(visio_zip: Path, drawings_dir: Path) -> None:
    """Extract a Visio zip and refuse members that would land outside drawings/."""
    dest_root = drawings_dir.resolve()
    try:
        zf = zipfile.ZipFile(visio_zip)
    except zipfile.BadZipFile as exc:
        raise ValueError("Visio upload is not a valid zip.") from exc
    with zf:
        for info in zf.infolist():
            name = str(info.filename or "").replace("\\", "/")
            if not name or name.endswith("/"):
                continue
            if name.startswith("/") or name.startswith("../") or "/../" in f"/{name}":
                raise ValueError("Visio zip contains an unsafe path.")
            target = (dest_root / name).resolve()
            if dest_root != target and dest_root not in target.parents:
                raise ValueError("Visio zip contains an unsafe path.")
        zf.extractall(drawings_dir)


def _hold_site_folders(work_dir: Path) -> list[str]:
    from visio_site_scope import hold_site_folders_from_02a

    return hold_site_folders_from_02a(work_dir / "Results" / "02a_Visio_Inventory.xlsx")


def _layout_inputs(
    work_dir: Path,
    visio_zip: Path,
    dnac_file: Path,
    nce_file: Path,
    lldp_file: Path,
) -> tuple[Path, Path, Path, Path]:
    """Lay out drawings/ and data/ in the temp dir; return the four paths."""
    drawings_dir = work_dir / "drawings"
    drawings_dir.mkdir(parents=True, exist_ok=True)
    _safe_extract_zip(visio_zip, drawings_dir)

    data_dnac = work_dir / "data" / "DNAC"
    data_nce = work_dir / "data" / "NCE"
    data_lldp = work_dir / "data" / "LLDP"
    data_dnac.mkdir(parents=True, exist_ok=True)
    data_nce.mkdir(parents=True, exist_ok=True)
    data_lldp.mkdir(parents=True, exist_ok=True)
    dnac_dest = data_dnac / (dnac_file.name or "dnac_input.csv")
    nce_dest = data_nce / (nce_file.name or "nce_input.xlsx")
    lldp_dest = data_lldp / (lldp_file.name or "lldp_input.xlsx")
    shutil.copy(str(dnac_file), dnac_dest)
    shutil.copy(str(nce_file), nce_dest)
    shutil.copy(str(lldp_file), lldp_dest)
    return drawings_dir, dnac_dest, nce_dest, lldp_dest


def _register(job: Job) -> Job:
    with _JOBS_LOCK:
        _JOBS[job.job_id] = job
    return job


def _start(job: Job, argv: list[str]) -> Job:
    threading.Thread(
        target=_run_pipeline_thread, args=(job, argv), daemon=True
    ).start()
    return job


# ---------------------------------------------------------------------------
# Phase 1: compare (01 → 02a → 02b → 03)
# ---------------------------------------------------------------------------

def start_compare_job(
    visio_zip: Path,
    dnac_file: Path,
    nce_file: Path,
    lldp_file: Path,
    *,
    soft: bool = True,
    allow_mixed: bool = True,
    keep_for: Optional[int] = None,
    keep_unit: str = "",
) -> Job:
    """Phase 1: run 01 → 02a → 02b → 03 and keep the temp dir for phase 2."""
    import uuid

    job_id = uuid.uuid4().hex[:12]
    work_dir = Path(tempfile.mkdtemp(prefix=f"compare_{job_id}_"))
    job = Job(job_id, work_dir, phase="compare")
    job.retain_amount = keep_for
    job.retain_unit = keep_unit

    try:
        drawings_dir, dnac_dest, nce_dest, lldp_dest = _layout_inputs(
            work_dir, visio_zip, dnac_file, nce_file, lldp_file
        )
    except Exception:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise

    argv = [
        "--drawings", str(drawings_dir),
        "--results-dir", str(work_dir / "Results"),
        "--dnac", str(dnac_dest),
        "--nce", str(nce_dest),
        "--lldp", str(lldp_dest),
        "--no-by-date",
        "--skip-spacing",
        "--skip-04",
        "--skip-05-report",
    ]
    if soft:
        argv.append("--soft")
    if allow_mixed:
        argv.append("--allow-mixed-exports")

    _register(job)
    return _start(job, argv)


# ---------------------------------------------------------------------------
# Phase 2: apply (04 → 05) reusing a compare job's temp dir
# ---------------------------------------------------------------------------

def start_apply_job(
    compare_job_id: str,
    *,
    categories: Optional[list[str]] = None,
    sites: Optional[list[str]] = None,
    excludes: Optional[list[str]] = None,
    soft: bool = True,
    allow_mixed: bool = True,
    keep_for: Optional[int] = None,
    keep_unit: str = "",
) -> Job:
    """Phase 2: run 04 → 05 with the caller's choices on the compare temp dir."""
    import uuid

    parent = get_job(compare_job_id)
    if not parent:
        raise ValueError(f"Unknown compare job_id: {compare_job_id}")
    if parent.phase != "compare":
        raise ValueError(
            f"job {compare_job_id} is phase '{parent.phase}', not 'compare'"
        )
    if parent.status != "done":
        raise ValueError(
            f"compare job {compare_job_id} is {parent.status}, not done"
        )

    hold_folders = _hold_site_folders(parent.work_dir)
    hold_fold = {name.casefold() for name in hold_folders}
    requested = [str(item).strip() for item in (sites or []) if str(item).strip()]
    blocked = [name for name in requested if name.casefold() in hold_fold]
    if blocked:
        raise ValueError(
            "Hold phase 2 for "
            + ", ".join(blocked)
            + ". That site folder still has more than one unmarked drawing. "
            "Mark or remove the older drawing and run phase 1 again."
        )
    merged_excludes = list(excludes or [])
    seen_ex = {str(item).strip().casefold() for item in merged_excludes if str(item).strip()}
    for folder in hold_folders:
        if folder.casefold() not in seen_ex:
            merged_excludes.append(folder)
            seen_ex.add(folder.casefold())

    job_id = uuid.uuid4().hex[:12]
    job = Job(job_id, parent.work_dir, phase="apply")
    job.parent_job_id = compare_job_id
    job.retain_amount = keep_for
    job.retain_unit = keep_unit

    drawings_dir = parent.work_dir / "drawings"
    results_dir = parent.work_dir / "Results"
    cdn_dir = _next_cdn_version(parent.work_dir)

    argv = [
        "--from", "04",
        "--drawings", str(drawings_dir),
        "--results-dir", str(results_dir),
        "--cdn", str(cdn_dir),
        "--skip-spacing",
    ]
    if soft:
        argv.append("--soft")
    if allow_mixed:
        argv.append("--allow-mixed-exports")

    # Fix categories. Default (none specified) = all.
    cats = [c for c in (categories or []) if c]
    if not cats or "all" in cats:
        argv.append("--all")
    else:
        for c in cats:
            if c == "ap_name":
                argv.append("--ap-name")
            elif c == "ap_ip":
                argv.append("--ap-ip")
            elif c == "ap_port":
                argv.append("--ap-port")
            elif c == "path_separators":
                argv.append("--path-separators")

    # Site filters. Default (none) = all sites.
    for s in (sites or []):
        argv += ["--site", s]
    for s in merged_excludes:
        argv += ["--exclude", s]

    with _JOBS_LOCK:
        for existing in _JOBS.values():
            if (
                existing.phase == "apply"
                and existing.parent_job_id == compare_job_id
                and existing.status in ("queued", "running")
            ):
                raise ValueError(
                    "An apply job is already running for this compare job. "
                    "Wait until it finishes."
                )
        _JOBS[job.job_id] = job
    return _start(job, argv)


# ---------------------------------------------------------------------------
# Cleanup
# ---------------------------------------------------------------------------

def cleanup_job(job: Job) -> None:
    """Remove a finished job's temp dir and forget it.

    Apply jobs share the compare job's temp dir, so deleting an apply job does
    NOT delete the dir (the compare job still owns it). Deleting the compare
    job deletes the dir, which also removes any apply job's working files.
    """
    with _JOBS_LOCK:
        _JOBS.pop(job.job_id, None)
    if job.phase != "apply":
        shutil.rmtree(job.work_dir, ignore_errors=True)


def _purge_expired() -> None:
    """Delete working folders whose keep-for clock has run out."""
    now = time.time()
    with _JOBS_LOCK:
        snapshot = list(_JOBS.values())
    for owner in snapshot:
        if owner.phase == "apply" or not owner.delete_after or owner.delete_after > now:
            continue
        if owner.status not in ("done", "failed"):
            continue
        if any(
            other.work_dir == owner.work_dir and other.status in ("queued", "running")
            for other in list_jobs()
        ):
            continue
        with _JOBS_LOCK:
            related = [j.job_id for j in _JOBS.values() if j.work_dir == owner.work_dir]
            for job_id in related:
                _JOBS.pop(job_id, None)
        shutil.rmtree(owner.work_dir, ignore_errors=True)


def _sweeper() -> None:
    while True:
        time.sleep(60)
        try:
            _purge_expired()
        except Exception:
            pass


threading.Thread(target=_sweeper, daemon=True, name="job-retention").start()
