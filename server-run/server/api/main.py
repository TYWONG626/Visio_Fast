"""FastAPI service: run the AP catalog vs Visio pipeline from an HTTP call.

Clients use this PC's name and the ``/route`` path, for example
``http://WORKING:8000/route``. The Wi-Fi address is not part of that URL.

Endpoints
---------
- ``GET  /route``                      health + usage
- ``GET  /route/jobs``                  list jobs
- ``GET  /route/jobs/{job_id}``         job status
- ``GET  /route/jobs/{job_id}/log``     job stdout/stderr (plain text)
- ``GET  /route/jobs/{job_id}/download`` result zip (when done)
- ``DELETE /route/jobs/{job_id}``       forget a job and delete its temp files

All endpoints except ``GET /route`` require the ``X-API-Key`` header.

Inputs (multipart form on POST /route/run-to-compare)
---------------------------------------------
- ``visio``   a .zip of the Visio bundle (the ``Visio D-M-YYYY`` folder, or a
              flat tree of site folders with .vsdx files)
- ``dnac``    the DNAC export (CSV or XLSX)
- ``nce``     the NCE export already glued with LLDP interface port (XLSX/CSV)
- ``lldp``    the LLDP neighbors Excel (``LLDP_job_*.xlsx``)

Optional query flags (mirror the CLI)
-------------------------------------
- ``soft``            enable soft pairing + soft apply (default true)
- ``all``             apply every ready name/IP/port/path-separator fix (default true)
- ``allow_mixed``     allow DNAC/NCE/LLDP from different export days (default true)
- ``skip_spacing``    skip legacy 05_spacing, still run 05 report (default true)
- ``site``            limit edits to a site folder (repeatable)
- ``exclude``         skip a site folder (repeatable)
"""
from __future__ import annotations

import os
import socket
import sys
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Optional

from fastapi import APIRouter, Depends, FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, JSONResponse, PlainTextResponse, RedirectResponse

from .auth import require_key
from .runner import (
    Job, cleanup_job, get_job, list_jobs,
    start_apply_job, start_compare_job,
)

_LIB = Path(__file__).resolve().parent.parent / "lib"
if str(_LIB) not in sys.path:
    sys.path.insert(0, str(_LIB))
from source_files import source_upload_error


@asynccontextmanager
async def _lifespan(_app: FastAPI):
    name = socket.gethostname()
    print(f"This PC:  http://127.0.0.1:8000/route/docs")
    print(f"Other PCs: http://{name}:8000/route/docs")
    print("Other PCs must be on the same network as this server.")
    print("If another PC cannot open the docs page, allow port 8000 in Windows Firewall.")
    print("Download a finished zip before you restart. A restart clears every job_id.")
    print("Start only one Apply for the same compare job.")
    yield


app = FastAPI(
    title="AP Catalog vs Visio Pipeline API",
    description="Run the Cisco↔Huawei AP catalog vs Visio alignment pipeline from an HTTP call.",
    version="0.1.0",
    docs_url="/route/docs",
    redoc_url=None,
    openapi_url="/route/openapi.json",
    lifespan=_lifespan,
)

router = APIRouter(prefix="/route")


@app.get("/", include_in_schema=False)
@app.get("/docs", include_in_schema=False)
def _open_route():
    """Old bookmarks land on the route. The Wi-Fi address is not a client URL."""
    return RedirectResponse(url="/route/docs")


@router.get("")
@router.get("/")
def root():
    return {
        "service": "ap-catalog-vs-visio-pipeline",
        "status": "ok",
        "docs": "/route/docs",
        "endpoints": {
            "run_compare": "POST /route/run-to-compare  (phase 1: 01→03 Excel for review)",
            "apply_edits": "POST /route/apply-edits     (phase 2: 04→05 with your choices)",
            "status": "GET /route/jobs/{job_id}",
            "progress": "GET /route/jobs/{job_id}/progress  (live step + done/total)",
            "log": "GET /route/jobs/{job_id}/log",
            "download": "GET /route/jobs/{job_id}/download",
            "list": "GET /route/jobs",
            "delete": "DELETE /route/jobs/{job_id}",
        },
        "auth": "Send X-API-Key header on every call.",
        "workflow": "Phase 1 (run-to-compare) → review 03 Excel → Phase 2 (apply-edits with categories/sites).",
    }


def _retention(
    keep_for: Optional[str],
    keep_unit: Optional[str],
) -> tuple[Optional[int], str]:
    """One number and one unit. Blank means keep the files until DELETE."""
    has_for = keep_for is not None and str(keep_for).strip() != ""
    has_unit = keep_unit is not None and str(keep_unit).strip() != ""
    if not has_for:
        if has_unit:
            raise HTTPException(
                status_code=400,
                detail="keep_unit needs keep_for. Leave both blank to keep the files.",
            )
        return None, ""
    amount_text = str(keep_for).strip()
    unit = str(keep_unit or "").strip().lower()
    if unit not in {"days", "hours"}:
        raise HTTPException(
            status_code=400,
            detail='keep_unit must be "days" or "hours".',
        )
    try:
        amount = int(amount_text)
    except ValueError:
        raise HTTPException(
            status_code=400,
            detail="keep_for must be a whole number, or blank to keep the files.",
        )
    if amount < 0:
        raise HTTPException(status_code=400, detail="keep_for cannot be negative.")
    if amount == 0:
        return None, ""
    return amount, unit


def _bool_form(value: Optional[str], default: bool) -> bool:
    if value is None or value == "":
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


async def _save_uploads(visio, dnac, nce, lldp):
    """Save four UploadFile objects to a temp dir and return the paths."""
    tmp_root = Path(os.environ.get("API_TMP", "")) or None
    import tempfile
    upload_dir = Path(tempfile.mkdtemp(prefix="uploads_", dir=tmp_root))
    visio_path = upload_dir / (visio.filename or "visio.zip")
    dnac_path = upload_dir / (dnac.filename or "dnac.csv")
    nce_path = upload_dir / (nce.filename or "nce.xlsx")
    lldp_path = upload_dir / (lldp.filename or "lldp.xlsx")
    for up, dest in (
        (visio, visio_path),
        (dnac, dnac_path),
        (nce, nce_path),
        (lldp, lldp_path),
    ):
        with dest.open("wb") as fh:
            while True:
                chunk = await up.read(1024 * 1024)
                if not chunk:
                    break
                fh.write(chunk)
    return upload_dir, visio_path, dnac_path, nce_path, lldp_path


# ---------------------------------------------------------------------------
# Phase 1: compare (01 → 02a → 02b → 03) — returns Excel for review
# ---------------------------------------------------------------------------

@router.post("/run-to-compare", dependencies=[Depends(require_key)])
async def run_to_compare(
    visio: UploadFile = File(..., description="Zip of the Visio drawings (.vsdx)."),
    dnac: UploadFile = File(..., description="DNAC export. CSV or Excel."),
    nce: UploadFile = File(
        ...,
        description="NCE export. CSV or Excel. A workbook already glued with LLDP supplies the switch port.",
    ),
    lldp: UploadFile = File(
        ...,
        description="LLDP neighbors Excel. This page cannot convert an LLDP JSON.",
    ),
    soft: Optional[str] = Form(
        None,
        description="Leave blank or type true. Soft port links stay trusted. Same-IP name near-misses still appear in 03 as Review [soft name pair]. Type false only when you do not want soft port links trusted.",
    ),
    allow_mixed: Optional[str] = Form(
        None,
        description="Leave blank or type true. DNAC, NCE, and LLDP may come from different days. Type false only when all three must be the same day.",
    ),
    keep_for: Optional[str] = Form(
        None,
        description="Whole number. Blank = keep server files until you delete the job.",
    ),
    keep_unit: Optional[str] = Form(
        None,
        description='Required with keep_for. "days" or "hours". Not both, and not minutes.',
    ),
):
    upload_dir, visio_path, dnac_path, nce_path, lldp_path = await _save_uploads(
        visio, dnac, nce, lldp
    )
    lldp_suffix = lldp_path.suffix.casefold()
    if lldp_suffix not in {".xlsx", ".xlsm"}:
        import shutil
        shutil.rmtree(upload_dir, ignore_errors=True)
        raise HTTPException(
            status_code=400,
            detail=(
                "LLDP must be the neighbors Excel. "
                "Run prepare_inputs.py first. This page cannot convert an LLDP JSON."
            ),
        )
    source_error = source_upload_error(dnac_path, nce_path, lldp_path)
    if source_error:
        import shutil
        shutil.rmtree(upload_dir, ignore_errors=True)
        raise HTTPException(status_code=400, detail=source_error)
    amount, unit = _retention(keep_for, keep_unit)
    try:
        try:
            job = start_compare_job(
                visio_path, dnac_path, nce_path, lldp_path,
                soft=_bool_form(soft, True),
                allow_mixed=_bool_form(allow_mixed, True),
                keep_for=amount,
                keep_unit=unit,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc))
        return JSONResponse(
            status_code=202,
            content={
                "job_id": job.job_id,
                "phase": "compare",
                "status": job.status,
                "message": (
                    "Phase 1 (01→03) started. Poll GET /route/jobs/{job_id}; when done, "
                    "download the Excel, review 03, then POST /route/apply-edits with "
                    "this job_id and your choices."
                ),
                "poll": f"/route/jobs/{job.job_id}",
                "download": f"/route/jobs/{job.job_id}/download",
                "next": f"POST /route/apply-edits  ({{\"compare_job_id\": \"{job.job_id}\", ...}})",
            },
        )
    finally:
        import shutil
        shutil.rmtree(upload_dir, ignore_errors=True)


# ---------------------------------------------------------------------------
# Phase 2: apply (04 → 05) with the caller's choices, reusing the compare dir
# ---------------------------------------------------------------------------

_VALID_CATEGORIES = {"all", "ap_name", "ap_ip", "ap_port", "path_separators"}


@router.post("/apply-edits", dependencies=[Depends(require_key)])
async def apply_edits(
    compare_job_id: str = Form(..., description="job_id from phase 1 (run-to-compare)"),
    categories: Optional[str] = Form(
        None,
        description="Leave blank for all (name, IP, port, and path separators). Or a comma-separated list: ap_name, ap_ip, ap_port, path_separators.",
    ),
    site: list[str] = Form(
        [],
        description="Limit edits to these site folders. Repeat this field for more than one site. Leave site and exclude empty to edit every site.",
    ),
    exclude: list[str] = Form(
        [],
        description="Skip these site folders. Repeat this field for more than one site. Leave site and exclude empty to edit every site.",
    ),
    soft: Optional[str] = Form(
        None,
        description="Leave blank or type true. Soft apply stays on and writes the 03 planned soft-name pairs as normal Visio updates. Type false to leave those rows for a person.",
    ),
    allow_mixed: Optional[str] = Form(
        None,
        description="Leave blank or type true. Mixed export days stay allowed. Type false only when all three sources must be the same day. Use the same choice as the compare job.",
    ),
    keep_for: Optional[str] = Form(
        None,
        description="Whole number. Blank = keep server files until you delete the job.",
    ),
    keep_unit: Optional[str] = Form(
        None,
        description='Required with keep_for. "days" or "hours". Not both, and not minutes.',
    ),
):
    cats: list[str] = []
    if categories:
        cats = [c.strip() for c in categories.split(",") if c.strip()]
    bad = [c for c in cats if c not in _VALID_CATEGORIES]
    if bad:
        raise HTTPException(
            status_code=400,
            detail=f"Unknown category(ies): {bad}. Valid: {sorted(_VALID_CATEGORIES)}",
        )
    amount, unit = _retention(keep_for, keep_unit)
    try:
        job = start_apply_job(
            compare_job_id,
            categories=cats or None,
            sites=site or None,
            excludes=exclude or None,
            soft=_bool_form(soft, True),
            allow_mixed=_bool_form(allow_mixed, True),
            keep_for=amount,
            keep_unit=unit,
        )
    except ValueError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    return JSONResponse(
        status_code=202,
        content={
            "job_id": job.job_id,
            "phase": "apply",
            "parent_job_id": compare_job_id,
            "status": job.status,
            "message": (
                "Phase 2 (04→05) started with your choices. "
                "Poll GET /route/jobs/{job_id}; when done, download the edited Visio + 05 report."
            ),
            "poll": f"/route/jobs/{job.job_id}",
            "download": f"/route/jobs/{job.job_id}/download",
        },
    )


@router.get("/jobs", dependencies=[Depends(require_key)])
def jobs_list():
    return [j.summary() for j in list_jobs()]


@router.get("/jobs/{job_id}", dependencies=[Depends(require_key)])
def job_status(job_id: str):
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Unknown job_id")
    return job.summary()


@router.get("/jobs/{job_id}/progress", dependencies=[Depends(require_key)])
def job_progress(job_id: str):
    """Latest structured pipeline event: step, message, done/total, timestamp.

    Poll this every few seconds while a job runs. `progress_event` is null
    until the pipeline prints its first PROGRESS line.
    """
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Unknown job_id")
    return {
        "job_id": job.job_id,
        "phase": job.phase,
        "status": job.status,
        "progress_event": job.progress_event,
        "last_log": job.log[-1] if job.log else "",
        "started_at": job.started_at,
        "finished_at": job.finished_at,
    }


@router.get("/jobs/{job_id}/log", dependencies=[Depends(require_key)])
def job_log(
    job_id: str,
    tail: int = Query(
        80,
        description="Last N lines. 80 is the usual page. 0 returns the full log.",
    ),
):
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Unknown job_id")
    lines = job.log if tail <= 0 else job.log[-tail:]
    return PlainTextResponse("\n".join(lines))


@router.get("/jobs/{job_id}/download", dependencies=[Depends(require_key)])
def job_download(job_id: str):
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Unknown job_id")
    if job.status != "done" or not job.result_zip or not job.result_zip.is_file():
        raise HTTPException(
            status_code=409,
            detail=f"Job is {job.status}, not ready for download",
        )
    return FileResponse(
        job.result_zip,
        media_type="application/zip",
        filename=f"pipeline_results_{job_id}.zip",
    )


@router.delete("/jobs/{job_id}", dependencies=[Depends(require_key)])
def job_delete(job_id: str):
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Unknown job_id")
    cleanup_job(job)
    return {"deleted": job_id}


app.include_router(router)
