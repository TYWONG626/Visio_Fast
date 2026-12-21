# AP catalog vs Visio

Last updated: 2026-12-18

This service compares Cisco DNAC, Huawei NCE, and LLDP with Visio drawings on one server PC, then writes the text you select. Phase 1 runs steps 01–03 and returns review files. Phase 2 runs steps 04–05 and edits drawings.

| Item | Value |
|------|--------|
| Docs page | `http://<pc-name>:8000/route/docs` |
| `<pc-name>` | The name printed on the uvicorn `Other PCs` line |
| Also works on the server PC | `http://127.0.0.1:8000/route/docs` |
| API root | `http://<pc-name>:8000/route` |
| Auth | Header `X-API-Key`, except `GET /route` |
| Network | Client and server on the same network |

`GET /docs` and `GET /` redirect to `/route/docs`. The browser can use the server PC name. `call_api.py` requires that PC name plus the `/route` path. Drawing styles outside the current site set can mismatch. See [Limits](#limits).

Out of scope: general Visio editing, converting LLDP JSON on the server, editing drawings during phase 1, and a guaranteed read of a drawing style that is not already in the current set.

## Resources

| Method | Path | Success | Use |
|--------|------|---------|-----|
| GET | `/route` | 200 JSON | Health check. No API key. |
| POST | `/route/run-to-compare` | 202 | Start phase 1. Returns a compare `job_id`. |
| GET | `/route/jobs` | 200 JSON | List jobs held by this server process. |
| GET | `/route/jobs/{job_id}` | 200 JSON | One job: `queued`, `running`, `done`, or `failed`. |
| GET | `/route/jobs/{job_id}/progress` | 200 JSON | Latest `progress_event` and `status`. |
| GET | `/route/jobs/{job_id}/log` | 200 text | Log text. Query `tail` defaults to 80. |
| GET | `/route/jobs/{job_id}/download` | 200 zip | Result zip. Ready only when `status` is `done`. |
| POST | `/route/apply-edits` | 202 | Start phase 2 from a finished compare job. Returns a new `job_id`. |
| DELETE | `/route/jobs/{job_id}` | 200 JSON | Drop one job. See [Keep and delete](#keep-and-delete). |

![Phase 1 and phase 2 calls](logic_charts/02_api_calls.png)

Docs page sequence: **Authorize**, then open an operation, **Try it out**, **Execute**. Save `job_id` from the 202 body. Call the path in `poll` until `status` is `done`, then call the path in `download`. On a compare job, `next` names the apply call. Review `03_Catalog_vs_Visio_Compare.xlsx` before `POST /route/apply-edits`.

| Code | When the API returns it |
|------|-------------------------|
| 202 | Compare or apply job accepted. |
| 200 | Health, status, progress, log, list, download, or delete succeeded. |
| 400 | Unknown `categories` value, or `keep_for` / `keep_unit` do not match. |
| 401 | `X-API-Key` missing or different from the server `API_KEY`. |
| 404 | `job_id` is not held by this server process. |
| 409 | Download while the job is not `done`, or apply while the compare job is missing from the apply rules in that section. |
| 500 | A protected call arrived and the server has no `API_KEY`. |

### Auth

| Item | Value |
|------|--------|
| Header | `X-API-Key` |
| Value | The same string as the server `API_KEY` environment variable |
| Create | `python -c "import secrets; print(secrets.token_urlsafe(32))"` |
| Docs UI | **Authorize** sends the key on later Try it out calls |
| 401 body | `{"detail": "Invalid or missing API key"}` |
| 500 body | `{"detail": "Server has no API_KEY configured. Set the API_KEY env var."}` |

### GET /route

No header. **200**

```json
{
  "service": "ap-catalog-vs-visio-pipeline",
  "status": "ok",
  "docs": "/route/docs",
  "auth": "Send X-API-Key header on every call.",
  "workflow": "Phase 1 (run-to-compare) → review 03 Excel → Phase 2 (apply-edits with categories/sites)."
}
```

The live body also lists each path under `endpoints`. `GET /route` says every call needs the key. In the running server, `GET /route` itself is open and every other `/route` path checks `X-API-Key`.

## Inputs

| Source | File you start from | How `prepare_inputs.py` recognizes it | Upload field |
|--------|---------------------|----------------------------------------|--------------|
| DNAC | Device export, CSV or Excel | Name starts with `Devices`, or contains `dnac` | `dnac` |
| NCE | AP export, CSV or Excel | Name contains `deviceinfo` | `nce` |
| LLDP | Job JSON, or neighbors Excel | JSON name contains `lldp` or `job`. Excel name starts with `lldp_job` or `lldp-job`, or a sheet name contains `neighbor` | `lldp` after conversion to neighbors Excel |
| Visio | Site drawings | `call_api.py` requires the file name `visio.zip` | `visio` |

Place DNAC, NCE, LLDP, and the drawings in `server-run\client\inputs`, or in `inputs\inbox`. `prepare_inputs.py` converts LLDP JSON to Excel, attaches switch ports to the NCE export, and writes:

`inputs\by_date\YYYY-MM-DD\DNAC|NCE|LLDP\`

Upload those dated Excel files. The docs page does not convert LLDP JSON.

| Visio zip rule | Result |
|----------------|--------|
| Several folders named `Visio D-M-YYYY` | Only the newest date is read |
| One dated bundle, or a flat tree of site folders | That tree is read |
| Folder or file name contains `old`, `archive`, `backup`, `decom`, or `discom` | That path is skipped |

`call_api.py` picks `inputs\visio.zip` by that exact name. The docs page and curl upload whatever file you put in the `visio` field. After conversion, the drawings inside the zip should be `.vsdx`.

![From raw files to the two zips](logic_charts/00_inputs_outputs.png)

## Outputs

Phase 1 download is five files. Drawings are unchanged.

| File | Use |
|------|-----|
| `01_AP_Source_Catalog.xlsx` | One catalog row per AP from DNAC, NCE, and LLDP |
| `02a_Visio_Inventory.xlsx` | Name, port, and IP read from the uploaded drawings |
| `02b_Visio_AP_Vendor.xlsx` | Cisco or Huawei read from the drawing legend |
| `03_Catalog_vs_Visio_Compare.xlsx` | Catalog paired to Visio. Review this before phase 2 |
| `source_manifest.json` | Source file name and export day for DNAC, NCE, and LLDP |

Phase 2 download repeats the `Results` folder, adds the 04 and 05 workbooks, and adds only the `.vsdx` files that step 04 edited. An edited file is a `.vsdx` that has a sibling named `Name__OLD_<stamp>.vsdx`. Those backup files stay on the server. Unchanged drawings stay in the zip you uploaded. Step 05 also writes `02a_Visio_Inventory_from_Vn.xlsx` from the edited drawings. Step 03 still pairs against `02a_Visio_Inventory.xlsx`.

```text
Phase 1  pipeline_results_<compare_job_id>.zip
└── Results/
    ├── 01_AP_Source_Catalog.xlsx
    ├── 02a_Visio_Inventory.xlsx
    ├── 02b_Visio_AP_Vendor.xlsx
    ├── 03_Catalog_vs_Visio_Compare.xlsx
    └── source_manifest.json

Phase 2  pipeline_results_<apply_job_id>.zip
├── Results/
│   ├── (phase 1 files)
│   ├── 02a_Visio_Inventory_from_Vn.xlsx
│   ├── 04_Visio_Update_Actions.xlsx
│   └── 05_Visio_Followup_Report.xlsx
└── drawings/
    └── <site>/…/*.vsdx     edited files only
```

The download file name from the API is `pipeline_results_<job_id>.zip`. The file stored on the server is `pipeline_results.zip`.

### 03 review checklist

| Check on the 03 row | Continue when | Hold apply for that site when |
|---------------------|---------------|-------------------------------|
| Catalog AP name and Visio AP name | Same name, or only `_` versus `-` in the path | The two names are different devices |
| Visio IP | Same address as the label beside that AP | The IP belongs to a neighboring AP |
| Visio port | Same interface as the text under that AP | The port was taken from a far arrow or a neighboring stack |
| Story / bucket | Agrees with what the page shows | The row says aligned or finished while the page disagrees |
| Site folder | The campus you intend to edit | Another campus is mixed into the row |

When one campus fails this check, limit phase 2 with `site` or `exclude`, or redraw that campus and run phase 1 again.

## Server PC

Run these commands in `server-run\server` on the PC that hosts the API:

```powershell
pip install -r requirements.txt
python -c "import secrets; print(secrets.token_urlsafe(32))"
$env:API_KEY="paste-the-string-here"
python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

Keep that window open. The process stores jobs in memory. After uvicorn restarts, an earlier `job_id` returns 404.

| Who opens the page | URL |
|--------------------|-----|
| The server PC | `http://127.0.0.1:8000/route/docs` |
| Another PC | The `Other PCs` line printed when uvicorn starts, `http://<this-PC-name>:8000/route/docs` |

![Server, client, and the docs URL](logic_charts/01_setup.png)

## Client PC

1. Copy the DNAC export, the NCE export, the LLDP JSON, and the drawings into `server-run\client\inputs`.
2. Convert `.vsd` to `.vsdx` before you zip the drawings. From `server-run\server`, with `Aspose.License.txt` beside the script or with Visio installed:

```powershell
python convert_vsd_to_vsdx.py --folder "<folder-that-holds-the-drawings>" --overwrite
```

   Then zip the `.vsdx` tree. For `call_api.py`, name that zip `visio.zip`.

3. From `server-run\client`:

```powershell
python prepare_inputs.py
```

   A second run on the same day replaces that day's dated file. A run that drops only one source keeps the other two on their earlier days. Mixed days are accepted when `allow_mixed` is blank or `true`.

4. Open the docs URL, click **Authorize**, and paste the server key. Upload the zip and the three dated Excel files. Poll until `done`, download the phase 1 zip, review the 03 workbook, then submit phase 2.

Optional client script, after the server is running:

```powershell
pip install requests
python call_api.py --address http://<pc-name>:8000/route --key YOUR_KEY
```

`call_api.py` requires the path `/route` and a PC name. An address of `http://<pc-name>:8000` without `/route` is rejected by the script. Keep the key out of shared logs.

## POST /route/run-to-compare

Runs steps 01–03. Request type: `multipart/form-data`.

| Field | Required | Value |
|-------|----------|-------|
| `visio` | Yes | Zip of the drawings |
| `dnac` | Yes | DNAC CSV or Excel |
| `nce` | Yes | NCE CSV or Excel. Use the file `prepare_inputs.py` glued with LLDP when that file exists |
| `lldp` | Yes | LLDP neighbors Excel |
| `soft` | No | Blank or `true`: soft pairing on. `false`: soft pairing off |
| `allow_mixed` | No | Blank or `true`: mixed export days allowed. `false`: DNAC, NCE, and LLDP must share one day |
| `keep_for` | No | Whole number. Blank keeps server files until DELETE. `0` means the same as blank |
| `keep_unit` | When `keep_for` is set | `days` or `hours` |

**202**

```json
{
  "job_id": "abc123def456",
  "phase": "compare",
  "status": "queued",
  "poll": "/route/jobs/abc123def456",
  "download": "/route/jobs/abc123def456/download",
  "next": "POST /route/apply-edits  ({\"compare_job_id\": \"abc123def456\", ...})"
}
```

`status` in the 202 body is the value at accept time. The worker then sets `running`. Follow `poll` with this same `job_id`.

Replace `<pc-name>` with the server PC name, `YOUR_KEY` with the server key, and the file names with your files.

```powershell
curl.exe -X POST "http://<pc-name>:8000/route/run-to-compare" `
  -H "X-API-Key: YOUR_KEY" `
  -F "visio=@visio.zip" `
  -F "dnac=@<dnac-file>" `
  -F "nce=@<nce-file>" `
  -F "lldp=@<lldp-excel>"
```

| 400 detail | Cause |
|------------|--------|
| `keep_unit needs keep_for. Leave both blank to keep the files.` | `keep_unit` set and `keep_for` blank |
| `keep_unit must be "days" or "hours".` | Unit is missing or is not one of those two words |
| `keep_for must be a whole number, or blank to keep the files.` | `keep_for` is not an integer |
| `keep_for cannot be negative.` | `keep_for` is below 0 |

## Watch a job

### GET /route/jobs/{job_id}

**200** fields:

| Field | Meaning |
|-------|---------|
| `job_id` | Id of this job |
| `phase` | `compare` or `apply` |
| `parent_job_id` | Compare id on an apply job. `null` on a compare job |
| `status` | `queued`, `running`, `done`, or `failed` |
| `started_at` / `finished_at` | Unix time, or `null` before that moment |
| `error` | Empty, or the failure text. A pipeline failure uses `pipeline exit code <n>` |
| `result_zip` | `pipeline_results.zip` when the zip exists, otherwise `null` |
| `log_lines` | Number of log lines kept in memory |
| `progress` | Last log line |
| `progress_event` | Latest parsed `PROGRESS` object, or `null` |
| `keep_for` / `keep_unit` / `delete_after` | Retention set on the job |

```json
{
  "job_id": "abc123def456",
  "phase": "compare",
  "parent_job_id": null,
  "status": "done",
  "error": "",
  "result_zip": "pipeline_results.zip",
  "progress": "03 exclusive 1:1 assignment",
  "progress_event": {
    "step": "03",
    "message": "scoring",
    "done": 1800,
    "total": 1800,
    "ts": 1766030000.0
  }
}
```

**404:** `{"detail": "Unknown job_id"}`

### GET /route/jobs/{job_id}/progress

**200** while a drawing read is still running:

```json
{
  "job_id": "abc123def456",
  "phase": "compare",
  "status": "running",
  "progress_event": {
    "step": "02a",
    "message": "02a reading Visio drawings",
    "done": 40,
    "total": 120,
    "ts": 1766030000.0
  },
  "last_log": "02a reading 120 drawing(s) with 8 worker(s)",
  "started_at": 1766029900.0,
  "finished_at": null
}
```

`progress_event` is `null` until the pipeline prints its first `PROGRESS` line. `last_log` can stay on one AP while step 05 still builds sheets and saves Excel. `status` remains `running` until the process exits. Call download only when `status` is `done`.

### GET /route/jobs/{job_id}/log

| Query | Result |
|-------|--------|
| omitted, or `tail=80` | Last 80 lines |
| `tail=20` | Last 20 lines |
| `tail=0` | Full log |

Response type: `text/plain`.

```text
01 catalog built — 2100 rows
02a reading 120 drawing(s) with 8 worker(s)
03 matching catalog to Visio
03 exclusive 1:1 assignment
```

### GET /route/jobs/{job_id}/download

**200:** zip, file name `pipeline_results_<job_id>.zip`.

**409** while the job is not ready:

```json
{ "detail": "Job is running, not ready for download" }
```

### GET /route/jobs

**200:** a JSON array. Each item has the same fields as `GET /route/jobs/{job_id}`.

## POST /route/apply-edits

Runs steps 04–05 on the files kept by a finished compare job.

| Field | Required | Value |
|-------|----------|-------|
| `compare_job_id` | Yes | `job_id` from a compare job whose `status` is `done` |
| `categories` | No | Blank or `all`: name, IP, port, and path separators. Or a comma list of `ap_name`, `ap_ip`, `ap_port`, `path_separators` |
| `site` | No | Repeat the field to keep only those site folders. Empty means every site |
| `exclude` | No | Repeat the field to skip those site folders |
| `soft` | No | Same meaning as phase 1. Blank leaves soft apply on |
| `allow_mixed` | No | Same meaning as phase 1 |
| `keep_for`, `keep_unit` | No | Same rule as phase 1 |

**202**

```json
{
  "job_id": "fed987cba654",
  "phase": "apply",
  "parent_job_id": "abc123def456",
  "status": "queued",
  "poll": "/route/jobs/fed987cba654",
  "download": "/route/jobs/fed987cba654/download"
}
```

Poll and download the new `job_id`. The compare `job_id` still downloads the phase 1 zip.

**400:** `{"detail": "Unknown category(ies): ['name']. Valid: ['all', 'ap_ip', 'ap_name', 'ap_port', 'path_separators']"}`

**409** examples:

```json
{ "detail": "Unknown compare job_id: abc123def456" }
{ "detail": "compare job abc123def456 is running, not done" }
{ "detail": "job abc123def456 is phase 'apply', not 'compare'" }
```

```powershell
curl.exe -X POST "http://<pc-name>:8000/route/apply-edits" `
  -H "X-API-Key: YOUR_KEY" `
  -F "compare_job_id=abc123def456" `
  -F "categories=ap_ip,ap_port" `
  -F "site=<site-folder>"
```

| Choice | Use |
|--------|-----|
| `categories` omitted | Writes name, IP, port, and path separators for the sites that pass the filters |
| `categories=ap_ip,ap_port` | Writes only those fields |
| `site=<site-folder>` | Edits only that site folder |
| `exclude=<site-folder>` | Edits every site except that folder |

## Steps

| Step | Input | Output | Your action |
|------|-------|--------|-------------|
| 01 | Dated DNAC, NCE, and LLDP | `01_AP_Source_Catalog.xlsx` and `source_manifest.json` | Check the source file and day when the three exports come from different days |
| 02a | Uploaded Visio drawings | `02a_Visio_Inventory.xlsx` | Spot-check name, IP, and port against the page |
| 02b | The same drawings | `02b_Visio_AP_Vendor.xlsx` | Used by step 03 for Cisco and Huawei stories |
| 03 | Catalog and 02a inventory | `03_Catalog_vs_Visio_Compare.xlsx` | Review before any drawing is edited |
| 04 | 03 results and the drawings | Edited `.vsdx` and `04_Visio_Update_Actions.xlsx` | Choose categories, and optionally `site` or `exclude` |
| 05 | Edited drawings and the compare results | `05_Visio_Followup_Report.xlsx` | A finished row describes the post-edit report |

![Steps 01 to 05](logic_charts/03_steps.png)

## Keep and delete

| Action | Result |
|--------|--------|
| `keep_for` blank | Files stay until you delete the compare job |
| `keep_for` with `days` or `hours` | After the job finishes, the clock starts. A running job is not removed by that clock |
| `DELETE /route/jobs/{compare_job_id}` | Forgets the compare job and removes its temp folder |
| `DELETE /route/jobs/{apply_job_id}` | Forgets the apply job. The compare job still owns the folder, so the files remain |

**200:** `{"deleted": "abc123def456"}`

**404:** `{"detail": "Unknown job_id"}`

## Common failures

| Symptom | Cause | Fix |
|---------|--------|-----|
| Browser cannot open the docs page | Wrong host, or the client is on another network | Open the `Other PCs` URL on the same network as the server |
| `call_api.py` prints `Call the server through /route.` | `--address` is missing `/route` | Use `http://<pc-name>:8000/route` |
| 401 on a protected call | Header missing, or the key differs from the server | Set `API_KEY` on the server and send the same value |
| 500 on the first protected call | uvicorn started with an empty `API_KEY` | Set the key and start uvicorn again |
| 409 on download | `status` is still `running` or `failed` | Poll until `done`. If `failed`, read `/log` |
| 409 on apply-edits | Compare id is unknown, not `done`, or not a compare job | Finish phase 1 and send that id as `compare_job_id` |
| LLDP ports empty | Raw JSON was uploaded to the docs page | Run `prepare_inputs.py` and upload the neighbors Excel |
| Missing-icon notes on pages that show an icon | Drawings are still `.vsd` | Convert to `.vsdx`, zip again, and run phase 1 again |
| IP or port belongs to a neighbor on a new campus | Drawing layout is outside the current set | Hold that site in phase 2 and review the 03 rows |
| 404 for a `job_id` that worked earlier | uvicorn was restarted | Start a new compare. Jobs live only in the running process |
| Log sits on one AP line | Step 05 is still writing sheets or saving Excel | Wait until `status` is `done` |

## Limits

A wrong Visio read can attach the wrong IP or port. Phase 2 writes the selected fields from that compare result.

### Network and files

| Limit | Result |
|-------|--------|
| Client on another network | `/route/docs` does not open |
| Page address | Use the `Other PCs` PC name and `/route/docs` |
| `call_api.py` address | PC name plus `/route`. The script rejects a missing `/route` path and rejects a Wi-Fi IP |
| Raw LLDP JSON in the `lldp` field | The neighbors workbook is not created by the server |
| Several `Visio D-M-YYYY` folders in one zip | Only the newest date is read |
| Path name contains old, archive, backup, decom, or discom | That drawing is skipped |
| uvicorn restart | Earlier jobs return 404 |

### File format

| Limit | Result |
|-------|--------|
| Drawing left as `.vsd` | Text can still be read. The blank-icon check is unreliable, so a missing-icon note can be false |
| Aspose convert without a license | Evaluation mode reads only part of the first page, so the converted file can look empty |
| Converted `.vsdx` | Expected input for the icon check and the text read |

### Drawing style

The reader joins an AP name, an IP, and a switch port when those texts sit in one vertical stack, in one box, or in one column under the AP. A short connector beside that group matches the current set.

| Situation | Result the compare can produce |
|-----------|--------------------------------|
| A new site whose layout is unlike the campuses already in the set | The AP stays unpaired, or the IP or port is taken from another AP |
| AP name on the left of the page, IP and port on the right, joined only by a long arrow | The port or IP is attached to a different name |
| Labels in a table, a legend, or a callout far from the icon | The text is ignored, or it is attached to the nearest wrong shape |
| Several APs in one box, and leftover ports ordered only by position | The order can differ from a manual read |
| The words decom or old drawn as free text on the page | The AP is still read. Skip rules use the folder name, the file name, and the page-tab name |

![Layouts that pair, and layouts that need a manual check](logic_charts/04_drawing_limits.png)

On a new or messy site, download phase 1 and check that site in `03_Catalog_vs_Visio_Compare.xlsx` before apply. A finished line in the step 05 report does not confirm that a new layout was read correctly.

### Pairing and apply

| Limit | Result |
|-------|--------|
| Catalog and Visio disagree | Step 03 reports the difference. Phase 2 writes only the fields you select |
| `soft` blank or `true` | Soft pairing stays on. Read the story column for extra candidates |
| `soft=false` | Fewer pairs. A true match can drop |
| `categories` blank | Name, IP, port, and path separators are written for the sites allowed by `site` and `exclude` |
| Names that differ only by `_` or `-` | Treated as the same AP name |
| Site alias | ST1 and SWS only, score 0.99 |
