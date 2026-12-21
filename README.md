# AP catalog vs Visio

This program compares Cisco DNAC, Huawei NCE, and LLDP with the Visio LAN drawings. It writes an Excel file that shows the differences. You choose what to change. The program then updates the selected text and writes a follow-up report.

| Item | Value |
|------|--------|
| Server folder | `server-run\server` |
| Client folder | `server-run\client` |
| Docs page on the computer running the server | `http://127.0.0.1:8000/route/docs` |
| Docs page on another PC | `http://<server-pc-name>:8000/route/docs` |
| API key header | `X-API-Key` |

`<server-pc-name>` is the Windows name of the computer that started the server. Read it from the `Other PCs` line printed when uvicorn starts. Each server PC has its own name, so the link changes when a different computer hosts the server. Both PCs must be on the same network.

![From the input files to the two downloads](docs/logic_charts/00_run.png)

## 1. Start the server

Open PowerShell in `server-run\server`. Leave this window open.

```powershell
pip install -r requirements.txt
python -c "import secrets; print(secrets.token_urlsafe(32))"
$env:API_KEY="paste-the-string-here"
python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

The second command prints a key. Paste that key into the `API_KEY` line, then start uvicorn.

On the server PC, open [http://127.0.0.1:8000/route/docs](http://127.0.0.1:8000/route/docs). On another PC, open the `Other PCs` URL from the server window.

Click **Authorize** and paste the same key.

![Server and client on the same network](docs/logic_charts/01_setup.png)

## 2. Prepare the input files

Put these files in `server-run\client\inputs`.

| File | Name rule |
|------|-----------|
| Visio zip | `visio.zip` |
| DNAC export, CSV or Excel | Name contains `dnac` or `Devices` |
| NCE export, CSV or Excel | Name contains `nce` or `deviceinfo` |
| LLDP JSON, or neighbors Excel | Name contains `lldp` |

If the drawings are still `.vsd`, convert them first. Open PowerShell in this folder:

```powershell
python convert_vsd_to_vsdx.py --folder "<folder-that-holds-the-drawings>" --overwrite
```

Replace `<folder-that-holds-the-drawings>` with the folder on your PC. Then zip the `.vsdx` drawings as `visio.zip`.

From `server-run\client`:

```powershell
python prepare_inputs.py
```

This converts the LLDP JSON to Excel, attaches switch ports to the NCE export, and writes dated copies under `inputs\by_date`. Upload the dated Excel files. The docs page cannot convert an LLDP JSON.

Long switch command lines in a JSON file can be split first:

```powershell
python JSON_Filter.py <your-switch-json> -o <filtered-json>
```

Replace both file names with the files on your PC.

## 3. Run the two phases

![Phase 1, review, then phase 2](docs/logic_charts/02_calls.png)

On the docs page, open the call, click **Try it out**, fill the form, and click **Execute**. Copy `job_id`. Check `GET /route/jobs/{job_id}` until `status` is `done`, then download.

| Phase | Call | What you get |
|-------|------|----------------|
| 1 | `POST /route/run-to-compare` | Excel files for review. Drawings are not edited. |
| Review | Open `03_Catalog_vs_Visio_Compare.xlsx` | Differences between the catalog and Visio |
| 2 | `POST /route/apply-edits` | Reports, plus only the `.vsdx` files that were edited |

## What each step does

![Steps 01 to 05](docs/logic_charts/03_steps.png)

| Step | Result |
|------|--------|
| 01 | One catalog row per AP from DNAC, NCE, and LLDP |
| 02a | AP name, interface port, and IP read from Visio |
| 02b | Cisco or Huawei read from the drawing legend |
| 03 | Catalog AP paired to a Visio AP, with the differences in Excel |
| 04 | Selected text written on a copy of the drawings |
| 05 | Follow-up report: finished, or still needs a person |

## Resources

| Method | Path | Use |
|--------|------|-----|
| GET | `/route` | Health check. No API key. |
| POST | `/route/run-to-compare` | Start phase 1. Returns `job_id`. |
| GET | `/route/jobs/{job_id}` | Job status: `queued`, `running`, `done`, or `failed`. |
| GET | `/route/jobs/{job_id}/progress` | Latest step and `done` / `total`. |
| GET | `/route/jobs/{job_id}/log` | Log text. Default last 80 lines. `tail=0` returns the full log. |
| GET | `/route/jobs/{job_id}/download` | Result zip, only when `status` is `done`. |
| POST | `/route/apply-edits` | Start phase 2. Returns a new `job_id`. |
| DELETE | `/route/jobs/{job_id}` | Delete the job. |

Every path except `GET /route` needs header `X-API-Key`.

| Code | Meaning |
|------|---------|
| 202 | Job accepted. |
| 200 | The call succeeded. |
| 400 | A form value is invalid. |
| 401 | API key missing or wrong. |
| 404 | Unknown `job_id`. |
| 409 | Download before `done`, or apply before the compare job is ready. |
| 500 | The server was started with no `API_KEY`. |

## POST /route/run-to-compare

| Field | Required | Value |
|-------|----------|--------|
| `visio` | Yes | Zip of the drawings |
| `dnac` | Yes | DNAC CSV or Excel |
| `nce` | Yes | NCE CSV or Excel. Prefer the file prepared with LLDP ports |
| `lldp` | Yes | LLDP neighbors Excel |
| `soft` | No | Blank or `true`: soft pairing on. `false`: soft pairing off |
| `allow_mixed` | No | Blank or `true`: mixed export days allowed. `false`: all three sources must be the same day |
| `keep_for` | No | Whole number. Blank keeps server files until you delete the job |
| `keep_unit` | When `keep_for` is set | `days` or `hours` |

The response includes `job_id`, `poll`, and `download`. Use that `job_id` for phase 2.

Replace `<server-pc-name>` with the server PC name, `YOUR_KEY` with the key from the server window, and the three export names with your dated files.

```powershell
curl.exe -X POST "http://<server-pc-name>:8000/route/run-to-compare" `
  -H "X-API-Key: YOUR_KEY" `
  -F "visio=@visio.zip" `
  -F "dnac=@<dnac-file>" `
  -F "nce=@<nce-file>" `
  -F "lldp=@<lldp-excel>"
```

## Review the 03 workbook

| Column | Use |
|--------|-----|
| `visio_fix_ready` | `yes` means step 04 can edit this row |
| `visio_problem_types` | Which fields differ: `ap_name`, `ap_ip`, `ap_port`, `path_separators` |
| `bucket` | What to do first |

Check a few rows against the drawing: AP name, Visio IP, and Visio port. If one site looks wrong, limit phase 2 with `site` or `exclude`, or correct the drawing and run phase 1 again.

## POST /route/apply-edits

| Field | Required | Value |
|-------|----------|--------|
| `compare_job_id` | Yes | `job_id` from phase 1 |
| `categories` | No | Blank or `all`: name, IP, port, and path separators. Or a comma list: `ap_name`, `ap_ip`, `ap_port`, `path_separators` |
| `site` | No | Repeat to edit only those site folders |
| `exclude` | No | Repeat to skip those site folders |

The response includes a new `job_id`. Poll and download that new id.

Replace `<server-pc-name>`, `YOUR_KEY`, and `PASTE_PHASE_1_JOB_ID` with the values from your run.

```powershell
curl.exe -X POST "http://<server-pc-name>:8000/route/apply-edits" `
  -H "X-API-Key: YOUR_KEY" `
  -F "compare_job_id=PASTE_PHASE_1_JOB_ID" `
  -F "categories=ap_ip,ap_port"
```

## Download contents

Phase 1 zip contains the Results workbooks: `01_AP_Source_Catalog.xlsx`, `02a_Visio_Inventory.xlsx`, `02b_Visio_AP_Vendor.xlsx`, `03_Catalog_vs_Visio_Compare.xlsx`, and `source_manifest.json`.

Phase 2 zip adds the 04 and 05 workbooks, and only the `.vsdx` files that were edited. Unchanged drawings stay in your original zip.

## Limits

![When a drawing needs a manual check](docs/logic_charts/04_limits.png)

| Limit | What to do |
|-------|------------|
| Client and server on different networks | Open the docs page from the same network, using the server PC name. |
| Raw LLDP JSON uploaded on the docs page | Run `prepare_inputs.py` and upload the neighbors Excel. |
| Drawings left as `.vsd` | Convert to `.vsdx` before the run if you need a reliable AP-icon check. |
| A new site whose drawing style is unlike the current set | Name, IP, or port can be joined to the wrong AP. Review the 03 workbook before phase 2. |
| AP name on one side of the page, IP and port on the other, joined only by a long arrow | Check those rows by hand. |
| uvicorn restarted | Earlier `job_id` values return 404. Start a new compare. |

The flowchart files are in `docs\logic_charts`.
