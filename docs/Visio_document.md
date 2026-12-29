# AP catalog vs Visio

## Overview

This service compares Cisco DNAC, Huawei NCE, and LLDP with Visio drawings, then writes the Visio text you select.

Phase 1 runs steps 01–03 and returns review files. Phase 2 runs steps 04–05 and edits the drawings.

| Item | Value |
|------|--------|
| Server PC | `http://127.0.0.1:8000/route/docs` |
| Another PC | `http://<pc-name>:8000/route/docs` |
| `<pc-name>` | The name on the uvicorn `Other PCs` line |
| Auth | Header `X-API-Key` |

Step 03 compares the catalog with the uploaded drawings. Step 05 compares that same catalog with the Visio text after step 04.

![Steps 01 to 05](logic_charts/03_steps.png)

## Input

| Source | File | Upload field |
|--------|------|--------------|
| DNAC | Device export, CSV or Excel. Name starts with `Devices`, or contains `dnac` | `dnac` |
| NCE | AP export, CSV or Excel. Name contains `deviceinfo` | `nce` |
| LLDP | Job JSON, or neighbors Excel | `lldp` after conversion to neighbors Excel |
| Visio | Site drawings, zipped as `visio.zip` for `call_api.py` | `visio` |

Put the files in `server-run\client\inputs`. Run `server-run\client\prepare_inputs.py` before the upload. The steps are in Process, Client PC. Upload the three files the script prints under `Using`. The docs page does not convert LLDP JSON.

Convert `.vsd` to `.vsdx` before you zip the drawings. Make the Visio zip neat before upload. Keep one current drawing in each site folder. Mark or remove `old`, `copy`, `version 1`, and other older files. Keep the site folder names tidy. Mark an older file with `(old)`.

## Output

Phase 1 download, drawings unchanged:

| File | Use |
|------|-----|
| `01_AP_Source_Catalog.xlsx` | Catalog rows from DNAC, NCE, and LLDP. The same AP name can stay as two rows when IP or MAC differ |
| `02a_Visio_Inventory.xlsx` | Name, port, and IP read from the drawings |
| `02b_Visio_AP_Vendor.xlsx` | Cisco or Huawei from the drawing legend |
| `03_Catalog_vs_Visio_Compare.xlsx` | Catalog paired to Visio. Review this before phase 2 |
| `source_manifest.json` | Source file name and export day |

Phase 2 download adds `04_Visio_Update_Actions.xlsx`, `05_Visio_Followup_Report.xlsx`, `02a_Visio_Inventory_from_Vn.xlsx`, and only the `.vsdx` files that step 04 edited.

The 05 workbook has five sheets:

| Sheet | Meaning |
|-------|---------|
| Summary | Counts, and a note when export days differ |
| Needs a person | Work list. Person action is the short job. Why states the reason. If step 04 already changed the Visio text, Why says that first. A withheld Visio IP asks you to check the IP on the drawing |
| Visio updated | A pending or soft-name write that stayed. The Visio before and after text differ. A Migration or Unreachable write stays on Needs a person |
| Already matched | Aligned with Visio. Name, IP, and port already agree |
| All APs | Every catalog AP and every Visio AP, once |

The last columns on each 05 sheet are the catalog AP name, IP, interface port, vendor, connected switch, Information from, AP status, and Status from. Those values come from DNAC, LLDP, or NCE. Information from names the source of each catalog value. Status from names the source of the AP status. A blank cell means that source has no value. Differing export days are a note on a good row.

## Process

### Server PC

Open PowerShell in `server-run\server`:

```powershell
pip install -r requirements.txt
python -c "import secrets; print(secrets.token_urlsafe(32))"
$env:API_KEY="paste-the-string-here"
python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

Leave that window open. On this PC open `http://127.0.0.1:8000/route/docs`. Another PC on the same network opens the `Other PCs` URL. If that PC cannot open the page, allow port 8000 in Windows Firewall on the server PC.

A restart clears every `job_id`. Download a finished zip before you restart. Start only one Apply for the same compare job. To stop the server, press **Ctrl+C** in that window.

### Client PC

1. Put the DNAC export, the NCE export, the LLDP file, and `visio.zip` in `server-run\client\inputs`, or in `inputs\inbox`. Keep the original file names. Convert `.vsd` to `.vsdx` before you zip the drawings.

2. Prepare the controller files with `server-run\client\prepare_inputs.py`. Open PowerShell in `server-run\client`:

```powershell
python prepare_inputs.py
```

The script reads the files in `inputs` and `inputs\inbox`. DNAC is dated. LLDP JSON is converted to the neighbors Excel. NCE is glued to that LLDP Excel. The dated copies go to `inputs\by_date\YYYY-MM-DD\DNAC`, `NCE`, and `LLDP`.

A second run on the same day replaces that day's file. If a later run adds only one source, the other two stay on their earlier days. When the script finishes, it prints the three files under `Using`. Upload those three files. The docs page does not convert LLDP JSON. If NCE is present and no LLDP file is available, add the LLDP file and run `prepare_inputs.py` again.

3. Open the docs page. Click **Authorize** and paste the server key. Upload `visio.zip` and the three files printed by `prepare_inputs.py`. Start phase 1.

4. When `status` is `done`, download the zip. Review `03_Catalog_vs_Visio_Compare.xlsx` before Apply. If Summary names a site folder with more than one unmarked drawing, review that folder. Apply still writes the ready rows on the drawings that were read.

5. Start phase 2. Choose the categories, and optionally one site. When that job is `done`, download the edited drawings and open the 05 **Needs a person** sheet.

Collect DNAC, NCE, and LLDP on the same day when you can.

![Server, client, and the docs URL](logic_charts/01_setup.png)

## Limitations

| Limit | Result |
|-------|--------|
| Client on another network | The docs page does not open |
| Phone hotspot | Use the server PC hotspot IP. A phone often cannot open the Windows name |
| uvicorn restart | An earlier `job_id` returns 404 |
| Raw LLDP JSON uploaded on the docs page | The server refuses the upload. Run `prepare_inputs.py` first |
| Drawing left as `.vsd` | Text can still be read. The blank-icon check is unreliable |
| Aspose convert without a license | The converted file can look empty |
| Several unmarked `.vsdx` files in one site folder | Every unmarked file is read. `version 1` or `copy` is still read. The 03 Summary names that site folder. Apply still writes the ready rows on the drawings that were read |
| Older file marked `old`, `archive`, `backup`, `decom`, `discom`, `obsolete`, or `outdated` | That path is skipped |
| Several folders named `Visio D-M-YYYY` | Only the newest date is read |
| Drawing method not seen in the current site set | A new site, or a page drawn in a way the current campuses do not use, can mismatch. The AP can stay unpaired, or the IP or port can be taken from another AP. A 02a page-review line withholds those thin IPs, and 03 keeps them blank for a hand check |
| IP and port far from the AP name, or joined only by a long arrow | The compare can attach the wrong IP or port |
| Hard pair | At least 4 of the 5 name parts must match: site, floor, closet, AP number, and description |
| Same IP, different name | A shared IP alone does not join a catalog AP to a Visio shape. If site, floor, closet, and AP number match and only the description differs, 03 can hard-pair the rows. The IP already matches, so 04 rewrites the Visio name when that row is ready. If the names are too different to pair, and that catalog IP is already on a Visio-only shape, 03 marks `Review [same IP — Visio name differs]`. The matching Visio or catalog name is in `same_ip_visio_name`. Step 04 and step 05 do not add a second AP and do not rename that shape from the IP |
| Site alias | ST1 and SWS only. This is the old migration site name. Some people still use the other site name. It is this one historical case |
| Soft pairing | Step 03 joins a catalog AP to a Visio AP when the AP IP is the same and the name is a near-miss, such as CPS-COP against CPA-COP. The 03 row stays `Review [soft name pair]` so a person can review it after phase 1. `visio_fix_ready=yes`, and 03 names the recommended Visio text. Phase 1 `soft` trusts soft port links. Phase 2 `soft=true` writes the planned text as a normal Visio update. Phase 2 `soft=false` leaves the drawing unchanged, and step 05 puts the row on Needs a person |
| Shared Visio IP | If two Visio shapes show the same IP, 03 writes the other AP name in `same_ip_visio_name`. Pairing still uses the AP name. A planned Pending IP write can still run |
| Enable LLDP | The person job is to poll LLDP. If the AP is not on Visio, do not add it until the port is known. If the AP name is already paired and the Visio IP is firm, step 04 can still write the catalog IP. The row stays on Needs a person. Why names any leftover Visio name, IP, or port |
| Source identity | If DNAC, NCE, and LLDP on one catalog row disagree on MAC, IP, or AP name, step 03 marks `Review [DNAC/NCE/LLDP identity differs]`. All APs still shows the NCE name, the LLDP name, and the Visio name. Pairing used the LLDP name when that name matches Visio. Case and separator differences stay accepted. Step 04 and step 05 do not modify those drawings |
| LLDP day | Pairing and identity Review follow the names LLDP currently holds. If LLDP is older than DNAC and NCE, a later LLDP export can move a row from identity Review to a name edit, or from a pair to two unpaired rows |
| Modify counts | 03 Pending, 03 visio_fix_ready, 04 Modified, and 05 Visio updated are different counts. The 03, 04, and 05 Summaries print the split. A Pending row whose Visio port link is weak stays Pending, `visio_fix_ready=no`, and 05 asks a person to change the Visio name by hand |
| Phase 2 | Writes only the fields you select, from the 03 result |
| Step 05 finished | The report describes the post-edit result. It does not prove that a messy folder or a new drawing method was read correctly |
| Full 04 drawing apply | Step 04 writes the ready name, IP, and port text on a full drawing apply. Step 05 then compares the catalog with the Visio text after that write |
| Company network and 24-hour wait | Company Wi-Fi or firewall access, and the live 24-hour keep wait, are still outside the completed checks |
| Server folder | A server started from an older folder, such as `23_12__0145`, will not run this local code |

When a site folder still has more than one unmarked drawing, the 03 IP or port is not on the current page, or the drawing method is new for this site set, review that site. Mark or remove the older files when you can. Apply still writes the ready rows on the drawings that were read. A page-review IP stays blank until a person checks the drawing.

## Additional readings

### API calls

| Method | Path | Success | Use |
|--------|------|---------|-----|
| GET | `/route` | 200 | Health check. No API key |
| POST | `/route/run-to-compare` | 202 | Start phase 1. Returns a compare `job_id` |
| GET | `/route/jobs` | 200 | List jobs held by this server process |
| GET | `/route/jobs/{job_id}` | 200 | `queued`, `running`, `done`, or `failed` |
| GET | `/route/jobs/{job_id}/progress` | 200 | Latest progress |
| GET | `/route/jobs/{job_id}/log` | 200 | Log text. `tail` defaults to 80. `tail=0` is the full log |
| GET | `/route/jobs/{job_id}/download` | 200 | Result zip, only when `status` is `done` |
| POST | `/route/apply-edits` | 202 | Start phase 2 from a finished compare job |
| DELETE | `/route/jobs/{job_id}` | 200 | Drop one job |

Save `job_id` from the 202 body. Poll until `status` is `done`, then download.

| Code | When |
|------|------|
| 400 | Unknown `categories`, `keep_for` and `keep_unit` do not match, LLDP is not the neighbors Excel, or the Visio zip is invalid |
| 401 | `X-API-Key` missing or different from the server `API_KEY` |
| 404 | This server process does not hold that `job_id` |
| 409 | Download before `done`, or Apply while the compare job is not ready |
| 500 | A protected call arrived and the server has no `API_KEY` |

### Phase 1 form

`POST /route/run-to-compare`, `multipart/form-data`.

| Field | Required | Value |
|-------|----------|-------|
| `visio` | Yes | Zip of the drawings |
| `dnac` | Yes | DNAC CSV or Excel |
| `nce` | Yes | NCE CSV or Excel |
| `lldp` | Yes | LLDP neighbors Excel |
| `soft` | No | Blank or `true`: trust soft port links. Same-IP name near-misses still appear in 03 as `Review [soft name pair]`. `false`: do not trust soft port links. Phase 2 `soft` decides whether those planned rows are written |
| `allow_mixed` | No | Blank or `true`: mixed export days allowed. `false`: the three exports must share one day |
| `keep_for` | No | Whole number. Blank keeps the files until DELETE |
| `keep_unit` | When `keep_for` is set | `days` or `hours` |

```powershell
curl.exe -X POST "http://<pc-name>:8000/route/run-to-compare" `
  -H "X-API-Key: YOUR_KEY" `
  -F "visio=@visio.zip" `
  -F "dnac=@<dnac-file>" `
  -F "nce=@<nce-file>" `
  -F "lldp=@<lldp-excel>"
```

Optional client script:

```powershell
pip install requests
python call_api.py --address http://<pc-name>:8000/route --key YOUR_KEY
```

`call_api.py` needs the PC name and the `/route` path. The default run is phase 1 only. After you review 03, start phase 2 with `--phase apply --compare-job <id>`.

### Phase 2 form

`POST /route/apply-edits`.

| Field | Required | Value |
|-------|----------|-------|
| `compare_job_id` | Yes | `job_id` from a compare job whose `status` is `done` |
| `categories` | No | Blank or `all`, or a comma list of `ap_name`, `ap_ip`, `ap_port`, `path_separators` |
| `site` | No | Repeat to keep only those site folders |
| `exclude` | No | Repeat to skip those site folders |
| `soft` | No | Blank or `true`: write the 03 planned soft-name pairs as normal Visio updates. `false`: leave those rows unchanged for a person |
| `keep_for`, `keep_unit` | No | Same rule as phase 1 |

```powershell
curl.exe -X POST "http://<pc-name>:8000/route/apply-edits" `
  -H "X-API-Key: YOUR_KEY" `
  -F "compare_job_id=abc123def456" `
  -F "categories=ap_ip,ap_port" `
  -F "site=<site-folder>"
```

Poll and download the new apply `job_id`. The compare `job_id` still downloads the phase 1 zip.

### Keep and delete

| Action | Result |
|--------|--------|
| `keep_for` blank | Files stay until you delete the compare job |
| `keep_for` with `days` or `hours` | The clock starts after the job finishes |
| `DELETE` on the compare job | Removes the temp folder |
| `DELETE` on the apply job | The compare job still owns the folder |

### Drawing names and layout

The skip rule looks for `old`, `archive`, `backup`, `decom`, `discom`, `obsolete`, and `outdated` in the folder name, the file name, or the page-tab name. Free text drawn on the page is not a skip mark. A floor-plan page tab is skipped.

If two unmarked files hold the same AP name and the IP or port differs, step 02a keeps one row. It does not choose the newest file date. The kept IP or port can come from the older file.

The reader joins an AP name, an IP, and a switch port when those texts sit in one vertical stack, in one box, or in one column under the AP. A long arrow, a far label, or a mixed text box can attach the IP or port to another AP.

![Layouts that pair, and layouts that need a manual check](logic_charts/04_drawing_limits.png)

### Common failures

| Symptom | Fix |
|---------|-----|
| Browser cannot open the docs page | Use the `Other PCs` URL on the same network. Allow port 8000 in Windows Firewall |
| 400 on phase 1 | LLDP is a JSON. Run `prepare_inputs.py` and upload the neighbors Excel |
| 401 | Send the same key as the server `API_KEY` |
| 500 | Set `API_KEY` and start uvicorn again |
| 409 on download | Poll until `done`. If `failed`, read the log |
| 409 on Apply | Finish phase 1 and send that compare `job_id` |
| 404 for a `job_id` that worked earlier | uvicorn was restarted. Start a new compare |
| Log sits on one AP line | Step 05 is still writing sheets or saving Excel. Wait until `status` is `done` |
