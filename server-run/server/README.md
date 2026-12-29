# AP catalog, Visio compare, apply, report

Python pipeline that merges **Cisco DNA Center (DNAC)**, **Huawei NCE**, and **LLDP**, compares them to **Visio** LAN drawings, optionally **updates text** on drawings, then writes a **follow-up** workbook.

| Location | Purpose |
|----------|---------|
| `Results/` | Step Excel and JSON logs |
| `work/CDN/Vn/` | Edited Visio copies (step **04** does not overwrite `drawings/`) |
| `Record/` | Snapshots of step **03** and step **05** day-over-day history |
| `drawings/` | Source Visio bundles (read by 02a/02b/04) |
| `data/` | Controller exports and prep scripts |

All paths in this guide are **relative to the tool root**: the folder that contains `run_full_pipeline.py`, `scripts/`, `data/`, `drawings/`, and `Results/` (after you unzip, open that folder — there is no required parent folder name).

All steps are normally run through **`run_full_pipeline.py`**. Open PowerShell or CMD, then:

```powershell
cd <folder-where-you-unzipped>
```

---

## Pipeline logic (brief)

| Step | Reads | Writes | What it does |
|------|--------|--------|----------------|
| **01** | DNAC CSV + NCE (Excel or CSV) + LLDP Excel | `Results/01_AP_Source_Catalog.xlsx` | One AP catalog from controllers and wire view |
| **02a** | `drawings/` (`.vsdx`) | `Results/02a_Visio_Inventory.xlsx` | AP names, ports, same-page IPs, icon pairing. A name plus an icon stays on Links even with a blank IP. The IP vote is the same on every site. A crowded page whose subnets are mixed in the same columns uses a stricter bar. A text box with the AP name, the port, and exactly one IP keeps that address |
| **02b** | Same drawings | `Results/02b_Visio_AP_Vendor.xlsx` | Cisco vs Huawei hint from legend |
| **03** | 01 + 02a + 02b | `Results/03_Catalog_vs_Visio_Compare.xlsx` | Pair catalog vs Visio. Loads a no-port, no-IP Visio row when `ap_icon` is yes. **bucket** adds the missing-icon review on any action when `ap_icon` is no |
| **04** | 03 workbook + drawings | `work/CDN/Vn/` + `04_Visio_Update_Actions.xlsx` | Reads the 03 workbook (does not pair again). Copies drawings, then changes **text** where **03** and your flags allow |
| **05** | 03 + 02a inventory + 04 edit log | Follow-up workbook under `Results/` | Finished vs still needs a person. Does not read the drawings again when 02a is on disk |

**Rule of thumb:** **03** decides the story and whether a row is safe to edit (`visio_fix_ready`). **04** only applies categories you pass on the command line (`--all`, `--ap-name`, …). Legacy optional step **`05_spacing`** (`05_detect_spacing_problem.py`) is skipped when you use **`--skip-spacing`** (recommended).

---

## Prerequisites

### Software

| Requirement | Used for |
|-------------|----------|
| **Python 3.10+** (64-bit recommended) | All steps |
| **openpyxl** | Excel read/write (01–05, LLDP/NCE prep) |
| **aspose-diagram-python** | Step **04** Visio `.vsdx` text edits (`pip install aspose-diagram-python`) |
| **Aspose.Diagram license** | Place **`Aspose.License.txt`** in the tool root (same folder as `run_full_pipeline.py`). Step **04** fails without a valid license. |

Install example:

```powershell
pip install openpyxl aspose-diagram-python
```

Other steps use the Python standard library only.

### Data and files

- **Visio drawings** as **`.vsdx`** (preferred for 02a/04). Make the Visio zip neat before upload. Keep one current drawing in each site folder. Mark or remove `old`, `copy`, `version 1`, and other older files. Keep the site folder names tidy.
- Before step **04**, **close** `Results/03_Catalog_vs_Visio_Compare.xlsx` if it is open in Excel (otherwise compare may save under a timestamp name and apply can drop to zero rows).

### Step 04 safety (by design)

- **Sites:** all site folders run by default. Limit with `--SSP`, `--LGM`, or `--site CODE` (repeatable).
- **Visio text edits:** with no category flag, step **04** writes only an IP that step **03** already marked glued and ready. A name write needs **`--ap-name`**, a port write needs **`--ap-port`**, and **`--all`** writes name, IP, port, and path separators.

---

## Data to collect

| Source | What to export | File format | Used by |
|--------|----------------|-------------|---------|
| **DNAC** | Wireless / device inventory | **CSV** (e.g. `Devices-MM-DD-YYYY.csv`) | **01** |
| **NCE** | AP device export | **CSV** (e.g. `*_deviceinfo.csv`) or prepared **Excel** | **01** (after merge, see below) |
| **LLDP collector** | Job output | **JSON** whose name contains `lldp` or `job` | Prep → Excel → **01** |
| **Visio** | Site LAN diagrams | **`.vsdx`** per site | **02a**, **02b**, **04** |

For Huawei paths that rely on switch/port from LLDP, step **01** should use the **merged** NCE workbook (`NCE_AP_with_LLDP-*.xlsx`), not only raw NCE CSV, unless your site process says otherwise.

---

## Where to put input files

### Default (step **01**): dated folders

Step **01** picks the **newest** `YYYY-MM-DD` folder under `data/by_date/`, and for each source may walk to older days if a file is missing.

The folder date and the file names below are one example. Use the date and file names from your own export.

```text
data/by_date/<YYYY-MM-DD>/
  DNAC/<dnac-file>
  NCE/<nce-file>
  LLDP/<lldp-excel>
```

Expected patterns inside each subfolder:

| Subfolder | Newest file match |
|-----------|-------------------|
| `DNAC/` | `*.csv` |
| `NCE/` | `*.csv` or `*.xlsx` |
| `LLDP/` | `LLDP_job_*.xlsx` (sheet **Neighbors**) |

### Flat layout (no `by_date`)

Put files under `data/DNAC/`, `data/NCE/`, `data/LLDP/` and run the pipeline or step **01** with **`--no-by-date`**.

### Mixed export days

If DNAC, NCE, and LLDP were exported on **different calendar days** on purpose, add **`--allow-mixed-exports`** on the full pipeline run (step **01** records dates in `source_manifest.json`).

---

## Prepare LLDP and NCE (before pipeline)

Run these **after** you have DNAC/NCE exports and the LLDP **JSON**. Switch hostnames in the LLDP Excel are filled from switch rows in `data/DNAC` and `data/NCE` (and cached in `data/LLDP/switch_ip_names.json`).

### A — Convert LLDP JSON → Excel

```powershell
cd data\LLDP
python LLDP_JSON_to_Excel.py --json <lldp-json> --out <lldp-excel>
```

- Interactive mode: `python LLDP_JSON_to_Excel.py` (prompts for JSON name).
- Optional override: `--switch-map PATH.xlsx`
- Copy the resulting `LLDP_job_*.xlsx` into `data/by_date/<day>/LLDP/` or `data/LLDP/`.

### B — Merge NCE AP export + LLDP Excel

```powershell
cd data\NCE
python merge_nce_ap_with_lldp.py --nce <nce-export> --lldp ..\LLDP\<lldp-excel> --out <nce-with-lldp-excel>
```

NCE input can be **CSV** or **xlsx**. Output is the workbook step **01** expects for LLDP-enriched switch/port columns.

### C — Place DNAC CSV

Copy the DNAC **CSV** into the same dated folder’s `DNAC/` subfolder (or `data/DNAC/` with `--no-by-date`).

### D — Run catalog only (optional check)

```powershell
python scripts/01_build_ap_source_catalog.py --out Results/01_AP_Source_Catalog.xlsx
```

(Run from the tool root, same folder as `run_full_pipeline.py`.)

Override paths explicitly if needed:

```powershell
python scripts/01_build_ap_source_catalog.py --dnac path\Devices.csv --nce path\NCE_AP_with_LLDP.xlsx --lldp path\LLDP_job_*.xlsx --out Results/01_AP_Source_Catalog.xlsx
```

---

## Prepare Visio drawings

- Put bundles under **`drawings/`** as a dated folder, e.g. `drawings/Visio 16-11-2026/`.
- Site layout matches `work/CDN/Vn`: e.g. `SSP/SSP-LAN.vsdx`, `LGM/LGM-LAN.vsdx`.
- By default, **02a/02b/04** use the **latest** `Visio D-M-YYYY` folder only. To scan every dated folder, add **`--all-visio-bundles`**.
- **04** writes to **`work/CDN/Vn/`**; originals under `drawings/` stay unchanged.

---

## Run the pipeline

### Quick recipes

| Goal | Command |
|------|---------|
| **Default** — 01→05, all **03** fix types on Visio, no legacy spacing Excel | `python run_full_pipeline.py --skip-spacing --all` |
| **Soft pairing + soft apply** | `python run_full_pipeline.py --skip-spacing --soft --all` |
| **Dry run** (04 Actions only, no Visio writes) | `python run_full_pipeline.py --skip-spacing --soft --all --no-apply` |
| **Only AP names** on Visio | `python run_full_pipeline.py --only 04 --ap-name` |
| **Names + ports + path separators** | `python run_full_pipeline.py --only 04 --ap-name --ap-port --path-separators` |
| **Mixed-age DNAC/NCE/LLDP** | add `--allow-mixed-exports` |
| **Every Visio date folder** under `drawings/` | add `--all-visio-bundles` |
| **One drawing only** | add `--file YourSite.vsdx` (step **04**) |
| **One or more sites only** | add `--site <site-folder>` (step **04** / full pipeline). Repeat `--site` for more than one folder |
| **All sites except some** | add `--no-SSP` or `--exclude "CSW (Cheung Sha Wan office)"` (repeatable) |
| **All sites** (default) | omit site flags, or add `--all-sites` |
| **Re-run from compare** after new catalog | `python run_full_pipeline.py --from 03 --skip-spacing --all` |
| **03 compare only** | `python run_full_pipeline.py --only 03` |
| **Legacy spacing workbook** | `python run_full_pipeline.py --only 05_spacing` or full run **without** `--skip-spacing` |
| **05 after spacing-only** | `python run_full_pipeline.py --only 05 --soft` (if you used `--soft` in **04**) |

**Step 04 safety:** Without `--ap-name`, `--ap-ip`, `--ap-port`, `--path-separators`, or **`--all`**, step **04** does **not** change Visio (Actions/log only with `--no-apply`).

**05 vs 05_spacing:** With **`--skip-spacing`**, the path is `01 → 02a → 02b → 03 → 04 → 05`. Without it, the default full run may stop after **`05_spacing`**; run `--only 05` afterward if you need the main follow-up report too.

---

## What to do after each step

| After | Open | Action |
|-------|------|--------|
| **01** | `Results/01_AP_Source_Catalog.xlsx` | Confirm DNAC/NCE/LLDP rows, reachability, tags |
| **02a** | `Results/02a_Visio_Inventory.xlsx` | Spot-check AP names/ports; optional **Soft port links** sheet |
| **03** | **All APs** — column **`bucket`**; **Summary** — export day line (green = same day, red = mixed) | Work order; use **Visio fix ready** sheet only when planning **04** |
| **04** | `04_Visio_Update_Actions.xlsx` + `work/CDN/Vn/` | Verify drawing text |
| **05** | Follow-up workbook in `Results/` | Rows marked finished vs needs a person |

Re-run **03** (or `--from 03`) after any catalog, LLDP/NCE merge, or Visio inventory change before **04**.

---

## Step 03 — labels operators use

Open **`03_Catalog_vs_Visio_Compare.xlsx`**, sheet **All APs**.

| Field | Meaning |
|-------|---------|
| **`bucket`** | What to do first (migration, dead AP, check Visio tag, **Active AP, add in Visio**, aligned, …) — there is no separate **New AP** tab; add-on-Visio work uses **Active add Visio** |
| **`alignment_bucket`** | Technical classifier (auto-edit, LLDP, …); step **05** still uses this |
| **`visio_fix_ready`** | `yes` = row **may** be edited in **04** if you pass matching CLI flags |
| `visio_problem_types` | Comma list: `ap_name`, `ap_ip`, `ap_port`, `path_separators` |
| `visio_fix_*` | Target values catalog expects on Visio |

**Do not mix up `bucket` and `visio_fix_ready`.** Example: a row can show name mismatch and `visio_fix_ready=yes` for `ap_name`, but **`bucket`** still says unreachable / check tag because DNAC reachability story wins — fix the tag or reachability before trusting a name edit.

Useful sheets: **Summary** (bucket counts + **Controller export collection day**), **Visio fix ready**, **Active add Visio**, **Migration** / **Potential mig** / **Review shared IP mig** tabs (filtered by `bucket`). Row **1** = group banner, row **2** = column headers, row **3+** = data.

**Summary export days:** **Green** = DNAC/NCE/LLDP from the same collection day; **red** = different days; **amber** = dates unknown (re-run **01**).

**Migration vs potential (step 03):** Requires **one up / one down** per pair (except **Migration (both sources offline)**). **Firm** `Migration (old/new AP)` only when migration name identity matches **and** row IPs overlap. **Potential** covers same name with **different** exported IPs, shared-IP twins with strong room text or **DC-R2509 vs IDF-R3**-style closet labels, etc. Migration-only name rule: `Gym_Rm_1` = `Gym_Rm1` (does **not** change Visio pairing). How to run the server, the client, and the API: [docs/Visio_document.md](docs/Visio_document.md). Logic rollback file: `lib/story_03_backup_20261126_144538.py`.

| Column | Meaning |
|--------|---------|
| **`bucket`** | What to do first (includes migration labels) |
| **`alignment_bucket`** | Technical classifier from compare |
| **`catalog_delta`** | Change vs prior **01** run (not an action label) |
| **`migration_with`** | Twin AP name for swap rows |
| **`migration_confidence`** | `firm` or `potential` on migration buckets |

If DNAC, NCE, and LLDP on the same catalog row disagree on MAC, IP, or AP name, **bucket** is `Review [DNAC/NCE/LLDP identity differs]`. Case and separator differences, such as `Rm` / `rm` or `_` / `/`, stay accepted. Those Review rows keep `visio_fix_ready=no`. Step **04** and step **05** do not modify them.

A shared IP alone does not join a catalog AP to a Visio shape. If the names are 4 of 5 close and the IP already matches, **03** can mark a name edit. A same-IP name near-miss stays `Review [soft name pair]` in step **03** so a person can review it after phase 1. If the names are too different to pair, and that catalog IP is already on a Visio-only shape, **bucket** is `Review [same IP — Visio name differs]`. The matching Visio or catalog name is in `same_ip_visio_name`. If two Visio shapes show the same IP, **03** writes the other AP name in `same_ip_visio_name`. Step **04** and step **05** do not add a second AP and do not rename that shape from the IP. ST1 and SWS stay the only site alias. This is the old migration site name. Some people still use the other site name. An Enable LLDP row can still get a firm IP write. The row stays on Needs a person for the missing uplink. If the AP is not on Visio, do not add it until the port is known. Why names any leftover Visio name, IP, or port.

Step **04** writes the ready name, IP, and port text on a full drawing apply. Step **05** then compares the catalog with the Visio text after that write. **05** finishing does not prove that a messy folder or a new drawing method was read correctly. Company Wi-Fi or firewall access, and the live 24-hour keep wait, are still outside the completed checks. A server started from an older folder, such as `23_12__0145`, will not run this local code.

**03 Pending**, **03 visio_fix_ready**, **04 Modified**, and **05 Visio updated** are different counts. The 03 Summary prints Pending, ready, ready rows whose bucket is not Pending, and Pending rows that step 04 will not write. A Pending path-separator row on a weak Visio port link stays Pending with `visio_fix_ready=no`. Step 05 asks a person to change that Visio name by hand. A `Review [soft name pair]` row needs the same AP IP and a name near-miss. Step **03** marks it `visio_fix_ready=yes` with the recommended Visio text, and the row stays Review so a person can check it after phase 1. Phase 2 writes that row as a normal Visio update only when `soft` is true. Phase 2 `soft=false` leaves it for a person. Step 04 **All APs** includes the rows the 03 gate blocked.

**03 is the authority for 04.** Close the **03** workbook before running **04**.

---

## Step 04 — allowed modifications

Only rows with **`visio_fix_ready=yes`** and a matching **`visio_problem_types`** token are candidates. Story and alignment rules may still block a row (see `visio_fix_note`).

| CLI flag | What changes on the drawing |
|----------|------------------------------|
| `--ap-name` | AP hostname text |
| `--ap-ip` | IPv4 text on the AP shape (trusted catalog IP) |
| `--ap-port` | Interface / port label text |
| `--path-separators` | `_` vs `/` in the path only (same normalized name) |
| `--all` | All four above |
| `--soft` | Also apply soft near-miss pairs. A pair needs the same AP IP and a name near-miss. Phase 2 `soft=true` writes the 03 planned Visio text as a normal update. Phase 2 `soft=false` leaves those rows for a person. |
| `--no-apply` | `04_Visio_Update_Actions.xlsx` + log only; no `.vsdx` edits |
| `--with-standardize` | Broader path separator pass (slower; still needs a category flag or `--all`) |
| `--file Drawing.vsdx` | Limit to one drawing (substring match) |
| *(no site flags)* | All sites / all drawings in the active Visio bundle (default) |
| `--SSP` | Shorthand: drawing path contains a folder **exactly** named `SSP` (ALL CAPS token) |
| `--site CODE` | Same rule; repeat for several sites. Use the **exact** folder name — e.g. `--site "CSW (Cheung Sha Wan office)"` — not `--CSW` |
| Nested sites | `--GBG` includes drawings under `.../GBG/...` (e.g. `GBG/BPS/...`). `--BPS` limits to folders named `BPS` only |
| `--all-sites` | Explicit “all sites” (default when you omit site flags) |

**Note:** `--all` means all **fix types** (name, IP, port, path). It does not select sites — with no `--SSP` / `--site`, step **04** already runs on **all** site folders.

**Outputs:** `Results/04_Visio_Update_Actions.xlsx`, `04_Visio_Update_log.json`, edited files under `work/CDN/Vn/`.

Direct script example:

```powershell
python scripts/04_update_visio_drawings.py --results-dir Results --cdn auto --visio-folder drawings --all
python scripts/04_update_visio_drawings.py --results-dir Results --cdn auto --visio-folder drawings --all --site <site-folder>
python run_full_pipeline.py --only 04 --skip-spacing --all --site <site-folder>
python scripts/04_update_visio_drawings.py --results-dir Results --cdn auto --visio-folder drawings --all --no-apply
```

---

## Soft Visio port links (02a → 03)

- **Links** = certified AP↔port geometry (default for **03**).
- **Soft port links** = likely port on drawing but not certified (`why_not_certified` on **02a**).
- Default **03** does **not** treat soft ports as paired — buckets like **Review [soft port link]**.
- **`--soft`** on the pipeline (or **03** `--trust-soft-port-links`) promotes soft rows for compare/**04** when you accept the risk.

---

## Record and snapshots

| What | Where |
|------|--------|
| 03 compare snapshots | `Record/<date>/<time>/` |
| 05 prior-run fingerprints | `Record/status_snapshots/` |
| 02a uncertain ports | `02a_Visio_Inventory.xlsx` → **Soft port links** |

---

## Troubleshooting

| Issue | What to do |
|-------|------------|
| **04 applies 0 rows** | Close **03** Excel; confirm you passed `--all` or a category flag; filter **Visio fix ready** in **03** |
| Step **01** “no valid file” | Check `data/by_date/YYYY-MM-DD/{DNAC,NCE,LLDP}/` or use `--no-by-date` |
| LLDP Excel empty / no switch names | Put DNAC and NCE **switch** exports in `data/DNAC` and `data/NCE`; re-run `LLDP_JSON_to_Excel.py` |
| Mixed export dates blocked | Add `--allow-mixed-exports` |
| Wrong Visio bundle used | Rename or date folders under `drawings/`, or pass `--all-visio-bundles` deliberately |

---

## Appendix — `run_full_pipeline.py` flags

### Outputs

| Flag | Default | Meaning |
|------|---------|---------|
| `--results-dir PATH` | `Results/` | All step Excel/JSON/logs |
| `--drawings PATH` | `drawings/` | Visio source (latest `Visio D-M-YYYY` unless `--all-visio-bundles`) |

### Steps

| Flag | Meaning |
|------|---------|
| `--from STEP` | Start at `01`, `02a`, `02b`, `03`, `04`, `05_spacing`, or `05` |
| `--only STEP` | Run a single step |
| `--only-04` | Same as `--only 04` |
| `--skip-01` … `--skip-04` | Skip that step in a multi-step run |
| `--skip-spacing` / `--skip-05` | Skip **`05_spacing`**; run main **`05`** (recommended) |
| `--skip-05-spacing` | Skip **`05_spacing`** only |
| `--skip-05-report` | Do not run **`05`** |

### Step 01

| Flag | Meaning |
|------|---------|
| `--no-by-date` | Use `data/DNAC`, `data/NCE`, `data/LLDP` instead of `data/by_date/` |
| `--allow-mixed-exports` | Do not stop when DNAC/NCE/LLDP export dates differ |

### Steps 02a–03

| Flag | Meaning |
|------|---------|
| `--all-visio-bundles` | Scan every dated folder under `--drawings` |
| `--soft` / `--soft-inventory` | 02a: keep 3/4 readiness rows on Links (already the default export) |
| `--soft` / `--trust-soft-port-links` | 03: trust **Soft port links** as certified ports. Same-IP name near-misses still appear as `Review [soft name pair]` |

### Step 04 / 05

| Flag | Meaning |
|------|---------|
| `--all`, `--ap-name`, `--ap-ip`, `--ap-port`, `--path-separators` | See [Step 04](#step-04--allowed-modifications) |
| `--soft` / `--soft-apply` | Soft apply in **04** |
| `--no-apply` | No Visio writes |
| `--with-standardize` | Extra path separator pass |
| `--file NAME` | One `.vsdx` |
| `--site CODE` | Step **04**: one site folder (repeatable); or ALL-CAPS shorthand `--SSP` |
| `--all-sites` | Step **04**: all sites (default if no site flags) |
| `--version Vn` | Force `work/CDN/Vn` for spacing + follow-up |
| `--soft` (with **05**) | `--soft-report` when **04** used soft apply |

---

## Appendix — individual step scripts

```powershell
# 01
python scripts/01_build_ap_source_catalog.py --out Results/01_AP_Source_Catalog.xlsx
python scripts/01_build_ap_source_catalog.py --no-by-date --out Results/01_AP_Source_Catalog.xlsx

# 02a / 02b
python scripts/02a_extract_visio_inventory.py --folder drawings --out Results/02a_Visio_Inventory.xlsx
python scripts/02b_classify_visio_ap_vendor.py --folder drawings --out Results/02b_Visio_AP_Vendor.xlsx

# 03
python scripts/03_compare_catalog_to_visio.py --results-dir Results
python scripts/03_compare_catalog_to_visio.py --results-dir Results --trust-soft-port-links

# 05 follow-up
python scripts/05_visio_followup_report.py --results-dir Results --use-03-alignment --visio-drawings drawings
```

Step 05 compares the catalog with the Visio text after step 04. The workbook uses the same kind of finding as step 03. **Already matched** is Aligned with Visio. **Visio updated** is a pending or soft-name write that stayed, and the Visio before and after text differ. **Needs a person** is Enable LLDP and the other 03 buckets. Each AP is on one sheet. Differing DNAC, NCE, and LLDP export days are a note on a good row. The last columns on each sheet are the catalog AP name, IP, interface port, vendor, and connected switch. Those values come from DNAC, LLDP, or NCE, and a blank cell means that source has no value.

Optional: set `ACCURACY_STRICT=1` before **05** to keep more rows in **Needs a person** (see script header).

---

## Operator guide

Setup, inputs, outputs, and the API: [docs/Visio_document.md](docs/Visio_document.md). Regenerate the four diagram PNGs after chart edits (needs network for Kroki):

```powershell
cd <folder-where-you-unzipped>
python docs/logic_charts/render_logic_charts.py
```

PNGs are written next to each `.mmd` under `docs/logic_charts/`. Doc folder index: [docs/README.md](docs/README.md).

---

## HTTP API (optional)

The server holds the pipeline. A client PC holds the Visio files, the DNAC export, the NCE export, and the LLDP file (Excel or JSON), plus one or two Python scripts: `prepare` (raw JSON and NCE glue) and `call_api.py` (upload and download). Anyone on the same network can open the same calls at `http://<server-pc-name>:8000/route/docs`. `<server-pc-name>` is the Windows name of the computer that started the server. The browser cannot convert LLDP JSON. That conversion stays on the client.

The run is **two phases**: upload, review the 03 Excel, then choose what to edit in Visio. There is no one-shot call. Steps 04 and 05 run only after that review.

### Two-phase workflow

```
Phase 1  POST /route/run-to-compare   upload 4 inputs → 01→02a→02b→03 → download Excel to review
        (caller reviews 03_Catalog_vs_Visio_Compare.xlsx, decides what to fix)
Phase 2  POST /route/apply-edits      send the compare job_id + choices → 04→05 → download edited Visio + 05 report
```

### Setup

From this `server` folder, in CMD. There is no `.env` file. Set the key in the same window that starts the server, and leave that window open.

```bat
pip install -r requirements.txt
python -c "import secrets; print(secrets.token_urlsafe(32))"
set API_KEY=paste-the-string-here
python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

On the computer running the server, open `http://127.0.0.1:8000/route/docs`. Other PCs open `http://<server-pc-name>:8000/route/docs`. Replace `<server-pc-name>` with the name printed on the `Other PCs` line. Click **Authorize** and paste the key. The header name is `X-API-Key`. The other PC must be on the same network. If it cannot open the page, allow port 8000 in Windows Firewall. Download a finished zip before you restart. A restart clears every `job_id`. Start only one Apply for the same compare job.

On each start form, `keep_for` is a whole number and `keep_unit` is `days` or `hours`. Leave `keep_for` blank to keep the server files until you delete the job. Do not send a day count and an hour count for the same job. `0` means keep. The clock starts when the job finishes. An apply job writes that same deadline onto the compare job, because they share one folder.

`GET /route/jobs/{id}` field `progress` is the last log line. `GET /route/jobs/{id}/log` returns the last 80 lines. `tail=0` returns the full log. Click Execute again to see newer lines.

From the `client` folder next to this `server` folder. Put your four files in `client\inputs` first. Pass the same key you set above.

```bat
python call_api.py --address http://127.0.0.1:8000/route --key YOUR_KEY --prepare-only
python call_api.py --address http://127.0.0.1:8000/route --key YOUR_KEY --phase compare --keep-hours 8
python call_api.py --address http://127.0.0.1:8000/route --key YOUR_KEY --phase apply --compare-job <id> --categories all --no-cleanup
```

`--keep-days 2` is the same idea in days. Do not pass both. Without `--no-cleanup`, the client deletes the job after the zip downloads, so the keep clock never gets to run.

### Phase 1 — run to compare

`localhost` works on the computer that is running the server. From another PC, use `http://<server-pc-name>:8000`. Replace `YOUR_KEY` and the file names with your own files.

```powershell
curl -X POST http://localhost:8000/route/run-to-compare `
  -H "X-API-Key: YOUR_KEY" `
  -F "visio=@visio.zip" -F "dnac=@<dnac-file>" -F "nce=@<nce-file>" -F "lldp=@<lldp-excel>" `
  -F "soft=true" -F "allow_mixed=true"
```

Returns `202` with a `job_id`. Poll `GET /route/jobs/{id}` until `done`, then `GET /route/jobs/{id}/download`. The zip is named `pipeline_results_<job_id>.zip` and contains `01_AP_Source_Catalog.xlsx`, `02a_Visio_Inventory.xlsx`, `02b_Visio_AP_Vendor.xlsx`, `03_Catalog_vs_Visio_Compare.xlsx`, and `source_manifest.json`.

### Review

Open `03_Catalog_vs_Visio_Compare.xlsx`. The columns to look at:
- `visio_fix_ready` — `yes` means step 04 may edit this row for the categories you select, and only when the Visio port link is strong enough. A `Review [soft name pair]` row can also be `yes`: the AP IP matches, the name is a near-miss, and phase 1 plans the recommended Visio name, IP, or port. Phase 2 writes that text as a normal update only when `soft` is true.
- `visio_problem_types` — which fix types apply (`ap_name`, `ap_ip`, `ap_port`, `path_separators`).
- `bucket` / `story_bucket` — the alignment story.

### Phase 2 — apply edits with your choices

From another PC, replace `localhost` with `<server-pc-name>`.

```powershell
curl -X POST http://localhost:8000/route/apply-edits `
  -H "X-API-Key: YOUR_KEY" `
  -F "compare_job_id=<id-from-phase-1>" `
  -F "categories=ap_name,ap_port" `
  -F "soft=true" -F "allow_mixed=true"
```

| `categories` value | What step 04 edits |
|-------------------|--------------------|
| `all` (default if omitted) | every ready fix: name + IP + port + path separators |
| `ap_name` | only AP name fixes |
| `ap_ip` | only IP fixes |
| `ap_port` | only interface port fixes |
| `path_separators` | only `_` vs `/` separator fixes |
| `ap_name,ap_port` | combine any of the above, comma-separated |

Site filters (repeatable):
- `site=<site-folder>` — limit edits to that site folder. Repeat the field for more than one site.
- `exclude=<site-folder>` — skip that site folder. Repeat the field for more than one site.
- Neither — edit all sites (default).

Returns `202` with a new `job_id`. Poll until `done`, then download. The apply zip contains the Results workbooks and only the `.vsdx` files step 04 edited (a file counts as edited when a `Name__OLD_<stamp>.vsdx` backup sits beside it). The full drawing copy and those backups stay on the server.

### Endpoints

| Method | Path | Purpose |
|--------|------|---------|
| `GET` | `/route` | health + usage (no key) |
| `POST` | `/route/run-to-compare` | phase 1: 01→03 Excel for review |
| `POST` | `/route/apply-edits` | phase 2: 04→05 with your choices |
| `GET` | `/route/jobs` | list jobs |
| `GET` | `/route/jobs/{id}` | status. `progress` is the last log line. `keep_for` and `keep_unit` are the delete clock |
| `GET` | `/route/jobs/{id}/log` | last 80 log lines (`tail=0` for the full log) |
| `GET` | `/route/jobs/{id}/download` | result zip |
| `DELETE` | `/route/jobs/{id}` | forget job + delete temp files |

### Notes

- The compare job's folder stays until you delete it, or until `keep_for` runs out after the job finishes. Do not delete the compare job before the apply download has finished.
- The pipeline runs as a subprocess with `cwd` set to a temp dir, so it never touches your real `data/` or `drawings/`.
- Jobs are stored in memory; one server instance only. Restart loses in-flight jobs.
- Apply writes ready rows on a site folder that 02a marked with more than one unmarked drawing. The 03 Summary still names that folder.
- A 02a page-review row keeps a blank Visio IP in 03 and 05 until a person checks the page. Step 05 Person action is Check Visio IP on the drawing.
