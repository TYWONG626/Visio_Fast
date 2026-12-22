# AP catalog vs Visio

This folder holds the two prepare scripts, the server, and the guides.

| Item | Use |
|------|-----|
| `JSON_Filter.py` | Slice long switch-command text in a JSON capture |
| `convert_vsd_to_vsdx.py` | Convert Visio `.vsd` drawings to `.vsdx` |
| `server-run` | Start the webpage, upload the inputs, and run the compare |
| `docs` | Operator guide and flowcharts |

Use the two scripts first when the drawings or the switch JSON are not ready. Then use `server-run`. Read `docs` for the full run, the API, and the limits.

## JSON_Filter.py

`JSON_Filter.py` reads a switch capture JSON. It keeps the command and output pairs, and it splits one-line output that is longer than 120 characters. Short output is left as it is.

Open PowerShell in this folder:

```powershell
python JSON_Filter.py <your-switch-json> -o <filtered-json>
```

Replace both file names with the files on your PC. The filtered JSON is the file to keep.

To keep one command only:

```powershell
python JSON_Filter.py <your-switch-json> --command "display lldp neighbor" -o <filtered-json>
```

`--ip` keeps one switch address. `--no-slice` filters the JSON and does not split the long lines.

This script does not start the server and does not convert LLDP JSON to the neighbors Excel. That conversion is `prepare_inputs.py` in `server-run\client`.

## convert_vsd_to_vsdx.py

The pipeline expects `.vsdx`. If a drawing is still `.vsd`, convert it before you zip the drawings.

A full conversion needs Microsoft Visio, or `Aspose.License.txt` beside this script. Without a license, Aspose evaluation mode reads only part of the first page, and the new `.vsdx` can look empty.

Open PowerShell in this folder:

```powershell
python convert_vsd_to_vsdx.py --folder "<folder-that-holds-the-drawings>" --overwrite
```

Replace `<folder-that-holds-the-drawings>` with the folder on your PC. Each `.vsd` is written as a `.vsdx` beside it.

To convert one file:

```powershell
python convert_vsd_to_vsdx.py --file "<drawing.vsd>" --overwrite
```

Folders or files marked `old`, `archive`, `backup`, `decom`, or `discom` are skipped. After conversion, zip the `.vsdx` tree as `visio.zip`.

## server-run

`server-run` is the program that compares DNAC, NCE, and LLDP with the Visio drawings.

| Folder | Use |
|--------|-----|
| `server-run\server` | Start the webpage here |
| `server-run\client` | Put the input files here, then run `prepare_inputs.py` |

Open PowerShell in `server-run\server`:

```powershell
pip install -r requirements.txt
python -c "import secrets; print(secrets.token_urlsafe(32))"
$env:API_KEY="paste-the-string-here"
python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

Leave that window open. On the server PC, open `http://127.0.0.1:8000/route/docs`. On another PC on the same network, open `http://<server-pc-name>:8000/route/docs`. `<server-pc-name>` is the name on the `Other PCs` line in the server window. If that other PC cannot open the page, allow port 8000 in Windows Firewall. Download a finished zip before you restart the server. A restart clears every `job_id`. Start only one Apply for the same compare job. Collect DNAC, NCE, and LLDP on the same day when you can. Keep one current drawing in each site folder.

Put `visio.zip`, the DNAC export, the NCE export, and the LLDP file in `server-run\client\inputs`. Then, from `server-run\client`:

```powershell
python prepare_inputs.py
```

Upload the dated Excel files from `inputs\by_date`. The start commands and the input names are also in `server-run\README.md`.

## docs

`docs` holds the written guide and the flowcharts.

| File | Use |
|------|-----|
| `docs\Visio_document.md` | Full operator and API guide: inputs, outputs, phase 1, phase 2, and limits |
| `docs\README.md` | Short index of that guide |
| `docs\logic_charts` | Flowchart images used by the guide |

Read `docs\Visio_document.md` before the first run. The limits section says when a site folder or a drawing layout can put the wrong name, IP, or port into the compare.
