# Server

This folder hosts the webpage. It compares Cisco DNA Center (DNAC), Huawei NCE, and LLDP with Visio LAN drawings, then can update text on those drawings.

Use 64-bit Python 3.10 or newer. DNAC, NCE, LLDP, and the Visio zip are not in this download. You add those files after you unzip.

| Folder | What it is |
|--------|------------|
| `server` | The program. Start it here. |
| `client` | Where you put the input files, and where you run `prepare_inputs.py`. |

If the Visio drawings are still `.vsd` as well as `.vsdx`, convert them with `convert_vsd_to_vsdx.py` in the parent folder before you zip the drawings. Long switch command lines in a JSON file are sliced with `JSON_Filter.py` in that same parent folder. Both are described in the main README.

## 1. Start the server

Open **PowerShell** in `server-run\server`. Leave this window open.

```powershell
pip install -r requirements.txt
python -c "import secrets; print(secrets.token_urlsafe(32))"
$env:API_KEY="paste-the-string-here"
python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

`python -c` prints a long key. Copy that key into `$env:API_KEY="..."`, then run the uvicorn line.

On this PC open [http://127.0.0.1:8000/route/docs](http://127.0.0.1:8000/route/docs). Click **Authorize** and paste the same key. The header name is `X-API-Key`.

Another computer on the same network opens `http://<server-pc-name>:8000/route/docs`. `<server-pc-name>` is the Windows name of the computer that started the server. Read that name from the `Other PCs` line in the server window. The client uses that name and the `/route` path. Leave the Wi-Fi address out of the client. If the other PC cannot open that page, allow port 8000 in Windows Firewall on the server PC.

Download a finished zip before you restart. A restart clears every `job_id`. Start only one Apply for the same compare job. Collect DNAC, NCE, and LLDP on the same day when you can. Keep one current drawing in each site folder.

To stop the server, click that window and press **Ctrl+C**.

## 2. Put the input files in client\inputs

Open a second PowerShell window in `server-run\client`. Put your files in `inputs`. Keep the original file names. The name must show which source it is.

| File | Name contains |
|------|----------------|
| Visio zip | `visio.zip` |
| DNAC export, CSV or Excel | `dnac` or `Devices` |
| NCE export, CSV or Excel | `nce` or `deviceinfo` |
| LLDP JSON, or the neighbors Excel | `lldp` |

Then run:

```powershell
python prepare_inputs.py
```

Dated copies are written to `client\inputs\by_date`. One folder per collection day, with `DNAC`, `NCE`, and `LLDP` inside it.

The guides and flowcharts are in `docs`. Step-by-step pipeline rules are in `server\README.md`.
