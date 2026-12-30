This client folder can prepare the controller files by itself. Copy this whole folder to the client PC, including lib and data.

Put your own files in inputs. They are not included in this download.

  visio.zip
  a DNAC CSV or Excel whose name contains dnac or Devices
  an NCE CSV or Excel whose name contains nce or deviceinfo
  an LLDP JSON, or the neighbors Excel, whose name contains lldp

Open PowerShell in this folder and run:

  pip install openpyxl
  python prepare_inputs.py

Dated copies are written to inputs\by_date. One folder per collection day, with DNAC, NCE, and LLDP inside it. prepare_inputs.py converts an LLDP JSON with the scripts in this folder's data folder. Switch names come from data\LLDP\switch_ip_names.json, and from a DNAC or NCE switch export if you put one in inputs.

The docs page can upload the four files without call_api.py. To use the script, the server must already be running. YOUR_KEY is the API_KEY from the window that started the server. The key is not stored in call_api.py.

Other PCs call http://<server-pc-name>:8000/route. Replace <server-pc-name> with the Windows name of the computer that started the server. On the server PC itself you can use http://127.0.0.1:8000/route. Pass that address on the command line. The default address inside call_api.py is only for the PC whose name is stored in that file.

  pip install requests
  python call_api.py --address http://<server-pc-name>:8000/route --key YOUR_KEY
  python call_api.py --address http://127.0.0.1:8000/route --key YOUR_KEY

The default `call_api.py` run is phase 1 only. Review the 03 Excel, then start phase 2 with `--phase apply --compare-job <id>`.
