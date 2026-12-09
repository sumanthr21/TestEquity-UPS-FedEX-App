# EOD → Master reports (Quotes · UPS · FedEx)

Agents send their EOD Excel files → the team uploads them in the Streamlit app → rows are appended to the data
tab of the right master → the Daily / Weekly / Month tabs recalculate from that tab when the file is opened.

| Report | Master (data tab) | Agent files |
|---|---|---|
| Quotes | `Equity_OS_Quotes_Master.xlsx` (Quote) | Mark.xlsx, Randhel.xlsx |
| UPS | `UPS_Tracking_Master.xlsx` (UPS Tracking) | Ivan / Jithin / Destiny / Jonathan UPS files |
| FedEx | `FedEx_Tracking_Master.xlsx` (FedEx Tracking) | Ivan / Jithin / Destiny / Jonathan FedEx files |

## Files
```
app.py              Streamlit app (2 tabs: Quotes | UPS & FedEx tracking)
eod_processor.py    Quotes EOD parsing / validation / duplicate check
tracking.py         UPS+FedEx EOD parsing, routing by tracking number, name & date fixes, duplicate check
xlsx_append.py      writes rows into a sheet's XML (keeps charts, comments, styles; works on 40 MB sheets)
master_writer.py    column layout of each master
common.py           week-of-month / month label helpers
github_store.py     read/write files in a GitHub repo
process_eod_cli.py  same logic for GitHub Actions (eod/incoming/quotes, eod/incoming/tracking)
config.py           agents, statuses, dispositions, paths  <- edit when the team changes
data_repo_template/ files for the separate private DATA repo (squash workflow)
```

## Setup (once)
1. **Code repo** (private): push everything except `data_repo_template/`. Deploy `app.py` on share.streamlit.io.
2. **Data repo** (private, e.g. `eod-data`): copy `data_repo_template/` into it and add the three masters to `master/`
   with the exact names above. The weekly workflow squashes history so the repo stays small
   (UPS+FedEx are ~15 MB per daily update).
3. Fine-grained GitHub token, *Contents: Read and write*, on the **data repo** only.
4. Streamlit → Settings → Secrets: copy `.streamlit/secrets.toml.example` and fill it in.

## Daily use
Tracking tab: drop **all** UPS and FedEx files at once → check the preview → *Update tracking masters*.
Quotes tab: drop Mark/Randhel files → *Update Quotes master*.
Each update is committed to the data repo and the agents' files are archived in `eod/processed/<date>/`.

## What it handles automatically
* Routes every row by tracking number (`1Z…` = UPS, digits = FedEx; the Task column must agree or it is an error).
* Different column layouts per agent (header-based), blank formatted rows (10,000-row tails), and files where
  Date/Name/Task are typed only on the first row (filled down).
* Agent names normalized to the master's spelling (`Destiny` → `Destiny Grace Santillan`). Unknown name = error.
* Typos in Disposition normalized (`PO Closed` → `Closed PO`, `Others` → `Other`) and reported.
* Rows dated differently from the rest of the batch (e.g. a file dated 02-Dec inside the 04-Dec report) are
  corrected to the report date and listed in a warning; untick the box to keep them.
* Re-uploading the same file never double-counts (key = date + tracking number; Quotes: date + agent + task + OE).
* Month / Week labels match the masters (Week 1 = Mon–Fri week holding the month's first weekday).
* Errors (unknown agent, no Tracking Status, bad date, UPS/FedEx conflict) stop the update; nothing is written.
* Ship To is always written to column Q; if an agent typed it under "Images" it is moved.

## Still manual
New month: duplicate last month's tab and the Weekly / Daily blocks (not automated yet).

## Local test
```
pip install -r requirements.txt
python process_eod_cli.py --dry-run
streamlit run app.py
```
