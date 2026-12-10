# UPS & FedEx Tracking – EOD → Masters

Agents send their UPS / FedEx EOD files → upload **all of them together** in the Streamlit app → each row is routed
by its tracking number to the **UPS Tracking** or **FedEx Tracking** tab of the right master. Daily / Weekly / Month
tabs recalculate from those tabs when the file is opened in Excel.

## Files
```
app.py              Streamlit app
tracking.py         reads EOD files, routes UPS/FedEx, fixes names/dates, duplicate check
master_writer.py    column layout of the tracking sheets
xlsx_append.py      writes rows into the sheet XML (works on 40 MB sheets, keeps formatting)
common.py           week-of-month / month label helpers
github_store.py     read/write a repo through the GitHub API
process_eod_cli.py  same logic for GitHub Actions (drop files in eod/incoming/)
config.py           agents, statuses, dispositions  <- edit when the team changes
data_repo_template/ contents for the separate private DATA repo (masters + weekly history squash)
```

## Setup (once)
1. **Code repo** (private): push this folder *except* `data_repo_template/`. Deploy `app.py` on share.streamlit.io.
2. **Data repo** (private, e.g. `tracking-data`): copy `data_repo_template/` into it and add
   `master/UPS_Tracking_Master.xlsx` and `master/FedEx_Tracking_Master.xlsx`.
   Why separate: each daily update adds ~15 MB; the weekly squash workflow keeps that repo small.
3. Fine-grained token → **data repo only** → *Contents: Read and write*.
4. Streamlit → Settings → Secrets → paste `.streamlit/secrets.toml.example` filled in.

## Daily use
Drop all UPS and FedEx EOD files → check preview (per-agent counts, warnings) → **Update masters**.
Masters are committed to the data repo; the agents' files are archived in `eod/processed/<date>/`.

## Handled automatically
* Row routing: `1Z…` = UPS, digits = FedEx (the Task column must agree, otherwise error).
* Different column layouts per agent, blank formatted rows, Date/Name/Task typed only on the first row.
* Names mapped to each master's spelling (`Destiny` → `Destiny Grace Santillan`); unknown name = error
  (add the person in `config.py`).
* Disposition typos normalized (`PO Closed` → `Closed PO`, `Others` → `Other`) and reported.
* Rows dated differently from the rest of the batch are corrected to the report date and listed as a warning
  (untick the box to keep them).
* Re-uploading a file never double-counts (date + tracking number).
* Ship To always goes to column Q (moved there if typed under "Images"); Manifest Date gets a real date format.
* Errors (unknown agent, no Tracking Status, bad date, UPS/FedEx conflict) stop the update; nothing is written.

## Still manual
New month: duplicate last month's tab and the Weekly / Daily blocks.

## Local test
```
pip install -r requirements.txt
python process_eod_cli.py --dry-run
streamlit run app.py
```
