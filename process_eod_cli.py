"""Run by GitHub Actions (or locally): merge EOD files waiting in eod/incoming/ into the masters.

    python process_eod_cli.py            # normal run
    python process_eod_cli.py --dry-run  # only print what would happen
    python process_eod_cli.py --keep-dates   # tracking: do not correct rows whose date differs from the report date
"""
from __future__ import annotations

import argparse
import shutil
import sys
from datetime import date
from pathlib import Path

import config
import eod_processor
import tracking
from master_writer import append_quotes, append_tracking


def _files(folder):
    return sorted(p for p in Path(folder).glob("*.xlsx") if not p.name.startswith("~$"))


def _archive(paths):
    done = Path(config.PROCESSED_DIR) / date.today().isoformat()
    done.mkdir(parents=True, exist_ok=True)
    for p in paths:
        shutil.move(str(p), done / p.name)


def run_quotes(dry):
    files = _files(config.INCOMING_QUOTES_DIR)
    if not files:
        return 0
    master = Path(config.MASTER_PATH)
    mb = master.read_bytes()
    rep = eod_processor.build_report([(p.name, str(p)) for p in files], mb)
    print(f"[quotes] files {len(files)} | new {len(rep.new_rows)} | already in master {len(rep.duplicates)}")
    for w in rep.warnings: print("  WARNING:", w)
    for e in rep.errors:   print("  ERROR:  ", e)
    if rep.errors:
        return 1
    if not dry:
        if rep.new_rows:
            master.write_bytes(append_quotes(mb, rep.new_rows))
        _archive(files)
    return 0


def run_tracking(dry, fix_dates):
    files = _files(config.INCOMING_TRACKING_DIR)
    if not files:
        return 0
    masters = {c: Path(cfg["master_path"]).read_bytes() for c, cfg in config.TRACKING.items()
               if Path(cfg["master_path"]).exists()}
    rep = tracking.build_report([(p.name, str(p)) for p in files], masters, fix_dates=fix_dates)
    print(f"[tracking] files {len(files)} | report date {rep.report_date}")
    for c in config.TRACKING:
        print(f"  {config.TRACKING[c]['label']}: new {len(rep.new_rows.get(c, []))} | "
              f"already in master {len(rep.duplicates.get(c, []))}")
    for w in rep.warnings: print("  WARNING:", w)
    for e in rep.errors:   print("  ERROR:  ", e)
    if rep.errors:
        return 1
    if not dry:
        for c, rows in rep.new_rows.items():
            Path(config.TRACKING[c]["master_path"]).write_bytes(append_tracking(masters[c], c, rows))
        _archive(files)
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--keep-dates", action="store_true")
    a = ap.parse_args()
    rc = run_quotes(a.dry_run) | run_tracking(a.dry_run, not a.keep_dates)
    if rc:
        print("Errors found - fix the file(s) and push again. Nothing was written for the failing report.")
    return rc


if __name__ == "__main__":
    sys.exit(main())
