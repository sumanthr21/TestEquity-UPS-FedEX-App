"""UPS / FedEx tracking EOD files -> rows for the matching master."""
from __future__ import annotations

import io
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime

from openpyxl import load_workbook

import config
from common import match, month_label, norm, week_of_month

UPS_RE = re.compile(r"^1Z[0-9A-Z]{16}$")


@dataclass
class TrackRow:
    carrier: str
    date: date
    name: str
    tracking: str
    ref: str | None
    tstatus: str
    disp: str | None
    comments: str | None
    status: str | None
    sched: object
    shipper: str | None
    service: str | None
    manifest: object
    images: str | None
    shipto: str | None
    questions: str | None
    source: str
    line: int
    date_fixed_from: date | None = None

    @property
    def key(self):
        return (self.date, self.tracking)

    @property
    def month_label(self):
        return month_label(self.date)

    @property
    def week_label(self):
        return f"Week {week_of_month(self.date)}"


@dataclass
class TrackingReport:
    new_rows: dict = field(default_factory=dict)      # carrier -> [TrackRow]
    duplicates: dict = field(default_factory=dict)    # carrier -> [TrackRow]
    errors: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    report_date: date | None = None
    dates_fixed: int = 0


# ------------------------------------------------------------------ parsing
def _headers(cells) -> dict:
    found = {}
    for i, v in enumerate(cells):
        t = norm(v).casefold()
        for k, aliases in config.TRACKING_HEADERS.items():
            if t in aliases and k not in found:
                found[k] = i
    return found


def _to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y", "%d-%b-%Y", "%m/%d/%y"):
            try:
                return datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def _clean(v):
    """Text as typed; dates stay dates; numbers become text unless they are Excel date serials."""
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return v
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = norm(v) if isinstance(v, str) else v
    return t if t != "" else None


def _tracking(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", "", str(v)) if v is not None else ""


def detect_carrier(trk: str, task: str) -> str | None:
    by_number = "ups" if UPS_RE.match(trk.upper()) else ("fedex" if trk.isdigit() else None)
    t = (task or "").casefold()
    by_task = "ups" if "ups" in t else ("fedex" if "fedex" in t else None)
    if by_number and by_task and by_number != by_task:
        return "conflict"
    return by_number or by_task


def parse_file(file_obj, filename: str):
    """-> (rows, errors, warnings). Blank formatted rows are ignored; Date/Name/Task are filled down."""
    rows, errors, warns = [], [], []
    data = file_obj.read() if hasattr(file_obj, "read") else open(file_obj, "rb").read()
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)

    ws, cols, hdr_row = None, {}, None
    for sh in wb.worksheets:
        for r_idx, r in enumerate(sh.iter_rows(min_row=1, max_row=5, values_only=True), start=1):
            m = _headers(r)
            if {"tracking", "name", "tstatus"} <= m.keys():
                ws, cols, hdr_row = sh, m, r_idx
                break
        if ws:
            break
    if ws is None:
        return [], [f"{filename}: no sheet with Tracking Number / Name / Tracking Status headers"], []

    cur = {"date": None, "name": None, "task": None}
    blank_run = 0
    for r_idx, r in enumerate(ws.iter_rows(min_row=hdr_row + 1, values_only=True), start=hdr_row + 1):
        get = lambda k: r[cols[k]] if k in cols and cols[k] < len(r) else None
        trk = _tracking(get("tracking"))
        if not trk:
            blank_run += 1
            if blank_run > 200:       # formatted-but-empty tail (some files have 10,000 empty rows)
                break
            if any(get(k) not in (None, "") for k in ("tstatus", "status", "shipper", "ref")):
                warns.append(f"{filename} row {r_idx}: has data but no tracking number - ignored")
            continue
        blank_run = 0
        for k in ("date", "name", "task"):
            if get(k) not in (None, ""):
                cur[k] = get(k)
        where = f"{filename} row {r_idx}"

        d = _to_date(cur["date"])
        if d is None:
            errors.append(f"{where}: missing/invalid date {cur['date']!r}")
            continue

        carrier = detect_carrier(trk, norm(cur["task"]))
        if carrier in (None, "conflict"):
            errors.append(f"{where}: cannot tell UPS from FedEx (tracking {trk!r}, task {cur['task']!r})")
            continue
        if carrier == "ups" and not UPS_RE.match(trk.upper()):
            warns.append(f"{where}: UPS tracking number {trk!r} has an unusual format")
        if carrier == "fedex" and not (10 <= len(trk) <= 15):
            warns.append(f"{where}: FedEx tracking number {trk!r} has an unusual length")

        raw_name = norm(cur["name"]).casefold()
        name = next((canon for canon, alts in config.TRACKING_AGENTS[carrier].items()
                     if raw_name == canon.casefold() or raw_name in alts), None)
        if not name:
            errors.append(f"{where}: unknown agent {cur['name']!r} - add to TRACKING_AGENTS in config.py")
            continue

        ts_raw = norm(get("tstatus"))
        if not ts_raw:
            errors.append(f"{where}: missing Tracking Status")
            continue
        tstatus = match(ts_raw, config.TRACKING_STATUSES) or ts_raw
        if tstatus not in config.TRACKING_STATUSES:
            warns.append(f"{where}: new Tracking Status {ts_raw!r} (written as typed)")
        disp_raw = norm(get("disp")) or None
        disp = (match(disp_raw, config.DISPOSITIONS) or disp_raw) if disp_raw else None
        if disp and disp.casefold() in config.DISPOSITION_ALIASES:
            fixed = config.DISPOSITION_ALIASES[disp.casefold()]
            warns.append(f"{where}: Disposition {disp_raw!r} normalized to {fixed!r}")
            disp = fixed
        if disp and disp not in config.DISPOSITIONS:
            warns.append(f"{where}: new Disposition {disp_raw!r} (written as typed)")
        if tstatus == "Skip" and not disp:
            warns.append(f"{where}: Skip without a Disposition")

        # Ship To lives in column Q of the masters. Some agents type it under 'Images' -> move it.
        shipto, images = _clean(get("shipto")), _clean(get("images"))
        if shipto is None and images is not None:
            shipto, images = images, None

        rows.append(TrackRow(
            carrier, d, name, trk, _clean(get("ref")) if not isinstance(_clean(get("ref")), (int, float)) else str(_clean(get("ref"))),
            tstatus, disp, _clean(get("comments")), _clean(get("status")), _clean(get("sched")),
            _clean(get("shipper")), _clean(get("service")), _clean(get("manifest")), images, shipto,
            _clean(get("questions")), filename, r_idx))
    return rows, errors, warns


# ------------------------------------------------------------------ master comparison
def existing_keys(master_bytes: bytes, carrier: str) -> Counter:
    wb = load_workbook(io.BytesIO(master_bytes), read_only=True, data_only=True)
    ws = wb[config.TRACKING[carrier]["sheet"]]
    keys = Counter()
    for r in ws.iter_rows(min_row=2, min_col=2, max_col=6, values_only=True):
        d, trk = r[0], r[4]
        if isinstance(d, datetime):
            d = d.date()
        if d and trk is not None:
            keys[(d, _tracking(trk))] += 1
    return keys


def modal_date(rows) -> date | None:
    c = Counter(r.date for r in rows)
    return c.most_common(1)[0][0] if c else None


def build_report(files, masters: dict, report_date: date | None = None, fix_dates: bool = True,
                 keys_loader=None) -> TrackingReport:
    """files: [(filename, file_obj_or_path)];  masters: {'ups': bytes, 'fedex': bytes} (only those needed)."""
    rep = TrackingReport()
    parsed = []
    for name, f in files:
        rows, errs, warns = parse_file(f, name)
        parsed += rows
        rep.errors += errs
        rep.warnings += warns

    rep.report_date = report_date or modal_date(parsed)
    if rep.report_date:
        odd = [r for r in parsed if r.date != rep.report_date]
        if odd:
            by_file = Counter((r.source, r.date) for r in odd)
            for (src, d), n in by_file.items():
                rep.warnings.append(
                    f"{src}: {n} row(s) dated {d:%d-%b-%Y} but the report date is {rep.report_date:%d-%b-%Y}"
                    + (" - corrected to the report date" if fix_dates else " - kept as is"))
            if fix_dates:
                for r in odd:
                    r.date_fixed_from, r.date = r.date, rep.report_date
                rep.dates_fixed = len(odd)

    loader = keys_loader or existing_keys
    have_cache, seen = {}, Counter()
    for row in parsed:
        c = row.carrier
        if c not in masters or masters[c] is None:
            msg = f"{config.TRACKING[c]['label']} master not loaded - cannot process {row.source}"
            if msg not in rep.errors:
                rep.errors.append(msg)
            continue
        if c not in have_cache:
            have_cache[c] = loader(masters[c], c)
        k = (c,) + row.key
        seen[k] += 1
        if have_cache[c][row.key] >= seen[k]:
            rep.duplicates.setdefault(c, []).append(row)
        else:
            rep.new_rows.setdefault(c, []).append(row)
            if seen[k] > 1:
                rep.warnings.append(f"{row.source} row {row.line}: tracking {row.tracking} appears more than once on {row.date:%d-%b-%Y}")
    return rep
