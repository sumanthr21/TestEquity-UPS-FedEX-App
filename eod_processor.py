"""QUOTES report: read agent EOD workbooks, validate them and compare against the master."""
from __future__ import annotations

import io
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime

from openpyxl import load_workbook

import config
from common import match as _match, month_label, norm as _norm, week_of_month


@dataclass
class EodRow:
    date: date
    agent: str
    task: str
    oe: int | str
    result: str
    comment: str
    source: str  # file name
    line: int    # row number in the agent file

    @property
    def key(self):
        return (self.date, self.agent, self.task, str(self.oe))

    # ---- values written to the Quote sheet --------------------------------
    @property
    def month_label(self) -> str:          # Dec'26
        return month_label(self.date)

    @property
    def week_label(self) -> str:
        return f"Week {week_of_month(self.date)}"


@dataclass
class Report:
    new_rows: list[EodRow] = field(default_factory=list)
    duplicates: list[EodRow] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def _map_headers(header_cells) -> dict[str, int]:
    found = {}
    for idx, v in enumerate(header_cells):
        t = _norm(v).casefold()
        for field_name, aliases in config.HEADER_ALIASES.items():
            if t in aliases and field_name not in found:
                found[field_name] = idx
    return found


def parse_eod(file_obj, filename: str) -> tuple[list[EodRow], list[str], list[str]]:
    """Return (rows, errors, warnings) for one agent file."""
    rows, errors, warnings = [], [], []
    data = file_obj.read() if hasattr(file_obj, "read") else open(file_obj, "rb").read()
    wb = load_workbook(io.BytesIO(data), data_only=True)
    ws = wb.worksheets[0]

    header_row, cols = None, {}
    for r_idx, r in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
        m = _map_headers(r)
        if {"date", "name", "oe", "result"} <= m.keys():
            header_row, cols = r_idx, m
            break
    if header_row is None:
        return [], [f"{filename}: header row not found (need Date, Name, OE No., Result)"], []

    for r_idx, r in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1):
        get = lambda k: r[cols[k]] if k in cols and cols[k] < len(r) else None
        if all(v in (None, "") for v in (get("date"), get("name"), get("oe"), get("result"))):
            continue  # blank line
        where = f"{filename} row {r_idx}"

        d = get("date")
        if isinstance(d, datetime):
            d = d.date()
        if not isinstance(d, date):
            errors.append(f"{where}: invalid date {d!r}")
            continue

        name = _match(_norm(get("name")), config.AGENTS)
        if not name:
            errors.append(f"{where}: unknown agent {get('name')!r} (allowed: {', '.join(config.AGENTS)})")
            continue

        task_raw = _norm(get("task")) or config.TASKS[0]
        task = _match(task_raw, config.TASKS)
        if not task:
            errors.append(f"{where}: unknown task {task_raw!r} (allowed: {', '.join(config.TASKS)})")
            continue

        oe = get("oe")
        if isinstance(oe, float) and oe.is_integer():
            oe = int(oe)
        if isinstance(oe, str):
            oe = oe.strip()
            oe = int(oe) if oe.isdigit() else oe
        if oe in (None, ""):
            errors.append(f"{where}: missing OE number")
            continue

        res_raw = _norm(get("result"))
        if not res_raw:
            errors.append(f"{where}: missing result")
            continue
        result = _match(res_raw, config.RESULTS) or res_raw
        if result not in config.RESULTS:
            warnings.append(f"{where}: new result label {res_raw!r} (not in config.RESULTS) - written as typed")

        rows.append(EodRow(d, name, task, oe, result, _norm(get("comment")), filename, r_idx))
    return rows, errors, warnings


def existing_keys(master_bytes: bytes) -> Counter:
    """Count (date, agent, task, OE) combinations already in master Quote sheet."""
    wb = load_workbook(io.BytesIO(master_bytes), read_only=True, data_only=True)
    ws = wb[config.QUOTE_SHEET]
    keys = Counter()
    for r in ws.iter_rows(min_row=2, max_col=11, values_only=True):
        d, agent, task, oe = r[2], r[4], r[5] or r[9], r[10]
        if isinstance(d, datetime):
            d = d.date()
        if d and agent and oe is not None:
            keys[(d, agent, task, str(int(oe) if isinstance(oe, float) else oe))] += 1
    return keys


def build_report(files: list[tuple[str, object]], master_bytes: bytes) -> Report:
    """files = [(filename, file_obj_or_path), ...]"""
    rep = Report()
    parsed: list[EodRow] = []
    for name, f in files:
        rows, errs, warns = parse_eod(f, name)
        parsed += rows
        rep.errors += errs
        rep.warnings += warns

    have = existing_keys(master_bytes)
    seen_in_batch = Counter()
    for row in parsed:
        seen_in_batch[row.key] += 1
        if seen_in_batch[row.key] > 1 and seen_in_batch[row.key] > have[row.key]:
            rep.warnings.append(f"{row.source} row {row.line}: OE {row.oe} appears more than once for {row.agent} on {row.date}")
        if have[row.key] >= seen_in_batch[row.key]:
            rep.duplicates.append(row)      # already in master -> skip
        else:
            rep.new_rows.append(row)
    return rep
