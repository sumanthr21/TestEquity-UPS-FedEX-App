"""Report-specific row layouts -> generic writer."""
from __future__ import annotations

import config
from xlsx_append import append_rows


def append_quotes(master_bytes: bytes, rows) -> bytes:
    """Quote sheet: A Year, B Month, C Date, D Week, E Agent, F Task, J Status(=task), K OE No., L Result, M:Q Comment."""
    data = []
    for r in rows:
        data.append({
            "A": r.date.year, "B": r.month_label, "C": r.date, "D": r.week_label, "E": r.agent, "F": r.task,
            "H": None, "I": None, "J": r.task,
            "K": r.oe, "L": r.result, "M": r.comment or None,
            "N": None, "O": None, "P": None, "Q": None,
        })
    return append_rows(master_bytes, config.QUOTE_SHEET, data, "ABCDEFGHIJKLMNOPQ",
                       style_alias={c: "M" for c in "NOPQ"}, merge_cols=("M", "Q"))


def append_tracking(master_bytes: bytes, carrier: str, rows) -> bytes:
    """UPS / FedEx Tracking sheet (columns A..R, D = hidden Location, left blank)."""
    cfg = config.TRACKING[carrier]
    data = []
    for r in rows:
        trk = int(r.tracking) if (carrier == "fedex" and r.tracking.isdigit()) else r.tracking
        data.append({
            "A": r.month_label, "B": r.date, "C": r.week_label, "E": r.name, "F": trk, "G": r.ref,
            "H": r.tstatus, "I": r.disp, "J": r.comments, "K": r.status, "L": r.sched, "M": r.shipper,
            "N": r.service, "O": r.manifest, "P": r.images, "Q": r.shipto, "R": r.questions,
        })
    return append_rows(master_bytes, cfg["sheet"], data, "ABCEFGHIJKLMNOPQR",
                       date_style_from={"L": "L", "O": "L"})   # dates in Manifest use the Scheduled-Delivery date style
