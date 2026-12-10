"""Column layout of the UPS / FedEx Tracking sheets (A..R, D = hidden Location, left blank)."""
from __future__ import annotations

import config
from xlsx_append import append_rows


def append_tracking(master_bytes: bytes, carrier: str, rows) -> bytes:
    cfg = config.TRACKING[carrier]
    data = []
    for r in rows:
        # FedEx masters store tracking numbers as numbers, UPS (1Z...) as text
        trk = int(r.tracking) if (carrier == "fedex" and r.tracking.isdigit()) else r.tracking
        data.append({
            "A": r.month_label, "B": r.date, "C": r.week_label, "E": r.name, "F": trk, "G": r.ref,
            "H": r.tstatus, "I": r.disp, "J": r.comments, "K": r.status, "L": r.sched, "M": r.shipper,
            "N": r.service, "O": r.manifest, "P": r.images, "Q": r.shipto, "R": r.questions,
        })
    return append_rows(master_bytes, cfg["sheet"], data, "ABCEFGHIJKLMNOPQR",
                       date_style_from={"L": "L", "O": "L"})   # Manifest dates reuse the Scheduled-Delivery date style
