#!/usr/bin/env python3
"""Turn the RSMS event export (.xlsx from RSET IT) into export_events.json.

Usage: python3 import_export.py path/to/rsmsexport.xlsx
Keeps only: event id (EID), start/end date, title, event type, organiser, level.
Staff names ("Added By"), write-ups and descriptions are left out on purpose.
"""
import json, re, sys
from datetime import datetime
from pathlib import Path
from xlsx_reader import read

HERE = Path(__file__).resolve().parent


def parse_dates(s):
    parts = [p.strip() for p in (s or "").split(" - ")]
    ds = []
    for p in parts:
        try:
            ds.append(datetime.strptime(p, "%d-%b-%Y").date())
        except ValueError:
            pass
    if not ds:
        return None, None
    return ds[0], ds[-1] if len(ds) > 1 else ds[0]


def main(path):
    sheet = next(iter(read(path).values()))
    head = sheet[0]
    col = {v.strip(): k for k, v in head.items() if v}
    out, skipped = {}, 0
    for r in sheet[1:]:
        if not (r.get(col["Sl No."]) or "").strip().isdigit():
            continue
        start, end = parse_dates(r.get(col["Date"]))
        m = re.search(r"EID=([0-9A-Fa-f]+)", r.get(col["URL"]) or "")
        if not start or not m:
            skipped += 1
            continue
        eid = m.group(1)
        g = lambda name: " ".join((r.get(col[name]) or "").split())
        out[eid] = {"id": eid, "date": start.isoformat(), "end": end.isoformat(), "title": g("Title"),
                    "type": g("Event Type"), "organiser": g("Organiser"), "level": g("Event Level")}
    (HERE / "export_events.json").write_text(json.dumps(out, ensure_ascii=False, indent=0, sort_keys=True))
    ds = sorted(e["date"] for e in out.values())
    print(f"{len(out)} events imported ({ds[0]} to {ds[-1]}), {skipped} rows skipped")


if __name__ == "__main__":
    main(sys.argv[1])
