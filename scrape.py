#!/usr/bin/env python3
"""Collect RSET events (Events @ RSET widget) from START_DATE onwards.

Usage:
  python3 scrape.py            # daily: last 45 days + all upcoming
  python3 scrape.py --weekly   # last 400 days + upcoming
  python3 scrape.py --full     # everything back to START_DATE
Writes events.json (all events, raw cache) and data.json (club events only,
used by the dashboard).
"""
import html, json, re, sys, time, urllib.request
from datetime import date, datetime, timezone, timedelta
from pathlib import Path

START_DATE = date(2023, 7, 1)  # RSET IT export (RSMS) starts in academic year 2023-24
BASE = "https://www.rajagiritech.ac.in/Home/index.asp?offset={}"
DETAIL = "https://www.rajagiritech.ac.in/home/newsevents/Event.asp?EID={}"
HERE = Path(__file__).resolve().parent
UA = {"User-Agent": "Mozilla/5.0 (RSET club dashboard)", "X-Requested-With": "XMLHttpRequest"}
IST = timezone(timedelta(hours=5, minutes=30))

# Official club list -> extra spellings seen on the website
CLUBS = {
    "ACM Student Chapter": ["ACM"],
    "Apptronics": [],
    "Articon": [],
    "ASME": [],
    "Astronomy Club": [],
    "BIS Students Chapter": ["BIS Student Chapter", "BIS Standards Club", "BIS Circuit branches", "BIS Circuit branch"],
    "Bureau of Indian Standards (BIS)": ["Bureau of Indian Standards"],
    "CSI": ["Computer Society of India"],
    "CyberBlitz": ["Cyber Blitz"],
    "Dance Club": ["Pravaaha", "Pravaha"],
    "Debate Club": [],
    "Electronauts": [],
    "Eluxtra": [],
    "Film Society": ["Film Club"],
    "GenSys": [],
    "Hack Club": [],
    "ICI RSET Student Chapter": ["ICI Student Chapter", "Indian Concrete Institute", "ICI"],
    "IEDC & IIC": ["IEDC", "IIC", "Innovation and Entrepreneurship Development Centre",
                   "Institutions Innovation Council", "Institution's Innovation Council"],
    "IEEE": ["IEEE SB", "IEEE Student Branch"],
    "IEEE Computer Society": ["IEEE CS"],
    "IEEE PES": ["IEEE Power & Energy Society", "IEEE Power and Energy Society"],
    "IEEE SPS": ["IEEE Signal Processing Society"],
    "IEEE WIE": ["IEEE Women in Engineering"],
    "IEI": ["Institution of Engineers"],
    "IETE": [],
    "IIW": [],
    "IIW India Cochin Branch": ["IIW Cochin"],
    "IMA": [],
    "ISTE": [],
    "i-Trax": ["iTrax", "i Trax"],
    "Jesus Youth RSET": ["Jesus Youth"],
    "Kerala Management Association": ["KMA"],
    "Literary Forum": ["Literary Club"],
    "Mathematics Club": ["Maths Club", "Math Club"],
    "Music Club": ["Malhar"],
    "Nature Club": [],
    "NCC": ["National Cadet Corps"],
    "NDLI Club": ["NDLI"],
    "Nirmana": [],
    "NSS": ["National Service Scheme"],
    "Physical Education & Sports Club": ["Physical Education", "Sports Club"],
    "Quiz Club": [],
    "Rajagiri ORBIIT": ["ORBIIT"],
    "Real Mechanica": [],
    "SAE": ["SAE India", "SAEINDIA"],
    "SOUL": [],
    "Unnat Bharat Abhiyan Club": ["Unnat Bharat Abhiyan", "UBA"],
    # Added from Status_Club_Cells_FRSET (TinkerHub left out on request)
    "Arts Club": [],
    "RSET Choir": ["Choir"],
    "Speakers Forum": ["Speakers' Forum", "Speaker's Forum", "Speakers Club"],
    "Media Club": [],
    "IEEE RAS": ["IEEE Robotics and Automation Society", "IEEE Robotics & Automation Society", "Robotics and Automation Society", "Robotics & Automation Society"],
    "IEEE IAS": ["IEEE Industry Applications Society", "Industry Applications Society"],
    "ISA": ["International Society of Automation"],
    "ISHRAE": [],
}

# Type of each body, from Status_Club_Cells_FRSET (bodies not in that file are placed by best fit)
CATEGORY = {}
for _c in ["NSS", "NCC", "Arts Club", "Music Club", "RSET Choir", "Literary Forum", "Debate Club", "Speakers Forum",
           "Media Club", "Film Society", "Mathematics Club", "Quiz Club", "Nature Club", "Physical Education & Sports Club",
           "Astronomy Club", "Hack Club", "NDLI Club", "Dance Club", "Unnat Bharat Abhiyan Club",
           "Jesus Youth RSET", "SOUL"]:
    CATEGORY[_c] = "Clubs & Cells"
for _c in ["ASME", "CSI", "ACM Student Chapter", "ICI RSET Student Chapter", "IEEE RAS", "IEEE Computer Society", "IEEE SPS",
           "IEEE IAS", "IEEE PES", "IEEE", "IEEE WIE", "IEI", "IETE", "IIW", "ISA", "ISTE", "SAE", "ISHRAE",
           "Kerala Management Association", "BIS Students Chapter", "IIW India Cochin Branch",
           "Bureau of Indian Standards (BIS)", "IMA"]:
    CATEGORY[_c] = "Professional Bodies"
for _c in ["IEDC & IIC", "Rajagiri ORBIIT"]:
    CATEGORY[_c] = "Student Support Resources"
for _c in ["Apptronics", "Articon", "CyberBlitz", "Electronauts", "Eluxtra", "i-Trax", "Nirmana", "Real Mechanica", "GenSys"]:
    CATEGORY[_c] = "Branch Associations"


def norm(s):
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


# Clubs added or hidden in the Club Mailer (names.py writes extra_clubs.json from the published names tab)
_EXTRA = HERE / "extra_clubs.json"
_HIDDEN = {}  # removed clubs keep their names here, so their events are not counted for a parent body (IEEE WIE -> IEEE)
if _EXTRA.exists():
    try:
        _x = json.loads(_EXTRA.read_text())
        for _c in _x.get("add", []):
            _n = str(_c.get("name", "")).strip()[:80]
            if len(_n) < 2:
                continue
            CLUBS[_n] = list(dict.fromkeys(CLUBS.get(_n, []) + [str(a).strip() for a in _c.get("aliases", []) if len(str(a).strip()) >= 3]))
            if _c.get("category") in ("Clubs & Cells", "Professional Bodies", "Student Support Resources", "Branch Associations"):
                CATEGORY[_n] = _c["category"]
        for _h in _x.get("hide", []):
            if _h in CLUBS:
                _HIDDEN[_h] = CLUBS.pop(_h)
    except Exception as _e:
        print("extra_clubs.json ignored:", _e)

# Longest spellings first so "IEEE WIE" wins over "IEEE", "IIW India Cochin" over "IIW"
_ALIASES = sorted(((norm(a), c) for c, al in {**CLUBS, **_HIDDEN}.items() for a in [c] + al),
                  key=lambda x: -len(x[0]))


def match_clubs(text):
    """Return the official club names mentioned in an organiser string."""
    t = " " + norm(text) + " "
    found = []
    for alias, club in _ALIASES:
        if f" {alias} " in t and club not in found:
            # drop a shorter parent if a more specific one already matched
            t = t.replace(f" {alias} ", " ")
            found.append(club)
    # A named IEEE society/affinity group takes the event; don't also count the IEEE branch
    if "IEEE" in found and any(c.startswith("IEEE ") for c in found):
        found.remove("IEEE")
    return [c for c in found if c not in _HIDDEN]


def get(url, tries=3):
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers=UA)
            with urllib.request.urlopen(req, timeout=30) as r:
                return r.read().decode("utf-8", "replace")
        except Exception:
            if i == tries - 1:
                raise
            time.sleep(2)


def clean(s):
    return html.unescape(re.sub(r"<[^>]+>", " ", s)).replace("\xa0", " ").strip()


def parse_day(page):
    m = re.search(r'class="date-main">(.*?)<br', page, re.S)
    day = datetime.strptime(" ".join(clean(m.group(1)).split()), "%d %b %Y").date() if m else None
    items = re.findall(r'Event\.asp\?EID=([0-9A-Fa-f]+)"[^>]*>(.*?)</a>\s*<span class="event-meta">(.*?)</span>',
                       page, re.S)
    return day, [(eid, clean(t), clean(o)) for eid, t, o in items]


def parse_detail(page):
    def field(label):
        m = re.search(label + r'</span>\s*<p>(.*?)</p>', page, re.S)
        return " ".join(clean(m.group(1)).split()) if m else ""
    org = re.search(r'class="org-info">(.*?)</div>', page, re.S)
    org = clean(org.group(1)).replace("Organized by", "", 1).strip() if org else ""
    raw_date = field("Date")
    sdgs = [clean(x) for x in re.findall(r"class='sdg-text'>(.*?)</span>", page)]

    def para(label):  # Description / Objective paragraphs (have style attributes)
        m = re.search(label + r'</span>\s*<p[^>]*>(.*?)</p>', page, re.S)
        return " ".join(clean(m.group(1)).split()) if m else ""
    # "_details" is used only for the SDG check below and is not saved
    return {"organiser": org, "date_text": raw_date, "venue": field("Venue"),
            "level": field("Level"), "sdgs": sdgs, "_details": para("Description") + " " + para("Objective")}


def parse_date(s):
    s = s.replace(" ", "")
    for fmt in ("%d%b%Y", "%d%B%Y"):
        try:
            return datetime.strptime(s[:9] if fmt == "%d%b%Y" else s, fmt).date()
        except ValueError:
            pass
    m = re.match(r"(\d{1,2})([A-Za-z]{3})[A-Za-z]*(\d{4})", s)
    if m:
        return datetime.strptime("".join(m.groups()), "%d%b%Y").date()
    return None


def nav_offset(page, title):
    m = re.search(r'loadEvents\((-?\d+)\)"\s*class="btn-nav"\s*title="' + title, page)
    return int(m.group(1)) if m else None


def main():
    mode = "full" if "--full" in sys.argv else "weekly" if "--weekly" in sys.argv else "daily"
    cache_file = HERE / "events.json"
    cache = json.loads(cache_file.read_text()) if cache_file.exists() else {}
    today = datetime.now(IST).date()
    if mode == "full" or not cache:
        stop_at = START_DATE
    else:
        stop_at = max(START_DATE, today - timedelta(days=400 if mode == "weekly" else 45))

    def take(day, items):
        for eid, title, short_org in items:
            ev = cache.get(eid, {})
            ev.update({"id": eid, "title": title, "listed_org": short_org, "listed_day": day.isoformat()})
            cache[eid] = ev

    # The site's Previous/Next buttons jump straight to the nearest day that has
    # events, so follow them instead of stepping one calendar day at a time.
    seen = set()
    offline = "--offline" in sys.argv  # rebuild outputs from saved data only; no website requests
    for title, first in (() if offline else (("Next Day", 1), ("Previous Day", 0))):
        off, steps = first, 0
        while off is not None and steps < (120 if title == "Next Day" else 3000):
            steps += 1
            page = get(BASE.format(off))
            day, items = parse_day(page)
            if day is None or day in seen and title == "Next Day":
                break
            if title == "Previous Day" and day < stop_at:
                break
            seen.add(day)
            take(day, items)
            nxt = nav_offset(page, title)
            if nxt is None or nxt == off:
                break
            off = nxt
            time.sleep(0.15)
    print(f"walked {len(seen)} event days back to {stop_at}", flush=True)

    export_file = HERE / "export_events.json"
    export = json.loads(export_file.read_text()) if export_file.exists() else {}

    # Fetch detail pages we don't have yet (and refresh upcoming ones). Past events that
    # are not in the RSMS export and have no SDG check yet are re-read a few per day.
    fetched, backfill = 0, 15
    for eid, ev in cache.items():
        if offline:
            continue
        if "organiser" in ev and ev["listed_day"] < today.isoformat():
            if "sdgc" in ev or eid in export or backfill <= 0:
                continue
            backfill -= 1
            time.sleep(1)
        try:
            ev.update(parse_detail(get(DETAIL.format(eid))))
        except Exception as e:
            print("detail failed", eid, e)
        fetched += 1
        if fetched % 200 == 0:
            cache_file.write_text(json.dumps(cache, ensure_ascii=False))
            print(f"details: {fetched}", flush=True)
        time.sleep(0.15)

    # SDG alignment check for events just read from the website (text is not kept)
    todo = [eid for eid, ev in cache.items() if "_details" in ev]
    if todo:
        import sdg_check
        verdicts = sdg_check.check_many([{"title": cache[e]["title"], "details": cache[e]["_details"],
                                          "organiser": cache[e].get("organiser", ""),
                                          "sdgs": sdg_check.parse_sdgs(cache[e].get("sdgs", []))} for e in todo])
        for eid, v in zip(todo, verdicts):
            cache[eid]["sdgc"] = v
            cache[eid].pop("_details")
        print(f"SDG check: {len(todo)} events")

    cache_file.write_text(json.dumps(cache, indent=0, ensure_ascii=False, sort_keys=True))

    # Merge: the RSET IT export (export_events.json) is the main record; the website
    # cache adds venues and fills in events newer than the export.
    from sdg_check import parse_sdgs

    def sdg_fields(x, c):
        # the website copy is read later than the export (upcoming events are re-read daily), so prefer it
        src = c if "sdgc" in c else x
        out = {}
        if "sdgc" in src:
            out["sdgs"] = parse_sdgs(src.get("sdgs", [])) if src is c else src.get("sdgs", [])
            out["sdgc"] = src["sdgc"]
        return out
    merged = {}
    for eid, x in export.items():
        c = cache.get(eid, {})
        merged[eid] = {"id": eid, "title": x["title"] or c.get("title", ""), "date": x["date"], "end": x.get("end", x["date"]),
                       "type": x.get("type", ""), "level": x.get("level") or c.get("level", ""), "venue": c.get("venue", ""),
                       "organiser": x["organiser"], "match": x["organiser"] + " | " + c.get("organiser", "") + " | " + c.get("listed_org", ""),
                       **sdg_fields(x, c)}
    for eid, ev in cache.items():
        if eid in merged:
            continue
        d = parse_date(ev.get("date_text", "")) or date.fromisoformat(ev["listed_day"])
        merged[eid] = {"id": eid, "title": ev["title"], "date": d.isoformat(), "end": d.isoformat(), "type": "",
                       "level": ev.get("level", ""), "venue": ev.get("venue", ""),
                       "organiser": ev.get("organiser") or ev["listed_org"],
                       "match": ev.get("organiser", "") + " | " + ev["listed_org"], **sdg_fields({}, ev)}
    out = []
    for ev in merged.values():
        if ev["date"] < START_DATE.isoformat():
            continue
        clubs = match_clubs(ev.pop("match"))
        if clubs:
            ev["clubs"] = clubs
            # lead organiser(s): bodies named before "in association with"; the rest took part in association
            lead_part = re.split(r"in association with|in collaboration with", ev.get("organiser") or "", flags=re.I)[0]
            lead = [c for c in match_clubs(lead_part) if c in clubs]
            if lead:
                ev["lead"] = lead
            out.append(ev)
    out.sort(key=lambda e: e["date"])
    # "added" = the day an event first appeared in the data (for the dashboard's "Newly listed this week").
    # Events already present before this was introduced carry no date.
    prev_file = HERE / "docs" / "data.json"
    try:
        prev = {e["id"]: e.get("added", "") for e in json.loads(prev_file.read_text()).get("events", [])}
    except Exception:
        prev = {}
    if len(prev) > 100:  # only when a previous full data file exists, so a fresh run does not mark everything new
        today_ist = datetime.now(IST).date().isoformat()
        for ev in out:
            if ev["id"] in prev:
                if prev[ev["id"]]:
                    ev["added"] = prev[ev["id"]]
            else:
                ev["added"] = today_ist
    data = {"updated": datetime.now(IST).strftime("%d %b %Y, %I:%M %p IST"),
            "start": START_DATE.isoformat(), "clubs": list(CLUBS),
            "categories": {c: CATEGORY.get(c, "Other") for c in CLUBS}, "events": out}
    (HERE / "data.json").write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")))
    # Dashboard files: one row per (event, club), plus the club list
    rows = [{"event_id": e["id"], "date": e["date"], "title": e["title"], "club": c,
             "organiser": e["organiser"], "venue": e["venue"], "level": e["level"], "url": DETAIL.format(e["id"])}
            for e in out for c in e["clubs"]]
    meta = [{"label": "Collected", "value": data["updated"]},
            {"label": "Source", "value": "https://www.rajagiritech.ac.in/Home/index.asp (Events @ RSET)"},
            {"label": "Window", "value": f"{START_DATE.isoformat()} onwards"},
            {"label": "Collector", "value": "scrape.py in ~/rset-club-dashboard"}]
    (HERE / "dash_events.json").write_text(json.dumps({"rows": rows, "meta": meta}, ensure_ascii=False))
    (HERE / "clubs.json").write_text(json.dumps([{"club": c} for c in CLUBS], ensure_ascii=False))
    unmatched = sorted({ev["organiser"] for ev in merged.values() if "clubs" not in ev})
    (HERE / "unmatched_organisers.txt").write_text("\n".join(unmatched))
    print(f"{len(cache)} events total, {len(out)} club events since {START_DATE}")


if __name__ == "__main__":
    main()
