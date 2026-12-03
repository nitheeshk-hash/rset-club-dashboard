#!/usr/bin/env python3
"""Collect RSET events (Events @ RSET widget) from START_DATE onwards.

Usage:
  python3 scrape.py          # quick daily run: last 30 days + next 90 days
  python3 scrape.py --full   # walk back all the way to START_DATE
Writes events.json (all events, raw cache) and data.json (club events only,
used by the dashboard).
"""
import html, json, re, sys, time, urllib.request
from datetime import date, datetime, timezone, timedelta
from pathlib import Path

START_DATE = date(2026, 6, 1)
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
    "BIS Students Chapter": ["BIS Student Chapter", "BIS Standards Club"],
    "Bureau of Indian Standards (BIS)": ["Bureau of Indian Standards"],
    "CSI": ["Computer Society of India"],
    "CyberBlitz": ["Cyber Blitz"],
    "Dance Club": [],
    "Debate Club": [],
    "Electronauts": [],
    "Eluxtra": [],
    "Film Club": [],
    "GenSys": [],
    "Hack Club": [],
    "ICI RSET Student Chapter": ["ICI Student Chapter", "Indian Concrete Institute", "ICI"],
    "IEDC & IIC": ["IEDC", "IIC", "Innovation and Entrepreneurship Development Centre",
                   "Institutions Innovation Council", "Institution's Innovation Council"],
    "IEEE": ["IEEE SB", "IEEE Student Branch"],
    "IEEE Computer Society": ["IEEE CS"],
    "IEEE CSKS": [],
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
    "Music Club": [],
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
    "Universal Human Values (UHV) Cell": ["UHV", "Universal Human Values"],
    "Unnat Bharat Abhiyan Club": ["Unnat Bharat Abhiyan", "UBA"],
}


def norm(s):
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


# Longest spellings first so "IEEE WIE" wins over "IEEE", "IIW India Cochin" over "IIW"
_ALIASES = sorted(((norm(a), c) for c, al in CLUBS.items() for a in [c] + al),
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
    return found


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
    return {"organiser": org, "date_text": raw_date, "venue": field("Venue"),
            "level": field("Level"), "sdgs": sdgs}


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


def main():
    full = "--full" in sys.argv
    cache_file = HERE / "events.json"
    cache = json.loads(cache_file.read_text()) if cache_file.exists() else {}
    today = datetime.now(IST).date()

    # Walk day by day. The site jumps to the nearest earlier day that has events,
    # so stop when we pass START_DATE (or the quick-window limit).
    stop_at = START_DATE if full or not cache else max(START_DATE, today - timedelta(days=30))
    offsets = list(range(1, 91)) + [0] + [-i for i in range(1, 400)]
    seen_days = set()
    for off in offsets:
        page = get(BASE.format(off))
        day, items = parse_day(page)
        if day is None:
            continue
        if off < 0 and day < stop_at:
            break
        if day in seen_days:
            continue
        seen_days.add(day)
        for eid, title, short_org in items:
            ev = cache.get(eid, {})
            ev.update({"id": eid, "title": title, "listed_org": short_org, "listed_day": day.isoformat()})
            cache[eid] = ev
        time.sleep(0.2)

    # Fetch detail pages we don't have yet (and refresh upcoming ones)
    for eid, ev in cache.items():
        if "organiser" in ev and ev["listed_day"] < today.isoformat():
            continue
        try:
            ev.update(parse_detail(get(DETAIL.format(eid))))
        except Exception as e:
            print("detail failed", eid, e)
        time.sleep(0.2)

    cache_file.write_text(json.dumps(cache, indent=1, ensure_ascii=False))

    out = []
    for ev in cache.values():
        d = parse_date(ev.get("date_text", "")) or date.fromisoformat(ev["listed_day"])
        if d < START_DATE:
            continue
        clubs = match_clubs(ev.get("organiser", "") + " | " + ev["listed_org"])
        if not clubs:
            continue
        out.append({"id": ev["id"], "title": ev["title"], "date": d.isoformat(),
                    "clubs": clubs, "organiser": ev.get("organiser") or ev["listed_org"],
                    "venue": ev.get("venue", ""), "level": ev.get("level", ""),
                    "sdgs": ev.get("sdgs", []), "url": DETAIL.format(ev["id"])})
    out.sort(key=lambda e: e["date"])
    data = {"updated": datetime.now(IST).strftime("%d %b %Y, %I:%M %p IST"),
            "start": START_DATE.isoformat(), "clubs": list(CLUBS), "events": out}
    (HERE / "data.json").write_text(json.dumps(data, indent=1, ensure_ascii=False))
    # Dashboard files: one row per (event, club), plus the club list
    rows = [{"event_id": e["id"], "date": e["date"], "title": e["title"], "club": c,
             "organiser": e["organiser"], "venue": e["venue"], "level": e["level"], "url": e["url"]}
            for e in out for c in e["clubs"]]
    meta = [{"label": "Collected", "value": data["updated"]},
            {"label": "Source", "value": "https://www.rajagiritech.ac.in/Home/index.asp (Events @ RSET)"},
            {"label": "Window", "value": f"{START_DATE.isoformat()} onwards"},
            {"label": "Collector", "value": "scrape.py in ~/rset-club-dashboard"}]
    (HERE / "dash_events.json").write_text(json.dumps({"rows": rows, "meta": meta}, ensure_ascii=False))
    (HERE / "clubs.json").write_text(json.dumps([{"club": c} for c in CLUBS], ensure_ascii=False))
    unmatched = sorted({ev.get("organiser") or ev["listed_org"] for ev in cache.values()
                        if not match_clubs(ev.get("organiser", "") + " | " + ev["listed_org"])})
    (HERE / "unmatched_organisers.txt").write_text("\n".join(unmatched))
    print(f"{len(cache)} events total, {len(out)} club events since {START_DATE}")


if __name__ == "__main__":
    main()
