"""Fetch coordinator NAMES (never emails) from the published 'Public names' tab of the
Club Mailer's Google Sheet and write docs/coordinators.json for the public dashboard.
The published CSV URL is kept in names_source.txt. If it is missing or the fetch fails,
the existing file is left untouched."""
import csv, io, json, os, sys, urllib.request
from datetime import datetime, timezone, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, 'names_source.txt')
OUT = os.path.join(HERE, 'docs', 'coordinators.json')

def main():
    url = open(SRC).read().strip() if os.path.exists(SRC) else ''
    if not url.startswith('https://docs.google.com/'):
        print('names: no published sheet configured – skipped'); return
    try:
        raw = urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'rset-dashboard'}), timeout=30).read().decode('utf-8-sig')
    except Exception as e:
        print('names: fetch failed –', e); return
    clubs = set(json.load(open(os.path.join(HERE, 'docs', 'data.json')))['clubs'])
    out = {}
    for row in csv.DictReader(io.StringIO(raw)):
        club, role, name = (row.get('Club') or '').strip(), (row.get('Role') or '').strip(), (row.get('Name') or '').strip()
        if club not in clubs or not name or '@' in name:
            continue
        key = 'student' if role.lower().startswith('student') else 'faculty'
        lst = out.setdefault(club, {'faculty': [], 'student': []})[key]
        if name not in lst:
            lst.append(name)
    ist = datetime.now(timezone(timedelta(hours=5, minutes=30)))
    doc = {'updated': ist.strftime('%d %b %Y'), 'clubs': dict(sorted(out.items()))}
    old = json.load(open(OUT)) if os.path.exists(OUT) else None
    if old and old.get('clubs') == doc['clubs']:
        print('names: unchanged'); return
    json.dump(doc, open(OUT, 'w'), indent=1, ensure_ascii=False)
    print('names: wrote', len(out), 'clubs')

if __name__ == '__main__':
    main()
