"""Fetch coordinator NAMES (never emails) from the published 'Public names' tab of the
Club Mailer's Google Sheet and write docs/coordinators.json for the public dashboard.
The published CSV URL is kept in names_source.txt. If it is missing or the fetch fails,
the existing file is left untouched."""
import base64, csv, io, json, os, re, sys, urllib.request
from datetime import datetime, timezone, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, 'names_source.txt')
OUT = os.path.join(HERE, 'docs', 'coordinators.json')
EXTRA = os.path.join(HERE, 'extra_clubs.json')
TYPES = {'Clubs & Cells', 'Professional Bodies', 'Student Support Resources', 'Branch Associations'}
RENAMED = {'Film Club': 'Film Society'}  # old name -> current dashboard name
TOO_GENERIC = {'club', 'clubs', 'rset', 'forum', 'society', 'association', 'cell', 'chapter', 'ieee', 'student', 'students', 'team', 'department', 'dept', 'the', 'and'}

def main():
    url = open(SRC).read().strip() if os.path.exists(SRC) else ''
    if not url.startswith('https://docs.google.com/'):
        print('names: no published sheet configured – skipped'); return
    try:
        raw = urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'rset-dashboard'}), timeout=30).read().decode('utf-8-sig')
    except Exception as e:
        print('names: fetch failed –', e); return
    rows = list(csv.DictReader(io.StringIO(raw)))
    # clubs added / hidden in the Club Mailer
    add, hide = [], []
    for row in rows:
        role, club = (row.get('Role') or '').strip(), (row.get('Club') or '').strip()[:80]
        club = RENAMED.get(club, club)
        if not club or any(ch in club for ch in '<>"'):
            continue
        if role == 'Hide':
            hide.append(club)
        elif role == 'Body' and (row.get('Type') or '').strip() in TYPES:
            aliases = [a.strip()[:80] for a in (row.get('Organiser names') or '').split(';')]
            aliases = [a for a in aliases if len(a) >= 3 and a.lower() not in TOO_GENERIC and not any(ch in a for ch in '<>"')]
            add.append({'name': club, 'category': row['Type'].strip(), 'aliases': aliases})
    extra = {'add': add, 'hide': sorted(set(hide))}
    # logos uploaded in Admin's Corner (rows with Role "Logo", PNG as base64 in the Logo column)
    logos = {}
    for row in rows:
        if (row.get('Role') or '').strip() != 'Logo':
            continue
        club = RENAMED.get((row.get('Club') or '').strip(), (row.get('Club') or '').strip())[:80]
        try:
            png = base64.b64decode((row.get('Logo') or '').strip(), validate=True)
        except Exception:
            continue
        if not club or not png.startswith(b'\x89PNG') or len(png) > 60000:
            continue
        name = 'custom-' + re.sub(r'[^a-z0-9]+', '-', club.lower()).strip('-')
        path = os.path.join(HERE, 'docs', 'logos', name + '.png')
        if not os.path.exists(path) or open(path, 'rb').read() != png:
            open(path, 'wb').write(png)
        logos[club] = name
    lp = os.path.join(HERE, 'docs', 'logos.json')
    if not os.path.exists(lp) or json.load(open(lp)) != logos:
        json.dump(logos, open(lp, 'w'), indent=1, ensure_ascii=False)
        print('names: uploaded logos', sorted(logos))
    # targets set in the Club Mailer (rows with Role "Setting")
    st = {(r.get('Club') or '').strip(): (r.get('Name') or '').strip() for r in rows if (r.get('Role') or '').strip() == 'Setting'}
    def num(k, d):
        try:
            v = int(float(st.get(k, d)))
            return v if 0 < v < 1000 else d
        except ValueError:
            return d
    settings = {'targets': {'events': num('target_events', 15), 'weekend': num('target_weekend', 4)}}
    # exam / holiday dates set in Admin's Corner (rows with Role "Date": Club = title, Name = kind, Type = from, Organiser names = to)
    iso = re.compile(r'^\d{4}-\d\d-\d\d$')
    dates = []
    for r in rows:
        if (r.get('Role') or '').strip() != 'Date':
            continue
        f, t = (r.get('Type') or '').strip(), (r.get('Organiser names') or '').strip()
        if not iso.match(f):
            continue
        k = (r.get('Name') or '').strip().lower()
        dates.append({'from': f, 'to': t if iso.match(t) and t >= f else f, 'title': (r.get('Club') or '').strip()[:80],
                      'kind': k if k in ('exam', 'holiday', 'break') else 'other'})
    if dates:
        settings['dates'] = sorted(dates, key=lambda d: d['from'])
    sp = os.path.join(HERE, 'docs', 'settings.json')
    if not os.path.exists(sp) or json.load(open(sp)) != settings:
        json.dump(settings, open(sp, 'w'), indent=1)
        print('names: targets', settings['targets'])
    old_extra = json.load(open(EXTRA)) if os.path.exists(EXTRA) else None
    if old_extra != extra:
        json.dump(extra, open(EXTRA, 'w'), indent=1, ensure_ascii=False)
        print('names: club list changes –', len(add), 'added,', len(extra['hide']), 'hidden')
    clubs = (set(json.load(open(os.path.join(HERE, 'docs', 'data.json')))['clubs']) | {c['name'] for c in add}) - set(hide)
    out = {}
    for row in rows:
        club, role, name = (row.get('Club') or '').strip(), (row.get('Role') or '').strip(), (row.get('Name') or '').strip()
        club = RENAMED.get(club, club)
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
