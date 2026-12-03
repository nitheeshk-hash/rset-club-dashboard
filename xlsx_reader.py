import zipfile, re, sys, json
from xml.etree import ElementTree as ET
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def read(path):
    z = zipfile.ZipFile(path)
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si', NS):
            ss.append(''.join(t.text or '' for t in si.iter('{%s}t' % NS['m'])))
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    names = [s.get('name') for s in wb.find('m:sheets', NS)]
    sheets = {}
    for i, name in enumerate(names, 1):
        p = f'xl/worksheets/sheet{i}.xml'
        if p not in z.namelist(): continue
        rows = []
        for r in ET.fromstring(z.read(p)).iter('{%s}row' % NS['m']):
            row = {}
            for c in r.findall('m:c', NS):
                col = re.match(r'[A-Z]+', c.get('r')).group()
                v = c.find('m:v', NS); t = c.get('t')
                if t == 's' and v is not None: val = ss[int(v.text)]
                elif t == 'inlineStr': val = ''.join(x.text or '' for x in c.iter('{%s}t' % NS['m']))
                else: val = v.text if v is not None else None
                row[col] = val
            rows.append(row)
        sheets[name] = rows
    return sheets
if __name__ == '__main__':
    sh = read(sys.argv[1])
    for n, rows in sh.items():
        print('SHEET', n, len(rows), 'rows')
        for r in rows[:4]: print(r)
