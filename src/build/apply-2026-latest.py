"""2026 only (men and women): use the latest populated monthly ranking from the published Google Sheet,
top 15 in that column's order, skipping n/a, inj, c.b., x and blanks. No 3-month minimum.
Every other year stays the weighted yearly average already in data-block-real.txt.
Usage: apply-2026-latest.py MEN_CSV WOMEN_CSV
"""
import csv, json, sys
MONS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
SKIP = {'', 'n/a', 'na', 'inj', 'c.b.', 'cb', 'x'}
YEAR = 2026
N = 15

def latest_column(path):
    rows = list(csv.reader(open(path, encoding='utf-8')))
    h = rows[0]
    best = None
    for j in range(1, len(h)):
        lab = h[j].strip()
        if '.' not in lab: continue
        m, yy = lab.split('.')
        if m not in MONS or not yy.isdigit(): continue
        vals = [r[j].strip() for r in rows[1:] if j < len(r)]
        if not any(v.isdigit() for v in vals): continue
        key = (2000 + int(yy), MONS.index(m) + 1)
        if best is None or key > best[0]: best = (key, j, lab)
    (yy, mm), j, lab = best
    ranked = []
    for r in rows[1:]:
        name = r[0].strip()
        if not name or j >= len(r): continue
        v = r[j].strip()
        if v.lower() in SKIP or not v.isdigit(): continue
        ranked.append((int(v), name))
    ranked.sort()
    return lab, yy, [n for _, n in ranked[:N]]

men_csv, women_csv = sys.argv[1], sys.argv[2]
p = '/workspace/top-us-gk-mockups/real-src/data-block-real.txt'
base = open('/workspace/yby-age-team/data-block-real.pre-2026latest.txt', encoding='utf-8').read()
d = json.loads(base)
report = {}
for g, path in [('men', men_csv), ('women', women_csv)]:
    lab, yy, names = latest_column(path)
    assert yy == YEAR, (g, lab)
    old = [(r['rank'], r['name']) for r in d[g] if r['year'] == YEAR]
    d[g] = [r for r in d[g] if r['year'] != YEAR] + [{'year': YEAR, 'rank': i + 1, 'name': n} for i, n in enumerate(names)]
    d[g].sort(key=lambda r: (r['year'], r['rank']))
    report[g] = {'column': lab, 'month': MONS[[m.lower() for m in MONS].index(lab.split('.')[0].lower())] + ' ' + str(yy), 'old': old, 'new': list(enumerate(names, 1))}
def block(lst):
    return '[\n' + ',\n'.join(json.dumps(r, ensure_ascii=False) for r in lst) + '\n]'
open(p, 'w', encoding='utf-8').write('{\n"men": ' + block(d['men']) + ',\n"women": ' + block(d['women']) + '\n}')
json.dump(report, open('/workspace/top-us-gk-mockups/real-src/report-2026-latest.json', 'w'), ensure_ascii=False, indent=1)
for g in report:
    print(g, report[g]['column'], report[g]['month'])
    print('  old:', report[g]['old'])
    print('  new:', report[g]['new'])
