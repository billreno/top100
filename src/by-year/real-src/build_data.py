# Builds data-block-real.weighted.txt (yearly rankings, weighted-average method) from the Excel
# 'yearly' sheet (men 1920-2012) and the published monthly CSVs (men 2013+, women 2015+).
# Paths are relative to this file's folder (by-year/real-src). Data lives in ../data.
# Needs: python3, openpyxl.
import sys, json, csv, openpyxl, re, collections, os
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from annual import annual, MIN_MONTHS
# Billy's decision (Dec 16): 15 keepers every year for men and women (no scaling).
N_FIXED = 15
def N_MEN(year): return N_FIXED
def N_WOMEN(year): return N_FIXED
BASE = os.path.join(HERE, '..', 'data') + os.sep

def norm(s): return re.sub(r'\s+', ' ', str(s).replace('\xa0', ' ')).strip()

# ---- 1. Excel yearly sheet (1920-2012), data_only ----
wb = openpyxl.load_workbook(BASE + 'alltimegkrank.xlsx', data_only=True)
rows = list(wb['yearly'].iter_rows(values_only=True))
years = rows[0]
excel = []
ws_changes = []
for j in range(1, len(years)):
    y = int(years[j])
    for i in range(1, len(rows)):
        v = rows[i][j]
        if v is None or not str(v).strip(): continue
        nm = norm(v)
        if nm != v: ws_changes.append((y, rows[i][0], repr(v)))
        excel.append({'year': y, 'rank': int(rows[i][0]), 'name': nm})
excel.sort(key=lambda r: (r['year'], r['rank']))
json.dump(excel, open(os.path.join(HERE, 'yearly.rebuilt.json'), 'w'), indent=1, ensure_ascii=False)

# ---- 2. annual rankings from monthly sheets ----
men_recent, _, _ = annual(BASE + 'pub/USMNT_gid0.csv', N_MEN)
won_recent, won_full, _ = annual(BASE + 'pub/USWNT_gid838428733.csv', N_WOMEN)
# Billy's decision (Dec 16, 2026): remove Lainey Burdett from 2024 Women completely; everyone below moves up.
EXCLUDE = {('women', 2024, 'Lainey Burdett')}
won_recent = {y: [s for s in won_full[y] if ('women', y, s[2]) not in EXCLUDE][:N_WOMEN(y)] for y in won_recent}

# Billy's decision (Dec 16, 2026): 2021 Men, move Matt Turner to #1; Zack Steffen #2, Ethan Horvath #3 (#4-#15 unchanged).
# Billy's decision (Dec 16, 2026): 2020 Men, move Matt Turner over Zack Steffen: Turner #1, Steffen #2 (#3-#15 unchanged).
# Billy's decision (Dec 16, 2026): 2019 Men, move Ethan Horvath under Tim Melia: Steffen #1, Guzan #2, Melia #3, Horvath #4 (#5-#15 unchanged).
# Billy's decision (Dec 16, 2026): 2015 Women, move Hope Solo over Ashlyn Harris: Solo #1, Harris #2 (#3-#15 unchanged).
REORDER = {('men', 2021): ['Matt Turner', 'Zack Steffen', 'Ethan Horvath'],
           ('men', 2020): ['Matt Turner', 'Zack Steffen'],
           ('men', 2019): ['Zack Steffen', 'Brad Guzan', 'Tim Melia', 'Ethan Horvath'],
           ('men', 2016): ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Tyler Deric', 'Bill Hamid'],
           ('women', 2015): ['Hope Solo', 'Ashlyn Harris'],
           # Billy (Dec 16, 2026): "i want friedel to be the number two from 2007-2011" (Excel-sourced years)
           ('men', 2011): ['Tim Howard', 'Brad Friedel'],
           ('men', 2010): ['Tim Howard', 'Brad Friedel'],
           ('men', 2009): ['Tim Howard', 'Brad Friedel'],
           ('men', 2008): ['Tim Howard', 'Brad Friedel'],
           ('men', 2007): ['Tim Howard', 'Brad Friedel'],
           # Billy (Dec 16, 2026): "put friedel over howard in 2005 and put keller over howard from 2004 and before"
           ('men', 2005): ['Brad Friedel', 'Tim Howard'],
           ('men', 2004): ['Brad Friedel', 'Kasey Keller', 'Tim Howard'],
           ('men', 2003): ['Brad Friedel', 'Kasey Keller', 'Tim Howard'],
           ('men', 2002): ['Brad Friedel', 'Kasey Keller', 'Tim Howard'],
           # Billy (Dec 17, 2026): "put keller over friedel in 2000"
           ('men', 2000): ['Kasey Keller', 'Brad Friedel', 'Tony Meola'],  # Billy (Dec 17, 2026): "put meola at number 3 for 2000"
           # Billy (Dec 17, 2026): "put keller over friedel in 1999"
           ('men', 1999): ['Kasey Keller', 'Brad Friedel']}
def _reorder(lst, order):
    names = [s[2] for s in lst]
    assert all(n in names[:len(order)] or n in names for n in order), (order, names)
    top = [next(s for s in lst if s[2] == n) for n in order]
    return top + [s for s in lst if s[2] not in order]
for (g, y), order in REORDER.items():
    if g == 'men' and y in men_recent:
        men_recent[y] = _reorder(men_recent[y], order)[:N_MEN(y)]
    if g == 'women' and y in won_recent:
        won_recent[y] = _reorder(won_recent[y], order)[:N_WOMEN(y)]

# ---- 3. apply N rule to 1920-2012 and merge ----
by_year = collections.defaultdict(list)
for r in excel: by_year[r['year']].append(r)
# Permanent reorders for Excel-sourced men's years (1920-2012): move the named keepers to the top in this order,
# everyone else keeps their existing relative order; ranks are renumbered.
for (g, y), order in REORDER.items():
    if g == 'men' and y in by_year and y not in men_recent:
        lst = sorted(by_year[y], key=lambda r: r['rank'])
        names = [r['name'] for r in lst]
        assert all(n in names for n in order), (y, order, names)
        top = [next(r for r in lst if r['name'] == n) for n in order]
        lst = top + [r for r in lst if r['name'] not in order]
        for i, r in enumerate(lst): r['rank'] = i + 1
        by_year[y] = lst
men = []
for y in sorted(by_year):
    men += [dict(r) for r in by_year[y] if r['rank'] <= N_MEN(y)]
for y in sorted(men_recent):
    men += [{'year': y, 'rank': i + 1, 'name': s[2]} for i, s in enumerate(men_recent[y])]
women = []
for y in sorted(won_recent):
    women += [{'year': y, 'rank': i + 1, 'name': s[2]} for i, s in enumerate(won_recent[y])]

def block(lst):
    return '[\n' + ',\n'.join(json.dumps(r, ensure_ascii=False) for r in lst) + '\n]'
data_block = ('{\n"men": ' + block(men) + ',\n"women": ' + block(women) + '\n}')
open(os.path.join(HERE, 'data-block-real.weighted.txt'), 'w').write(data_block)
json.loads(data_block)
print('excel entries', len(excel), 'men entries', len(men), 'women entries', len(women))
