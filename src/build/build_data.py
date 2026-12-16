import sys, json, csv, openpyxl, re, collections
sys.path.insert(0, '/workspace/top-us-gk-mockups/real-src')
from annual import annual, MIN_MONTHS
# Billy's decision (Dec 16): 15 keepers every year for men and women (no scaling).
N_FIXED = 15
def N_MEN(year): return N_FIXED
def N_WOMEN(year): return N_FIXED
BASE='/workspace/top-us-gk-mockups/real-data/'

def norm(s): return re.sub(r'\s+', ' ', str(s).replace('\xa0', ' ')).strip()

# ---- 1. Excel yearly sheet (1920-2012), data_only ----
wb = openpyxl.load_workbook(BASE + 'alltimegkrank.xlsx', data_only=True)
rows = list(wb['yearly'].iter_rows(values_only=True))
years = rows[0]
excel = []   # faithful conversion, untrimmed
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
json.dump(excel, open(BASE + 'yearly.json', 'w'), indent=1, ensure_ascii=False)

# ---- 2. annual rankings from monthly sheets ----
def write_csv(path, out):
    with open(path, 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['year', 'rank', 'name', 'weighted_avg', 'months_ranked'])
        for y in sorted(out):
            for i, (avg, n, name) in enumerate(out[y]):
                w.writerow([y, i + 1, name, f'{avg:.3f}', n])
men_recent, _, _ = annual(BASE + 'pub/USMNT_gid0.csv', N_MEN)
won_recent, _, _ = annual(BASE + 'pub/USWNT_gid838428733.csv', N_WOMEN)
write_csv(BASE + '2013-present.csv', men_recent)
write_csv(BASE + 'women-2015-present.csv', won_recent)

# ---- 3. apply N rule to 1920-2012 and merge ----
by_year = collections.defaultdict(list)
for r in excel: by_year[r['year']].append(r)
fewer, more, trimmed = [], [], []
men = []
for y in sorted(by_year):
    lst = by_year[y]; N = N_MEN(y)
    if len(lst) < N: fewer.append((y, len(lst), N))
    if len(lst) > N:
        more.append((y, len(lst), N)); trimmed += [(y, r['rank'], r['name']) for r in lst if r['rank'] > N]
    men += [dict(r) for r in lst if r['rank'] <= N]
for y in sorted(men_recent):
    men += [{'year': y, 'rank': i + 1, 'name': s[2]} for i, s in enumerate(men_recent[y])]
women = []
for y in sorted(won_recent):
    women += [{'year': y, 'rank': i + 1, 'name': s[2]} for i, s in enumerate(won_recent[y])]

def block(lst):
    return '[\n' + ',\n'.join(json.dumps(r, ensure_ascii=False) for r in lst) + '\n]'
data_block = ('{\n"men": ' + block(men) + ',\n"women": ' + block(women) + '\n}')
open('/workspace/top-us-gk-mockups/real-src/data-block-real.txt', 'w').write(data_block)
json.loads(data_block)

rep = dict(ws_changes=ws_changes, fewer=fewer, more=more, trimmed=trimmed, men=len(men), women=len(women), excel=len(excel))
json.dump(rep, open('/workspace/top-us-gk-mockups/real-src/build-report.json', 'w'), indent=1)
print('excel entries', len(excel), 'ws changes', ws_changes)
print('men entries', len(men), 'women entries', len(women))
print('fewer than N:', fewer)
print('more than N:', more)
print('trimmed:', trimmed)
