"""Build the Year-by-Year 'age and team' lookup for ranks 1-15 (Billy, Dec 16).
Output: age-team.json  ->  {gender: {name: {year: [age|null, team|null]}}}

Age: year minus birth year. Birth-year sources, one vote each:
  - the top 100 player data embedded in the page (birthDate)
  - alltimegkrank.xlsx, sheet m.historic.rank (b.year)   [men]
  - alltimegkrank.xlsx, sheet w.historic.rank (b.year)   [women, added Dec 17, 2026]
  - alltimegkrank.xlsx, sheet top100 (born)
  - goalkeepers.xlsx, sheets men.us / women.us (birth year)
If the sources agree, or a majority agree, that birth year is used. If they split evenly, the age is n/a.

Team in that year: the top 100 page's "teams" lists, using only entries that carry years
(e.g. "Blackburn Rovers (2000-2008)"). Entries without years (youth, college, undated) are ignored.
Loans are shown after the main club; indoor only if nothing else. Keepers not in the top 100 have no
team-by-year source, so their team is n/a.
"""
import json, collections, re, openpyxl, unicodedata, os
HERE = os.path.dirname(os.path.abspath(__file__)) + os.sep
RD = os.path.join(HERE, '..', 'data') + os.sep
SRC = os.path.join(HERE, '..', '..', '100-best-goalkeepers-with-year-by-year.txt')
HERE = os.path.dirname(os.path.abspath(__file__)) + os.sep

def norm(n):
    n = unicodedata.normalize('NFKD', str(n)); n = ''.join(c for c in n if not unicodedata.combining(c))
    n = n.replace('*', '').replace('\u201c', '').replace('\u201d', '').replace('"', '')
    return re.sub(r'\s+', ' ', n).strip().lower()

s = open(SRC, encoding='utf-8').read()
a = s.index('<script type="application/json" id="es-topgk-data">'); a = s.index('>', a) + 1; b = s.index('</' + 'script>', a)
D = json.loads(s[a:b])

# players array from the page (JS object literal -> JSON via node)
a = s.index('const players = [')
i = s.index('[', a); depth = 0; j = i; instr = False; esc_ = False
while True:
    c = s[j]
    if instr:
        if esc_: esc_ = False
        elif c == '\\': esc_ = True
        elif c == '"': instr = False
    else:
        if c == '"': instr = True
        elif c in '[{': depth += 1
        elif c in ']}':
            depth -= 1
            if depth == 0: break
    j += 1
open(HERE + 'players.js', 'w').write('module.exports = ' + s[i:j+1] + ';')
import subprocess
subprocess.run(['node', '-e', "require('fs').writeFileSync(process.argv[1], JSON.stringify(require(process.argv[2])))", HERE + 'players.json', HERE + 'players.js'], check=True)
P = json.load(open(HERE + 'players.json'))

def aliases(full):
    names = [full]
    m = re.match(r'^(.*?)\s*\((?:n\u00e9e|nee)\s*(.*?)\)$', full)
    if m:
        names += [m.group(1), m.group(1).split()[0] + ' ' + m.group(2)]
    return names

src = {}
def add(src_name, name, year):
    if not isinstance(year, (int, float)) or not (1850 < year < 2015): return
    src.setdefault(norm(name), collections.defaultdict(set))[src_name].add(int(year))

for x in P:
    bd = str(x.get('birthDate') or '')
    if re.match(r'^\d{4}$', bd):
        for nm in aliases(x['fullName']): add('top100 page', nm, int(bd))
wb = openpyxl.load_workbook(RD + 'alltimegkrank.xlsx', read_only=True, data_only=True)
rows = list(wb['m.historic.rank'].iter_rows(values_only=True))
hi = [i for i, r in enumerate(rows) if 'goalkeeper' in r][0]
gi = rows[hi].index('goalkeeper'); bi = rows[hi].index('b.year')
for r in rows[hi+1:]:
    if r[gi]: add('historic.rank', r[gi], r[bi])
# Dec 17, 2026: women's birth years from w.historic.rank (b.year), mirroring m.historic.rank for men.
if 'w.historic.rank' in wb.sheetnames:
    rows = list(wb['w.historic.rank'].iter_rows(values_only=True))
    hi = [i for i, r in enumerate(rows) if 'goalkeeper' in r][0]
    gi = rows[hi].index('goalkeeper'); bi = rows[hi].index('b.year')
    for r in rows[hi+1:]:
        if gi < len(r) and r[gi]: add('w.historic.rank', r[gi], r[bi] if bi < len(r) else None)
for r in list(wb['top100'].iter_rows(values_only=True))[2:]:
    if r[1]: add('alltime top100', r[1], r[3])
wb2 = openpyxl.load_workbook(RD + 'goalkeepers.xlsx', read_only=True, data_only=True)
for sh, nc, yc in [('men.us', 3, 8), ('women.us', 3, 9)]:
    for r in list(wb2[sh].iter_rows(values_only=True))[1:]:
        if r[nc]: add('goalkeepers ' + sh, r[nc], r[yc])

# Dec 17, 2026: extra women's birth years from goalkeepers.xlsx 'to do' (column 9 name, column 10 birth year) and 'ncaa.w'
# (column 2 name, column 5 birth year), used only for women who have no birth year from the sources above.
_known = {n for n, d in src.items() if d}
_extra = collections.defaultdict(set)
for r in wb2['to do'].iter_rows(values_only=True):
    if len(r) > 9 and isinstance(r[8], str): _extra[norm(r[8])].add(r[9])
for r in wb2['ncaa.w'].iter_rows(values_only=True):
    if len(r) > 4 and isinstance(r[1], str): _extra[norm(r[1])].add(r[4])
for n, ys in _extra.items():
    ys = {int(y) for y in ys if isinstance(y, (int, float)) and 1850 < y < 2015}
    if n not in _known and len(ys) == 1: add('goalkeepers extra', n, next(iter(ys)))

def birth(name):
    d = src.get(norm(name))
    if not d: return None
    votes = collections.Counter()
    for k, v in d.items():
        if len(v) == 1: votes[next(iter(v))] += 1
        else: return None
    top = votes.most_common()
    if len(top) == 1 or top[0][1] > top[1][1]: return top[0][0]
    return None

def parse_teams(t):
    out = []
    for part in re.split(r'<br\s*/?>', t or ''):
        part = part.strip()
        if not part: continue
        loan = part.startswith('\u2192') or '(loan' in part.lower() or 'trial' in part.lower()
        indoor = '(indoor' in part.lower()
        m = re.search(r'\(([^()]*\d{4}[^()]*)\)\s*$', part)
        if not m: continue
        name = part[:m.start()].strip().lstrip('\u2192').strip()
        name = re.sub(r'\s*\((loan|indoor)[^)]*\)\s*$', '', name).strip()
        yrs = set()
        for seg in re.split(r'\s*,\s*', m.group(1)):
            mm = re.match(r'^(\d{4})\s*(?:[\u2013-]\s*(\d{4}|present))?$', seg.strip())
            if not mm: continue
            y0 = int(mm.group(1)); y1 = y0 if not mm.group(2) else (2026 if mm.group(2) == 'present' else int(mm.group(2)))
            yrs.update(range(y0, y1 + 1))
        if yrs: out.append(dict(name=name, years=yrs, loan=loan, indoor=indoor))
    return out

teams_by = {}
for x in P:
    pt = parse_teams(x.get('teams'))
    for nm in aliases(x['fullName']): teams_by[norm(nm)] = pt

def team(name, year):
    pt = teams_by.get(norm(name))
    if not pt: return None
    hits = [e for e in pt if year in e['years']]
    uniq = lambda L: list(dict.fromkeys(L))
    main = uniq([e['name'] for e in hits if not e['loan'] and not e['indoor']])
    loans = uniq([e['name'] for e in hits if e['loan']])
    indoor = uniq([e['name'] for e in hits if e['indoor'] and not e['loan']])
    if main: return ' / '.join(main) + (' (loan: ' + ', '.join(loans) + ')' if loans else '')
    if loans: return ' / '.join(loans) + ' (loan)'
    if indoor: return ' / '.join(indoor) + ' (indoor)'
    return None

stats = collections.Counter()
lut = {'men': {}, 'women': {}}
for g in ['men', 'women']:
    for r in D[g]:
        # Dec 16 (Billy): rank #1 is now shown in the 3x5 Yearbook grid too, so it gets age/team as well.
        y, n = r['year'], r['name']
        b = birth(n)
        age = (y - b) if b else None
        if age is not None and not (14 <= age <= 50): age = None
        t = team(n, y)
        stats[(g, 'entries')] += 1
        if age is not None: stats[(g, 'age')] += 1
        if t: stats[(g, 'team')] += 1
        lut[g].setdefault(n, {})[str(y)] = [age, t]
for k in sorted(stats, key=str): print(k, stats[k])
json.dump(lut, open(HERE + 'age-team.json', 'w'), ensure_ascii=False, separators=(',', ':'))
