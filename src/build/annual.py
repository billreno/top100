import csv, collections, math
MON=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
def rh(x): return math.floor(x+0.5)
# ===== CONFIG: keepers listed per year =====
def N_MEN(year):   return rh(10 + 5*(year-1920)/106)
def N_WOMEN(year): return rh(10 + 5*(year-1980)/46)
MIN_MONTHS = 3

def annual(path, Nfun, min_months=MIN_MONTHS):
    rows=list(csv.reader(open(path)))
    h=rows[0]
    by=collections.defaultdict(list)
    for j in range(1,len(h)):
        m,yy=h[j].split('.'); by[2000+int(yy)].append((MON.index(m)+1,j))
    out={}
    full={}
    for y in sorted(by):
        stats=[]
        for r in rows[1:]:
            name=r[0].strip()
            if not name: continue
            sw=0; w=0; n=0
            for m,j in by[y]:
                v=r[j].strip()
                if v.isdigit():
                    wt=2 if m in (10,11,12) else 1
                    sw+=wt*int(v); w+=wt; n+=1
            if n: stats.append((sw/w, n, name))
        elig=[s for s in stats if s[1]>=min_months]
        elig.sort(key=lambda s:(s[0], -s[1], s[2]))
        full[y]=elig
        out[y]=elig[:Nfun(y)]
    return out, full, by
