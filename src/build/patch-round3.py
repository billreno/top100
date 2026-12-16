# Round 3 template changes (Billy, Dec 16): women's note, one control row, drop count line and "Ranks 2-15" heading.
p='/workspace/top-us-gk-mockups/real-src/template-real.html'
s=open(p,encoding='utf-8').read()
def rep(a,b,n=1):
    global s
    c=s.count(a); assert c==n,(c,a[:90]); s=s.replace(a,b)

# 1. women's note
rep('''    <span class="tg-gender-note" data-tg="gnote"></span>\n''','')
rep('''  q('[data-tg="gnote"]').textContent = GENDER === "women" ? "Women\\u2019s rankings currently start in " + Y0 + "." : "";
''','')

# 2. one control row: Men/Women toggle + Yearbook / Rank River / Records
rep('''  <div class="tg-gender" role="group" aria-label="Men or women">''','''  <div class="tg-controls-row">
  <div class="tg-gender" role="group" aria-label="Men or women">''')
rep('''  <div class="tg-tabs" role="tablist" aria-label="Views">''','''  <div class="tg-tabs" role="tablist" aria-label="Views">''')
rep('''    <button class="tg-tab" role="tab" id="es-topgk-tab-records" data-tab="records" aria-controls="es-topgk-panel-records" aria-selected="false">Records</button>
  </div>
''','''    <button class="tg-tab" role="tab" id="es-topgk-tab-records" data-tab="records" aria-controls="es-topgk-panel-records" aria-selected="false">Records</button>
  </div>
  </div>
''')
css='''/* One control row: Men/Women toggle and the Yearbook / Rank River / Records tabs */
#es-topgk .tg-controls-row{display:flex;flex-wrap:wrap;align-items:center;gap:10px 22px;margin:14px 0 16px}
#es-topgk .tg-controls-row .tg-gender{margin:0;flex:none}
#es-topgk .tg-controls-row .tg-tabs{margin:0;flex:none}
@media (max-width: 520px){
  #es-topgk .tg-controls-row{gap:8px 14px;margin:12px 0 14px}
}
@container (max-width: 520px){
  #es-topgk .tg-controls-row{gap:8px 14px;margin:12px 0 14px}
}
@media (max-width: 380px){
  #es-topgk .tg-controls-row .tg-tabs{display:flex;width:100%}
  #es-topgk .tg-controls-row .tg-tab{flex:1 1 0;padding-left:6px;padding-right:6px}
}
'''
rep('''/* empty cells at the end of the Yearbook grid''', css + '''/* empty cells at the end of the Yearbook grid''')

# 3 + 4. heading row above the cards ("Ranks 2-15" and "N keepers ranked in YYYY")
rep('''<div class="yb-grid"><h3><span data-yb="gh">Ranks 2&ndash;N</span><span data-yb="cnt"></span></h3>''','''<div class="yb-grid">''')
rep('''  q('[data-yb="gh"]').innerHTML = list.length > 1 ? "Ranks 2&ndash;" + list.length : "";
  q('[data-yb="cnt"]').textContent = list.length + " keepers ranked in " + year;
''','')
open(p,'w',encoding='utf-8').write(s)
print('patched')
