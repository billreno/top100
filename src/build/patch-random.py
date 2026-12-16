# Adds the "Random" year button to the Yearbook controls (Billy, Dec 16). Run on the current template-real.html.
p='/workspace/top-us-gk-mockups/real-src/template-real.html'
s=open(p,encoding='utf-8').read()
def rep(a,b,n=1):
    global s
    c=s.count(a); assert c==n,(c,a[:90]); s=s.replace(a,b)
if 'data-yb="random"' in s:
    raise SystemExit('already patched')
rep('''      <button class="tg-btn yb-arrow" data-yb="next" aria-label="Next year">&#9654;</button>
''','''      <button class="tg-btn yb-arrow" data-yb="next" aria-label="Next year">&#9654;</button>
      <button type="button" class="tg-btn ghost yb-random" data-yb="random" aria-label="Random year" title="Jump to a random year"><span class="dice" aria-hidden="true">&#127922;</span><span class="lbl">Random</span></button>
''')
css='''/* Random year button in the Yearbook controls */
#es-topgk .yb-random{flex:none;display:inline-flex;align-items:center;justify-content:center;gap:6px;min-height:40px;padding:6px 12px;white-space:nowrap;cursor:pointer}
#es-topgk .yb-random .dice{font-size:17px;line-height:1;letter-spacing:0;text-transform:none}
@media (max-width: 520px){
  #es-topgk .yb-random{min-height:44px;min-width:44px;padding:6px 10px}
}
@container (max-width: 520px){
  #es-topgk .yb-random{min-height:44px;min-width:44px;padding:6px 10px}
}
@media (max-width: 380px){
  #es-topgk .yb-random .lbl{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}
  #es-topgk .yb-random{position:relative;padding:6px 9px}
  #es-topgk .yb-random .dice{font-size:20px}
}
'''
rep('''/* empty cells at the end of the Yearbook grid''', css + '''/* empty cells at the end of the Yearbook grid''')
rep('''q('[data-yb="next"]').addEventListener("click", function(){ var y = state.year + 1; while(!rankings[y] && y < Y1) y++; setYear(y); });
''','''q('[data-yb="next"]').addEventListener("click", function(){ var y = state.year + 1; while(!rankings[y] && y < Y1) y++; setYear(y); });
/* Random: jump to a random year in the current gender's range, never the year already showing. */
function randomYear(){
  var pool = YEARS.filter(function(y){ return y !== state.year; });
  if(!pool.length) return;
  var y = pool[Math.floor(Math.random() * pool.length)];
  state.year = y;
  showTab("yearbook");
}
q('[data-yb="random"]').addEventListener("click", randomYear);
''')
open(p,'w',encoding='utf-8').write(s)
print('patched')
