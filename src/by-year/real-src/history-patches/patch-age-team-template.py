# Applies Billy's Dec 16 yearbook changes to real-src/template-real.html (idempotent: run on the pre-change copy).
import json
p='/workspace/top-us-gk-mockups/real-src/template-real.html'
s=open('/workspace/yby-age-team/template-real.pre-age-team.html',encoding='utf-8').read()
def rep(a,b,n=1):
    global s
    c=s.count(a); assert c==n,(c,a[:90]); s=s.replace(a,b)

# 3. intro sentence
rep('''      <p class="tg-sub">The top American goalkeepers of every season, 1920 to today, ranked. Browse each year&rsquo;s page, follow careers through the Rank River, or check the all-time records.</p>\n''','')
rep('''  var sub = q(".tg-sub");
  if(sub) sub.textContent = "The top American " + (GENDER === "women" ? "women\\u2019s " : "") + "goalkeepers of every season, " + Y0 + " to " + Y1 + ", ranked. Browse each year\\u2019s page, follow careers through the Rank River, or check the all-time records.";
''','')
# 1 + 2. coverage note and "Men/Women · years" label
rep('''    <div class="tg-note" data-tg="note"></div>\n''','')
rep('''  q('[data-tg="note"]').innerHTML = '<b>' + label + ' &middot; ' + Y0 + '&ndash;' + Y1 + '</b>Rankings currently cover ' + Y0 + '&ndash;' + Y1 + '.' +
    (INPROG[Y1] ? ' ' + Y1 + ' is still in progress.' : '');
''','')

# 6. #1 card: drop ranked-span/best line and "#1 seasons" count (keep a team line only if the data has one)
rep('''    '<div class="meta">' + (top.team ? esc(top.team) + "<br>" : "") + careerLine(k) + (k.ones > 1 ? "<br>" + k.ones + " seasons ranked #1" : "") + '</div>' +
''','''    (top.team ? '<div class="meta">' + esc(top.team) + '</div>' : '') +
''')

# 4. ranks 2-15: age in that year + team that year, "n/a" when unknown
rep('''      '<div class="sm">' + (e.team ? esc(e.team) + " &middot; " : "") + "best #" + kk.peak + " &middot; " + kk.n + " yrs</div></div>";''',
'''      '<div class="sm">' + ageTeamLines(e, year) + '</div></div>';''')
rep('''function careerLine(k){''','''/* Age and team for ranks 2-15 (see real-src/build-age-team.py). Lookup: AG队友 [gender][name][year] = [age|null, team|null]. */
var AGETEAM = (function(){ var el = document.getElementById("es-topgk-ageteam"); try { return el ? JSON.parse(el.textContent) : {}; } catch(e){ return {}; } })();
function ageTeamLines(e, year){
  var g = (AGETEAM[GENDER] || {}), byYear = g[e.name] || {}, v = byYear[String(year)] || [null, null];
  var age = (v[0] === null || v[0] === undefined) ? "n/a" : String(v[0]);
  var team = v[1] ? String(v[1]) : "n/a";
  return '<span class="age">Age: ' + esc(age) + '</span><span class="team">' + esc(team) + '</span>';
}
function careerLine(k){''')
s=s.replace('AG队友','AGETEAM')

# data block for age/team
lut=open('/workspace/yby-age-team/age-team.json',encoding='utf-8').read().strip()
assert '</'+'script' not in lut
rep('''<script type="application/json" id="es-topgk-portraits">''','''<script type="application/json" id="es-topgk-ageteam">
''' + lut + '''
</''' + '''script>
<script type="application/json" id="es-topgk-portraits">''')

# 5. names never truncated: wrap instead of ellipsis; stack age and team
css='''
/* Dec 16: yearbook cards show full names (wrap, never "..."), with age and team on separate lines */
#es-topgk .yb-card .nm, #es-topgk .yb-hero .nm{white-space:normal;overflow:visible;text-overflow:clip;overflow-wrap:break-word;word-break:normal;hyphens:manual;line-height:1.15}
#es-topgk .yb-card .sm{line-height:1.3;margin-top:2px;overflow-wrap:break-word}
#es-topgk .yb-card .sm .age, #es-topgk .yb-card .sm .team{display:block}
@media (max-width: 520px){ #es-topgk .yb-card .nm{font-size:14px} }
'''
rep('''/* empty cells at the end of the Yearbook grid: white instead of the dark grid line colour */''', css.strip('\n') + '''\n/* empty cells at the end of the Yearbook grid: white instead of the dark grid line colour */''')
open(p,'w',encoding='utf-8').write(s)
print('patched template')
