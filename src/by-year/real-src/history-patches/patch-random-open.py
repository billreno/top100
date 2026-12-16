import sys
p = sys.argv[1]
s = open(p, encoding='utf-8').read()
if 'randomOpenNoYear' in s:
    print('already'); sys.exit()
old = '''readHash();
updateGenderUI();
showTab(state.tab, false);
})();'''
assert s.count(old) == 1, s.count(old)
new = r'''/* Dec 16: opening Year-by-Year without a specific year (More menu, plain #gk-year-by-year, no hash)
   shows the yearbook for a random gender (50/50 men/women) and a random year in that gender's range.
   Deep links with a year, and river/records links, still open exactly what they name. The hash is left as is. */
function noYearOpen(){
  var h = decodeURIComponent((location.hash || "").replace(/^#/, "")).toLowerCase();
  if(!h || h === "gk-year-by-year") return { apply: true, gender: null };
  var parts = h.split("/"), g = null;
  if(parts[0] === "men" || parts[0] === "women"){ g = parts[0]; parts = parts.slice(1); }
  var tab = parts[0] || "", arg = parts.slice(1).join("/");
  if(g && !tab) return { apply: true, gender: g };
  if(tab === "yearbook" && !/^\d{4}$/.test(arg)) return { apply: true, gender: g };
  return { apply: false };
}
function randomOpenNoYear(g){
  if(!g) g = ((DATA.women || []).length && Math.random() < 0.5) ? "women" : "men";
  if(g !== GENDER && (DATA[g] || []).length) switchGender(g, false);
  var ys = YEARS.filter(function(y){ return !!rankings[y]; });
  state.year = ys[Math.floor(Math.random() * ys.length)];
  state.tab = "yearbook";
  updateGenderUI();
  showTab("yearbook", false);
}
readHash();
var noYear = noYearOpen();
if(noYear.apply){ randomOpenNoYear(noYear.gender); }
else { updateGenderUI(); showTab(state.tab, false); }
var ybPanelEl = document.getElementById("gk-yearbyyear");
if(ybPanelEl && typeof MutationObserver !== "undefined"){
  var ybWasHidden = ybPanelEl.hidden;
  new MutationObserver(function(){
    var hid = ybPanelEl.hidden;
    if(ybWasHidden && !hid){
      setTimeout(function(){ var u = noYearOpen(); if(u.apply && !ybPanelEl.hidden) randomOpenNoYear(u.gender); }, 0);
    }
    ybWasHidden = hid;
  }).observe(ybPanelEl, { attributes: true, attributeFilter: ["hidden"] });
}
})();'''
s = s.replace(old, new)
open(p, 'w', encoding='utf-8').write(s)
print('patched', p)
