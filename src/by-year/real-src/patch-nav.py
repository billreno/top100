import os
import sys
src, dst, mode = sys.argv[1], sys.argv[2], sys.argv[3]   # mode: integrate | link
s = open(src, encoding="utf-8").read()
def rep(a, b, n=1):
    global s
    c = s.count(a)
    assert c == n, (c, a[:80])
    s = s.replace(a, b)

# ---------- dropdown arrow fix ----------
rep("""      background: #fff;
      color: #000;
      cursor: pointer;
      min-height: 40px;
    }
    #gk-top100 #gk-sort-field,""", """      background: #fff;
      color: #000;
      cursor: pointer;
      min-height: 40px;
      /* Custom chevron so the arrow sits ~12px from the right edge (native arrow was ~5.5px). */
      -webkit-appearance: none;
      -moz-appearance: none;
      appearance: none;
      padding-right: 2.1rem;
      background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath d='M1.2 1.4 6 6.2l4.8-4.8' fill='none' stroke='%23222' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E");
      background-repeat: no-repeat;
      background-position: right 10px center;
      background-size: 12px 8px;
    }
    #gk-top100 .gk-sort-select::-ms-expand { display: none; }
    #gk-top100 #gk-sort-field,""")

# ---------- nav: tournaments button -> More menu ----------
old_btn = """      <button type="button" id="gk-tournaments-btn" class="gk-sort-dir-btn" aria-pressed="false" aria-label="International Tournaments">International Tournaments</button>
    </div>"""
if mode == "integrate":
    yby_item = """<button type="button" role="menuitem" tabindex="-1" id="gk-yearbyyear-btn" class="gk-more-item">Year-by-Year</button>"""
else:
    yby_item = """<a role="menuitem" tabindex="-1" id="gk-yearbyyear-btn" class="gk-more-item" href="#es-topgk">Year-by-Year</a>"""
new_menu = """      <div class="gk-more" id="gk-more">
        <button type="button" id="gk-more-btn" class="gk-sort-dir-btn gk-more-btn" aria-haspopup="menu" aria-expanded="false" aria-controls="gk-more-menu">More <span class="gk-more-caret" aria-hidden="true">&#9662;</span></button>
        <div class="gk-more-menu" id="gk-more-menu" role="menu" aria-labelledby="gk-more-btn" hidden>
          <button type="button" role="menuitem" tabindex="-1" id="gk-tournaments-btn" class="gk-more-item" aria-pressed="false">Tournaments</button>
          """ + yby_item + """
          <button type="button" role="menuitem" tabindex="-1" id="gk-encyclopedia-btn" class="gk-more-item" aria-expanded="false">Encyclopedia</button>
        </div>
      </div>
    </div>"""
rep(old_btn, new_menu)

# remove the old encyclopedia CTA button below the grid (it now lives in the More menu)
rep("""  <div class="gk-encyclopedia-cta" id="gk-encyclopedia-cta">
    <button type="button" id="gk-encyclopedia-btn" class="gk-sort-dir-btn" aria-label="Full Encyclopedia: every goalkeeper listed alphabetically">Full Encyclopedia</button>
  </div>
""", "")

css = """
    /* ===== "More" menu (Tournaments / Year-by-Year / Encyclopedia) ===== */
    #gk-top100 .gk-sort-actions { overflow: visible; position: relative; }
    #gk-top100 .gk-sort-actions > .gk-sort-dir-btn:first-child { border-radius: 2px 0 0 2px; }
    #gk-top100 .gk-more { position: relative; display: inline-flex; align-items: stretch; border-left: 2px solid #222; }
    #gk-top100 .gk-more-btn { border-radius: 0 2px 2px 0; gap: 0.3rem; }
    #gk-top100 .gk-more-btn[aria-expanded="true"] { background: #f3f7fa; }
    #gk-top100 .gk-more-caret { font-size: 0.8em; line-height: 1; display: inline-block; transition: transform 0.15s ease; }
    #gk-top100 .gk-more-btn[aria-expanded="true"] .gk-more-caret { transform: rotate(180deg); }
    #gk-top100 .gk-more-menu {
      position: absolute;
      top: calc(100% + 6px);
      right: -2px;
      z-index: 50;
      min-width: 170px;
      display: flex;
      flex-direction: column;
      background: #fff;
      border: 2px solid #222;
      border-radius: 4px;
      box-shadow: 0 6px 18px rgba(0, 0, 0, 0.14);
      overflow: hidden;
    }
    #gk-top100 .gk-more-menu[hidden] { display: none; }
    #gk-top100 .gk-more-item {
      display: flex !important;
      justify-content: flex-start !important;
      width: 100%;
      box-sizing: border-box;
      font-family: inherit;
      font-size: 0.88rem;
      font-weight: 600;
      line-height: 1.2;
      text-align: left;
      text-decoration: none !important;
      padding: 0.6rem 0.9rem;
      min-height: 40px;
      border: 0;
      border-radius: 0;
      background: #fff;
      color: #222 !important;
      cursor: pointer;
      white-space: nowrap;
    }
    #gk-top100 .gk-more-item + .gk-more-item { border-top: 1px solid #ddd; }
    #gk-top100 .gk-more-item:hover,
    #gk-top100 .gk-more-item:focus { outline: none; background: #f3f7fa; }
    #gk-top100 .gk-more-item:focus-visible { background: #e8f0f5; box-shadow: inset 3px 0 0 var(--gk-accent); }
    @media (max-width: 520px) {
      #gk-top100 .gk-more-item { min-height: 44px; font-size: 0.92rem; }
      #gk-top100 .gk-more-menu { min-width: 160px; }
    }
    /* ===== Year-by-Year view ===== */
    #gk-top100.gk-yearbyyear-open .gk-grid,
    #gk-top100.gk-yearbyyear-open .gk-sort-bar,
    #gk-top100.gk-yearbyyear-open .gk-encyclopedia-cta { display: none; }
    #gk-top100 .gk-yearbyyear { max-width: 1100px; margin: 0 auto 1.5rem; padding: 0 0.15rem 1rem; }
    #gk-top100 .gk-yearbyyear[hidden] { display: none; }
"""
rep("""    #gk-top100 .gk-sort-dir-btn {
      font-family: inherit;""", css + """    #gk-top100 .gk-sort-dir-btn {
      font-family: inherit;""")

js = """
// ==================== "MORE" MENU + YEAR-BY-YEAR ====================
(function gkMoreMenu() {
  const wrap = document.getElementById("gk-more");
  const btn = document.getElementById("gk-more-btn");
  const menu = document.getElementById("gk-more-menu");
  if (!wrap || !btn || !menu) return;
  const items = () => Array.from(menu.querySelectorAll('[role="menuitem"]'));
  function open(focusIdx) {
    menu.hidden = false;
    btn.setAttribute("aria-expanded", "true");
    const it = items();
    if (typeof focusIdx === "number" && it.length) it[(focusIdx + it.length) % it.length].focus();
  }
  function close(refocus) {
    if (menu.hidden) return;
    menu.hidden = true;
    btn.setAttribute("aria-expanded", "false");
    if (refocus) btn.focus();
  }
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    if (menu.hidden) open(); else close(false);
  });
  btn.addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown") { e.preventDefault(); open(0); }
    else if (e.key === "ArrowUp") { e.preventDefault(); open(-1); }
  });
  menu.addEventListener("keydown", (e) => {
    const it = items();
    const i = it.indexOf(document.activeElement);
    if (e.key === "ArrowDown") { e.preventDefault(); it[(i + 1) % it.length].focus(); }
    else if (e.key === "ArrowUp") { e.preventDefault(); it[(i - 1 + it.length) % it.length].focus(); }
    else if (e.key === "Home") { e.preventDefault(); it[0].focus(); }
    else if (e.key === "End") { e.preventDefault(); it[it.length - 1].focus(); }
    else if (e.key === "Escape") { e.preventDefault(); close(true); }
    else if (e.key === "Tab") { close(false); }
  });
  menu.addEventListener("click", (e) => {
    if (e.target.closest('[role="menuitem"]')) close(false);
  });
  document.addEventListener("click", (e) => { if (!wrap.contains(e.target)) close(false); });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !menu.hidden) close(true); });
  wrap.addEventListener("focusout", (e) => {
    setTimeout(() => { if (!wrap.contains(document.activeElement)) close(false); }, 0);
  });

  // Year-by-Year view (integrated yearly embed)
  const ybBtn = document.getElementById("gk-yearbyyear-btn");
  const panel = document.getElementById("gk-yearbyyear");
  const back = document.getElementById("gk-yearbyyear-back");
  const root = document.getElementById("gk-top100");
  function ybOpen(updateHash) {
    if (!panel) return;
    if (typeof gkCloseEncyclopedia === "function") gkCloseEncyclopedia(true);
    if (typeof gkTournamentBack === "function" && root.classList.contains("gk-tournaments-open")) gkTournamentBack();
    root.classList.add("gk-yearbyyear-open");
    panel.hidden = false;
    if (updateHash !== false) { try { history.replaceState(null, "", "#gk-year-by-year"); } catch (e) {} }
    window.dispatchEvent(new Event("resize"));
    panel.scrollIntoView({ block: "start" });
  }
  function ybClose(keepScroll) {
    if (!panel || panel.hidden) return;
    root.classList.remove("gk-yearbyyear-open");
    panel.hidden = true;
    const cur = String(location.hash || "").replace(/^#/, "");
    if (cur === "gk-year-by-year" || /^(men\\/|women\\/)?(yearbook|river|records|check)/.test(cur)) {
      try { history.replaceState(null, "", location.pathname + location.search); } catch (e) {}
    }
    if (!keepScroll && ybBtn) root.scrollIntoView({ block: "start" });
  }
  if (ybBtn && panel) {
    if (ybBtn.tagName === "BUTTON") ybBtn.addEventListener("click", () => ybOpen(true));
    // Round 6: the Back button sits at the start of the Year-by-Year control row.
    // It is created here (it used to be above the section) and closes the view exactly as before,
    // clearing the yearbook hash; the page then reports the cleared hash to the parent frame.
    const backSlot = panel.querySelector('#es-topgk [data-tg="back-slot"]');
    if (backSlot && !back) {
      const nb = document.createElement("button");
      nb.type = "button"; nb.className = "gk-tournaments-back"; nb.id = "gk-yearbyyear-back";
      nb.innerHTML = "&#8592; Back";
      nb.setAttribute("aria-label", "Back to the all-time Top 100 list");
      backSlot.appendChild(nb);
      nb.addEventListener("click", () => ybClose(false));
    } else if (backSlot && back) {
      backSlot.appendChild(back);
    }
    if (back) back.addEventListener("click", () => ybClose(false));
    const tBtn = document.getElementById("gk-tournaments-btn");
    const eBtn = document.getElementById("gk-encyclopedia-btn");
    if (tBtn) tBtn.addEventListener("click", () => ybClose(true));
    if (eBtn) eBtn.addEventListener("click", () => ybClose(true));
    const cur = String(location.hash || "").replace(/^#/, "");
    if (cur === "gk-year-by-year" || /^(men\\/|women\\/)?(yearbook|river|records|check)/.test(cur)) ybOpen(false);
  }
})();
"""
rep("""
gkBindSortControls();""", js + """
gkBindSortControls();""")

# ---------- Dec 16: make the three "More" menu items identical ----------
# Leftover rule from the old standalone Tournaments button shrank #gk-tournaments-btn
# (font-size .82rem, padding-left/right .55rem). Remove it, then pin all three items to the same style.
rep("""    #gk-top100 #gk-tournaments-btn {
      font-size: 0.82rem;
      padding-left: 0.55rem;
      padding-right: 0.55rem;
    }
""", "")
rep("""    #gk-top100 .gk-more-item + .gk-more-item { border-top: 1px solid #ddd; }""",
"""    #gk-top100 .gk-more-item + .gk-more-item { border-top: 1px solid #ddd; }
    /* All three items (Tournaments, Year-by-Year, Encyclopedia) share padding, alignment, font and size. */
    #gk-top100 .gk-more-menu > .gk-more-item,
    #gk-top100 .gk-more-menu > #gk-tournaments-btn,
    #gk-top100 .gk-more-menu > #gk-yearbyyear-btn,
    #gk-top100 .gk-more-menu > #gk-encyclopedia-btn {
      display: flex !important;
      align-items: center !important;
      justify-content: flex-start !important;
      width: 100% !important;
      margin: 0 !important;
      padding: 0.6rem 0.9rem !important;
      font-family: inherit !important;
      font-size: 0.88rem !important;
      font-weight: 600 !important;
      line-height: 1.2 !important;
      letter-spacing: normal !important;
      text-align: left !important;
      text-transform: none !important;
      min-height: 40px !important;
    }
    @media (max-width: 520px) {
      #gk-top100 .gk-more-menu > .gk-more-item,
      #gk-top100 .gk-more-menu > #gk-tournaments-btn,
      #gk-top100 .gk-more-menu > #gk-yearbyyear-btn,
      #gk-top100 .gk-more-menu > #gk-encyclopedia-btn { min-height: 44px !important; font-size: 0.92rem !important; padding: 0.6rem 0.9rem !important; }
    }""")

if mode == "integrate":
    y = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "top-us-gk-tabs-real.html"), encoding="utf-8").read()
    # drop duplicate font links (top 100 already loads Playfair Display 700)
    import re
    y = re.sub(r'<link rel="preconnect" href="https://fonts.googleapis.com">\s*', '', y)
    y = y.replace('<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&display=swap" rel="stylesheet">', '')
    panel = """  <div class="gk-yearbyyear gk-tournaments" id="gk-yearbyyear" hidden>
""" + y + """
  </div>
"""
    rep("""  <div class="gk-encyclopedia gk-tournaments" id="gk-encyclopedia" hidden>""", panel + """  <div class="gk-encyclopedia gk-tournaments" id="gk-encyclopedia" hidden>""")

# ---------- extra Encyclopedia entries (Dec 17, 2026): yearbook goalkeepers missing from the Encyclopedia ----------
# reference/100-best-goalkeepers.txt is never edited; extra entries live in encyclopedia-extra.json and are appended
# to the end of the `players` array (ranks continue after 289). Entries are skipped if their rank already exists.
import json as _json
_extra_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "encyclopedia-extra.json")
if os.path.exists(_extra_path):
    _extra = _json.load(open(_extra_path, encoding="utf-8"))
    _pi = s.index("const players = [")
    _pj = s.index("\n];", _pi)
    _existing = s[_pi:_pj]
    _blocks = []
    for _e in _extra:
        if ("rank: %d," % _e["rank"]) in _existing:
            continue
        _lines = []
        for _k, _v in _e.items():
            if isinstance(_v, list):
                _lines.append("    %s: [\n%s\n    ]," % (_k, ",\n".join("      " + _json.dumps(_x, ensure_ascii=True) for _x in _v)))
            elif isinstance(_v, bool):
                _lines.append("    %s: %s," % (_k, "true" if _v else "false"))
            elif isinstance(_v, int):
                _lines.append("    %s: %d," % (_k, _v))
            else:
                _lines.append("    %s: %s," % (_k, _json.dumps(_v, ensure_ascii=True)))
        _blocks.append("  {\n" + "\n".join(_lines).rstrip(",") + "\n  }")
    if _blocks:
        s = s[:_pj] + ",\n" + ",\n".join(_blocks) + s[_pj:]

# ---------- Dec 18, 2026: field overrides for existing Encyclopedia entries (five no-photo GK cards) ----------
# reference/100-best-goalkeepers.txt is never edited; encyclopedia-overrides.json lists {rank, fullName, <fields to replace>}.
# Each override must match exactly one entry (by rank and fullName); only the listed fields are replaced.
# A listed nationalTeamExperience is inserted before `teams` when the base card has no such field.
_ovr_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "encyclopedia-overrides.json")
if os.path.exists(_ovr_path):
    import re as _re
    for _o in _json.load(open(_ovr_path, encoding="utf-8")):
        _pi = s.index("const players = [")
        _pj = s.index("\n];", _pi)
        _start = s.index("\n    rank: %d,\n" % _o["rank"], _pi, _pj)
        _end = s.index("\n  }", _start)
        _blk = s[_start:_end]
        assert ('fullName: %s,' % _json.dumps(_o["fullName"], ensure_ascii=True)) in _blk, _o["fullName"]
        for _k, _v in _o.items():
            if _k in ("rank", "fullName"):
                continue
            if isinstance(_v, bool):
                _new = "\n    %s: %s," % (_k, "true" if _v else "false")
                _pat = _re.compile(r"\n    " + _re.escape(_k) + r": (?:true|false),")
            else:
                _new = "\n    %s: %s," % (_k, _json.dumps(_v, ensure_ascii=True))
                if isinstance(_v, list):
                    _pat = _re.compile(r"\n    " + _re.escape(_k) + r": (?:\[[^\]]*\]|\"(?:[^\"\\]|\\.)*\"),")
                else:
                    _pat = _re.compile(r"\n    " + _re.escape(_k) + r": \"(?:[^\"\\]|\\.)*\",")
            _blk, _n = _pat.subn(lambda m: _new, _blk, count=1)
            # Dec 25, 2026: a base card without nationalTeamExperience (e.g. Lori Kats #250, Melissa Moore #252)
            # gets the field added in its standard slot, directly before `teams`.
            if _n == 0 and _k == "nationalTeamExperience" and not _re.search(r"\n    nationalTeamExperience:", _blk):
                _tm = _re.search(r"\n    teams:", _blk)
                assert _tm, (_o["fullName"], "teams")
                _blk = _blk[:_tm.start()] + _new + _blk[_tm.start():]
                _n = 1
            # Dec 26, 2026: a base card without photoSubtitle (e.g. Gretchen Zigante #278)
            # gets the field added directly after `photo`.
            if _n == 0 and _k == "photoSubtitle" and not _re.search(r"\n    photoSubtitle:", _blk):
                _ph = _re.search(r"\n    photo: \"(?:[^\"\\]|\\.)*\",", _blk)
                assert _ph, (_o["fullName"], "photo")
                _blk = _blk[:_ph.end()] + _new + _blk[_ph.end():]
                _n = 1
            # Dec 26, 2026: a base card without teams gets the field added in its standard slot, directly before bio.
            if _n == 0 and _k == "teams" and not _re.search(r"\n    teams:", _blk):
                _bio = _re.search(r"\n    bio:", _blk)
                assert _bio, (_o["fullName"], "bio")
                _blk = _blk[:_bio.start()] + _new + _blk[_bio.start():]
                _n = 1
            # Jan 1, 2027: a base card without deceased (e.g. Heinz Grett #237)
            # gets the field added in its standard slot, directly before hallOfFame.
            if _n == 0 and _k == "deceased" and not _re.search(r"\n    deceased:", _blk):
                _hof = _re.search(r"\n    hallOfFame:", _blk)
                assert _hof, (_o["fullName"], "deceased")
                _blk = _blk[:_hof.start()] + _new + _blk[_hof.start():]
                _n = 1
            assert _n == 1, (_o["fullName"], _k)
        s = s[:_start] + _blk + s[_end:]

# ---------- Dec 18, 2026: Top 100 pop-up card sizing inside the Squarespace auto-height iframe ----------
# In the iframe, window.innerHeight is the full iframe (page) height, so the card was sized to ~88-90% of the
# whole page: on phones it grew taller than the screen and kept growing. Use the visible height (--tg-vh, set by
# the embed helper from the parent window) when embedded; unchanged on the standalone page.
_ih_n = s.count("window.innerHeight")
assert _ih_n == 10, _ih_n
s = s.replace("window.innerHeight", "gkViewportH()")
s += """
<script>
/* Visible viewport height: inside the Squarespace iframe use the visible slice reported by the parent (--tg-vh). */
function gkViewportH() {
  try {
    var d = document.documentElement;
    if (d.classList.contains('tg-embedded')) {
      var v = parseFloat(d.style.getPropertyValue('--tg-vh'));
      if (v > 0) return v;
    }
  } catch (e) {}
  return window.innerHeight;
}
</script>
"""

# ---------- Dec 18, 2026: National Team Experience list, show 5 + expand/collapse ----------
# Keepers with more than 5 NT listings show the first 5 and an italic "Expand for Complete NT Listings"
# toggle; clicking shows all and the toggle reads "Collapse"; clicking again collapses.
_nt_old = """  const list = items.map(item => ("<li>" + (item) + "</li>")).join('');
  return ("\\n          <dt>National Team Experience</dt>\\n          <dd><ul class=\\"gk-nt-exp-list\\">" + (list) + "</ul></dd>");"""
assert s.count(_nt_old) == 1, s.count(_nt_old)
_nt_new = """  const gkNtShown = gkNtStandoutIndexes(player, items);
  const list = items.map((item, i) => ("<li" + (items.length > 5 && !gkNtShown.has(i) ? " class=\\"gk-nt-extra\\" hidden" : "") + ">" + (item) + "</li>")).join('');
  const toggle = items.length > 5 ? "<button type=\\"button\\" class=\\"gk-nt-toggle\\" data-gk-nt-toggle aria-expanded=\\"false\\">Expand for Complete NT Listings</button>" : "";
  return ("\\n          <dt>National Team Experience</dt>\\n          <dd><ul class=\\"gk-nt-exp-list\\">" + (list) + "</ul>" + toggle + "</dd>");"""
s = s.replace(_nt_old, _nt_new)
s += """
<style>
/* National Team Experience: expand/collapse toggle (keepers with more than 5 listings) */
.gk-modal-stats .gk-nt-exp-list li.gk-nt-extra[hidden] { display: none; }
.gk-modal-stats .gk-nt-toggle {
  display: block; margin: 0.3rem 0 0; padding: 0; border: 0; background: none; cursor: pointer;
  font-family: inherit; font-size: 0.9em; font-style: italic; font-weight: 400; color: var(--gk-accent, #005689);
  text-align: left; -webkit-tap-highlight-color: transparent;
}
.gk-modal-stats .gk-nt-toggle:hover, .gk-modal-stats .gk-nt-toggle:focus-visible { text-decoration: underline; }
</style>
<script>
document.addEventListener('click', function (e) {
  var btn = e.target && e.target.closest ? e.target.closest('[data-gk-nt-toggle]') : null;
  if (!btn) return;
  e.preventDefault(); e.stopPropagation();
  var dd = btn.parentElement;
  var expand = btn.getAttribute('aria-expanded') !== 'true';
  dd.querySelectorAll('li.gk-nt-extra').forEach(function (li) { li.hidden = !expand; });
  btn.setAttribute('aria-expanded', expand ? 'true' : 'false');
  btn.textContent = expand ? 'Collapse' : 'Expand for Complete NT Listings';
  window.__ntExpanded = window.__ntExpanded || {};
  var mr = btn.closest('.gk-modal-backdrop');
  var tt = mr ? mr.querySelector('.gk-modal-title') : null;
  if (tt) window.__ntExpanded[tt.textContent.trim()] = expand;
  var modal = btn.closest('.gk-modal-backdrop');
  if (modal) {
    try { if (typeof gkApplyInfoStatsScroll === 'function') gkApplyInfoStatsScroll(modal); } catch (err) {}
    try { if (typeof gkFixMobileModalLayout === 'function' && typeof gkIsMobileModal === 'function' && gkIsMobileModal()) gkFixMobileModalLayout(modal, 'info'); } catch (err) {}
  }
}, true);
</""" + """script>
"""

s += """
<script>
/* Dec 18 PM: collapsed National Team Experience shows each keeper's 5 standout entries (nt-standouts.json, keyed by rank,
   entries matched by exact text). Keepers not listed fall back to the first 5. Original order is kept either way. */
var GK_NT_STANDOUTS = {"1": ["1992 Olympics", "1994 World Cup", "1998 World Cup", "2000 Olympics", "2002 World Cup"], "2": ["2008 Olympics", "2011 World Cup", "2012 Olympics", "2015 World Cup", "2016 Olympics"], "3": ["2000 Olympics", "2006 World Cup", "2009 Confederations Cup", "2010 World Cup", "2014 World Cup"], "4": ["1995 World Cup", "1996 Olympics", "1999 World Cup", "2000 Olympics", "2004 Olympics"], "5": ["1990 World Cup", "1996 Olympics", "1998 World Cup", "2002 World Cup", "2006 World Cup"], "8": ["1990 World Cup", "1991 Gold Cup", "1993 Gold Cup", "1994 World Cup", "2002 World Cup"], "9": ["2008 Olympics", "2009 Confederations Cup", "2010 World Cup", "2014 World Cup", "2021 Gold Cup"], "10": ["2015 World Cup", "2016 Olympics", "2019 World Cup", "2023 World Cup", "2024 Olympics"], "16": ["Senior Caps: 9 (1994-2011)", "2003 Confederations Cup", "2006 World Cup", "2010 World Cup", "2011 Gold Cup"], "19": ["Senior Caps: 25 (2013-2022)", "2015 World Cup", "2016 Olympics (Alternate)", "2019 World Cup", "2004 U19 World Cup"], "20": ["Senior Caps: 22 (2002-2017)", "1999 U20 World Cup", "2011 Gold Cup", "2013 Gold Cup", "2014 World Cup"], "38": ["Senior Caps: 8 (1994-1998)", "1994 World Cup", "1995 Copa America", "1996 Gold Cup", "1998 World Cup"], "45": ["Senior Caps: 13 (1986-1990)", "1987 Pan-American Games", "1988 Olympics", "1990 World Cup Qualifying", "1990 World Cup"], "55": ["Senior Caps: 13 (2011-2024)", "2013 Gold Cup", "2021-2024 CONCACAF Nations League", "2021 Gold Cup", "2022 World Cup"], "58": ["Senior Caps: 55 (2021-2026)", "2021 Gold Cup", "2022 World Cup", "2025 Gold Cup", "2026 World Cup"], "60": ["Senior Caps: 8 (2012-2020)", "2013 Gold Cup", "2017 Gold Cup", "2018 World Cup Qualifying", "2021 Gold Cup"], "69": ["Senior Caps: 4 (1979-1985)", "1980 Olympic Qualifying", "1984 Olympics", "1986 World Cup Qualifying", "1979 Pan-American Games Qualifying"], "70": ["Senior Caps: 10 (2016-2024)", "2016 Copa America", "2018 World Cup Qualifying", "2021-2025 CONCACAF Nations League", "2022 World Cup"], "239": ["2011 World Cup (England)", "2012 Olympics (Great Britain)", "2015 World Cup (England)", "2017 Euro (England)", "2019 World Cup (England)"]};
function gkNtStandoutIndexes(player, items) {
  var shown = new Set();
  var pick = player && GK_NT_STANDOUTS[String(player.rank)];
  if (items.length > 5 && pick && pick.length) {
    pick.forEach(function (txt) {
      for (var i = 0; i < items.length; i++) {
        if (!shown.has(i) && String(items[i]).trim() === String(txt).trim()) { shown.add(i); break; }
      }
    });
  }
  if (shown.size !== 5) { shown = new Set(); for (var j = 0; j < Math.min(5, items.length); j++) shown.add(j); }
  return shown;
}
</script>
"""

# Dec 28, 2026: use the canonical name in the tournament roster; retain the reference alias for lookups.
rep('keepers: ["Svend Engedahl", "Leroy Franks", "Robert Burkhardt"]',
    'keepers: ["Svend Engedahl", "Leroy Franks", "Bob Burkard"]')

# Dec 30, 2026 (Billy): an estimated birth year is stored as "1964*" and shown with its asterisk.
rep("""+ (birthYear) + "</span>")""", """+ (birthYear) + (/\\d{4}\\*\\s*$/.test(String(player.birthDate)) ? '<span title="estimated but not confirmed">*</span>' : '') + "</span>")""")


# Jan 1, 2027 (Billy): card #237 is Heinz Grett, not Heine Grett; retain the old spelling as a lookup alias.
# encyclopedia-overrides.json still identifies the card by its name in the unchanged reference file.
rep('''    rank: 237,
    lastName: "Grett",
    fullName: "Heine Grett",''', '''    rank: 237,
    lastName: "Grett",
    fullName: "Heinz Grett",''')
rep('keepers: ["Gary de Long", "Heine Grett"]',
    'keepers: ["Gary de Long", "Heinz Grett"]')
rep('''    "Salomon Fontana": "Sal Fontana"
''', '''    "Salomon Fontana": "Sal Fontana",
    "Heine Grett": "Heinz Grett"
''')

# Dec 31, 2026: reuse the Encyclopedia card renderer inside the Rank River panel.
if mode == "integrate":
    start = s.index("function showModal(initialPlayer) {")
    end = s.index("\n}", start) + 2
    block = s[start:end]

    def modal_rep(a, b):
        global block
        assert block.count(a) == 1, (a, block.count(a))
        block = block.replace(a, b)

    modal_rep("function showModal(initialPlayer) {", "function showModal(initialPlayer, inlineHost) {")
    modal_rep("  gkLastSelectedRank = player.rank;\n  const prevOverflow = document.body.style.overflow;\n  document.body.style.overflow = 'hidden';",
              "  if (!inlineHost) gkLastSelectedRank = player.rank;\n  const prevOverflow = document.body.style.overflow;\n  if (!inlineHost) document.body.style.overflow = 'hidden';")
    modal_rep("  modal.className = 'gk-modal-backdrop';",
              "  modal.className = 'gk-modal-backdrop' + (inlineHost ? ' gk-river-inline' : '');")
    modal_rep("    document.body.style.overflow = prevOverflow;\n    if (!gkIsMobileModal()) gkLastSelectedRank = null;\n    gkApplyLastSelected();",
              "    if (!inlineHost) {\n      document.body.style.overflow = prevOverflow;\n      if (!gkIsMobileModal()) gkLastSelectedRank = null;\n      gkApplyLastSelected();\n    }")
    modal_rep("  document.body.appendChild(modal);",
              """  if (inlineHost) {
    modal.onclick = null;
    const inherited = getComputedStyle(document.body);
    const wrapper = document.createElement('div');
    wrapper.className = 'gk-river-inline-context';
    ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'lineHeight', 'color', 'letterSpacing', 'textAlign', 'textTransform', 'wordSpacing', 'whiteSpace'].forEach(function (prop) {
      wrapper.style[prop] = inherited[prop];
    });
    wrapper.appendChild(modal);
    inlineHost.appendChild(wrapper);
  } else document.body.appendChild(modal);""")
    modal_rep("  window.addEventListener('keydown', onKeyNav);",
              "  if (!inlineHost) window.addEventListener('keydown', onKeyNav);")
    modal_rep("  modal._gkKeyNavCleanup = () => window.removeEventListener('keydown', onKeyNav);",
              """  modal._gkKeyNavCleanup = () => window.removeEventListener('keydown', onKeyNav);
  if (inlineHost) modal._gkDispose = closeModal;""")
    s = s[:start] + block + s[end:]


    rep("    #gk-top100 button {", "    #gk-top100 button:not(:where(.gk-river-inline button)) {")
    old_css = """    #gk-top100 .gk-tournaments h2,
    #gk-top100 .gk-tournaments h3,
    #gk-top100 .gk-edition-kind,
    #gk-top100 .gk-tournaments-note,
    #gk-top100 .gk-tournaments p,
    #gk-top100 .gk-tournaments li,
    #gk-top100 .gk-tournaments button {"""
    new_css = ("," + chr(10)).join(
        ["    #gk-top100 .gk-tournaments " + t + ":not(:where(.gk-river-inline " + t + "))" for t in ["h2", "h3"]]
        + ["    #gk-top100 .gk-edition-kind", "    #gk-top100 .gk-tournaments-note"]
        + ["    #gk-top100 .gk-tournaments " + t + ":not(:where(.gk-river-inline " + t + "))" for t in ["p", "li", "button"]]
    ) + " {"
    rep(old_css, new_css)

# Jan 1, 2027: show Ted Breuer's full Adelphi team photo and the caption names beneath it.
rep("""  if (player && GK_STACKED_LAYOUT_RANKS[player.rank]) return false;""",
    """  if (player && GK_STACKED_LAYOUT_RANKS[player.rank]) return false;
  if (player && String(player.photo || '').endsWith('/photos/ted-breuer-adelphi-varsity-soccer-1960.jpg')) return false;""")

open(dst, "w", encoding="utf-8").write(s)
print("ok", mode, len(s.encode()))

