# Round 7: writes ../../data/checked.json into template-real.html, replacing the contents of
# Dec 21, 2026: also writes bio-review.json (AI bios to check list) into <script ... id="es-topgk-bioreview">.
# <script type="application/json" id="es-topgk-checked">...<\/script>. Idempotent.
import json, os
here = os.path.dirname(os.path.abspath(__file__))
src = os.path.join(here, "..", "..", "data", "checked.json")
d = json.load(open(src, encoding="utf-8")) if os.path.exists(src) else {}
_dc = d.get("discontinuityCleared") or {}
_inj = d.get("injured") or {}
_ret = d.get("retiredAfter") or {}
_mat = d.get("maternity") or {}
_mil = d.get("military") or {}
_brk = d.get("careerBreak") or {}
d = {"men": d.get("men", {}), "women": d.get("women", {}), "notes": d.get("notes") or {"men": {}, "women": {}}}  # Round 8: notes under Check columns
# Dec 27, 2026 (Billy, t623u): "clear bendik from Year-to-Year Discontinuity table" - rows dismissed from that table,
# kept in checked.json as "discontinuityCleared": {"men": {"2017": ["Joe Bendik"]}, "women": {}}.
d["discontinuityCleared"] = {"men": _dc.get("men") or {}, "women": _dc.get("women") or {}}
# Dec 27, 2026 (Billy, t628u): injury years (Rank River red dotted gap + medical cross; not counted in the Discontinuity table),
# kept in checked.json as "injured": {"men": {}, "women": {"2014": ["Adrianna Franch"]}}.
d["injured"] = {"men": _inj.get("men") or {}, "women": _inj.get("women") or {}}
# Dec 28, 2026 (Billy, t724u): "nick riggio retired after 1965 so his 1966 year shouldn't count" - retirement years,
# kept in checked.json as "retiredAfter": {"men": {"Nick Riggio": 1965}, "women": {}}. Years after the retirement year are not
# counted in the Year-to-Year Discontinuity table (not listed as rows; shown as "Ret." as a neighboring year, with no penalty).
d["retiredAfter"] = {"men": _ret.get("men") or {}, "women": _ret.get("women") or {}}
# Dec 28, 2026 (Billy, t770u): "bella bixby was out on maternity leave in 2025. we need another symbol for gks that do that but looks
# different from injury" - maternity-leave years, kept in checked.json as "maternity": {"men": {}, "women": {"Bella Bixby": [2025]}}.
# Rank River shows a purple heart badge on the selected keeper's gap spanning a maternity year; the Year-to-Year Discontinuity table
# does not list a maternity year, and shows it as "Mat." (not counted) as a neighboring year.
d["maternity"] = {"men": _mat.get("men") or {}, "women": _mat.get("women") or {}}
# Dec 28, 2026 (Billy, t123u): "we need a military service icon like the injury one for gene olaff's 1945 season" - military
# service years, kept in checked.json as "military": {"men": {"1945": ["Gene Olaff"]}, "women": {}} (keyed by year, like "injured").
# Rank River shows an olive-green star badge on the selected keeper's gap spanning a military service year; the Year-to-Year
# Discontinuity table does not list a military service year, and shows it as "Mil." (not counted) as a neighboring year.
d["military"] = {"men": _mil.get("men") or {}, "women": _mil.get("women") or {}}
# Dec 28, 2026 (Billy, t148u): career break years, keyed by year like "injured" and "military".
d["careerBreak"] = {"men": _brk.get("men") or {}, "women": _brk.get("women") or {}}
lut = json.dumps(d, ensure_ascii=False, sort_keys=True).replace("<", "\\u003c")
assert "</" + "script" not in lut
p = os.path.join(here, "template-real.html")
s = open(p, encoding="utf-8").read()
a = s.index('id="es-topgk-checked"'); a = s.index(">", a) + 1
import re
m = re.compile(r"\n?<\\?/" + "script>").search(s, a)
b = m.start()
s = s[:a] + "\n" + lut + "\n" + s[b:]
open(p, "w", encoding="utf-8").write(s)
print("ok checked embedded")

# Dec 21, 2026: embed bio-review.json (keepers with AI-written bios, for the Check tab "AI bios to check" table)
br = os.path.join(here, "bio-review.json")
if os.path.exists(br) and 'id="es-topgk-bioreview"' in open(p, encoding="utf-8").read():
    bd = json.load(open(br, encoding="utf-8"))
    blut = json.dumps(bd, ensure_ascii=False).replace("<", "\\u003c")
    s = open(p, encoding="utf-8").read()
    a = s.index('id="es-topgk-bioreview"'); a = s.index(">", a) + 1
    b = re.compile(r"\n?<\\?/script>").search(s, a).start()
    s = s[:a] + "\n" + blut + "\n" + s[b:]
    open(p, "w", encoding="utf-8").write(s)
    print("ok bio-review embedded", len(bd.get("keepers", [])))
