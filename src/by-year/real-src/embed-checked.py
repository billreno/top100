# Round 7: writes ../../data/checked.json into template-real.html, replacing the contents of
# <script type="application/json" id="es-topgk-checked">...<\/script>. Idempotent.
import json, os
here = os.path.dirname(os.path.abspath(__file__))
src = os.path.join(here, "..", "..", "data", "checked.json")
d = json.load(open(src, encoding="utf-8")) if os.path.exists(src) else {}
d = {"men": d.get("men", {}), "women": d.get("women", {}), "notes": d.get("notes") or {"men": {}, "women": {}}}  # Round 8: notes under Check columns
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
