# Writes age-team.json into template-real.html, replacing the contents of
# <script type="application/json" id="es-topgk-ageteam">...<\/script>. Idempotent.
import os
here = os.path.dirname(os.path.abspath(__file__))
p = os.path.join(here, "template-real.html")
s = open(p, encoding="utf-8").read()
lut = open(os.path.join(here, "age-team.json"), encoding="utf-8").read().strip()
assert "</" + "script" not in lut
a = s.index('id="es-topgk-ageteam"'); a = s.index(">", a) + 1
b = s.index("</" + "script>", a)
s = s[:a] + "\n" + lut + "\n" + s[b:]
open(p, "w", encoding="utf-8").write(s)
print("ok age-team embedded")
