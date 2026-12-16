# Builds the yearly-only embed: template-real.html + data-block-real.txt + portraits-compact.json
#   -> ../top-us-gk-tabs-real.html and ../top-us-gk-tabs-real.txt (same content)
import os, shutil
here = os.path.dirname(os.path.abspath(__file__))
s = open(os.path.join(here, "template-real.html"), encoding="utf-8").read()
s = s.replace("<" + chr(92) + "/script>", "</" + "script>")
s = s.replace("__DATA__", open(os.path.join(here, "data-block-real.txt"), encoding="utf-8").read())
s = s.replace("__PORTRAITS__", open(os.path.join(here, "portraits-compact.json"), encoding="utf-8").read())
out = os.path.join(here, "..", "top-us-gk-tabs-real.html")
open(out, "w", encoding="utf-8").write(s)
shutil.copyfile(out, os.path.join(here, "..", "top-us-gk-tabs-real.txt"))
print("ok yearly", len(s.encode()))
