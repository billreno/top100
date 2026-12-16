base="/workspace/top-us-gk-mockups"
s=open(base+"/real-src/template-real.html").read()
s=s.replace("<" + chr(92) + "/script>", "</" + "script>")
s=s.replace("__DATA__", open(base+"/real-src/data-block-real.txt").read())
s=s.replace("__PORTRAITS__", open(base+"/real-src/portraits-compact.json").read())
open(base+"/top-us-gk-tabs-real.html","w").write(s)
print("ok", s.count(chr(92)+"/script"))
