# Builds the GitHub Pages index.html = index-prefix.txt + Squarespace block + index-suffix.txt.
# The Squarespace block is ../../100-best-goalkeepers-with-year-by-year.txt (the INTEGRATED output).
import os
here = os.path.dirname(os.path.abspath(__file__))
root = os.path.join(here, "..", "..")
pre = open(os.path.join(here, "index-prefix.txt"), encoding="utf-8").read()
suf = open(os.path.join(here, "index-suffix.txt"), encoding="utf-8").read()
sq = open(os.path.join(root, "100-best-goalkeepers-with-year-by-year.txt"), encoding="utf-8").read()
open(os.path.join(root, "index.html"), "w", encoding="utf-8").write(pre + sq + suf)
print("ok index")
