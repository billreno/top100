#!/usr/bin/env python3
"""Round 7: check keepers off (or undo) for the hidden Year-by-Year "Check" tab.

  python3 check.py --men 1974 "Mike Ivanow"        # check off
  python3 check.py --women 2019 "Alyssa Naeher"
  python3 check.py --men 1974 "Mike Ivanow" --uncheck
  python3 check.py --list                           # show everything checked off
  python3 check.py --list --men 1974                # show one year, with who is checked
  ... add --no-rebuild to skip running rebuild.sh

The name must be ranked in that year's top 15 (case/accent differences are accepted and
stored as the exact display name). Otherwise close spellings are suggested.
Updates data/checked.json, then runs rebuild.sh so the checked list is embedded in the outputs.
"""
import argparse, difflib, json, os, subprocess, sys, unicodedata

ROOT = os.path.dirname(os.path.abspath(__file__))
CHECKED = os.path.join(ROOT, "data", "checked.json")
YEARLY = os.path.join(ROOT, "by-year", "real-src", "data-block-real.txt")  # men + women yearly lists used by the page

def norm(t):
    t = unicodedata.normalize("NFD", str(t)).lower()
    return " ".join("".join(c for c in t if unicodedata.category(c) != "Mn").split())

def load_rankings():
    d = json.load(open(YEARLY, encoding="utf-8"))
    out = {"men": {}, "women": {}}
    for g in ("men", "women"):
        for e in d.get(g, []):
            out[g].setdefault(int(e["year"]), []).append((e.get("rank"), e.get("name")))
    return out

def load_checked():
    if not os.path.exists(CHECKED):
        return {"men": {}, "women": {}}
    d = json.load(open(CHECKED, encoding="utf-8"))
    return {"men": d.get("men", {}), "women": d.get("women", {})}

def save_checked(d):
    for g in ("men", "women"):
        d[g] = {y: sorted(set(v)) for y, v in d[g].items() if v}
        d[g] = dict(sorted(d[g].items(), key=lambda kv: int(kv[0])))
    os.makedirs(os.path.dirname(CHECKED), exist_ok=True)
    with open(CHECKED, "w", encoding="utf-8") as f:
        json.dump({"men": d["men"], "women": d["women"]}, f, ensure_ascii=False, indent=2)
        f.write("\n")

def main():
    ap = argparse.ArgumentParser(description="Check keepers off for the hidden Check tab.")
    gg = ap.add_mutually_exclusive_group()
    gg.add_argument("--men", action="store_true")
    gg.add_argument("--women", action="store_true")
    ap.add_argument("--uncheck", action="store_true", help="remove the check instead of adding it")
    ap.add_argument("--list", action="store_true", help="list checked-off keepers")
    ap.add_argument("--no-rebuild", action="store_true")
    ap.add_argument("rest", nargs="*", help="YEAR NAME")
    a = ap.parse_args()
    g = "women" if a.women else "men"
    R = load_rankings()
    C = load_checked()

    if a.list:
        if a.rest:
            y = int(a.rest[0])
            done = C[g].get(str(y), [])
            print(f"{g} {y}:")
            for r, n in sorted(R[g].get(y, []), key=lambda e: e[0] or 99):
                print(f"  {r:>2}. {n}{'  [checked]' if n in done else ''}")
            return 0
        any_ = False
        for gg2 in ("men", "women"):
            for y, names in C[gg2].items():
                for n in names:
                    print(f"{gg2} {y}: {n}"); any_ = True
        if not any_:
            print("nothing checked off")
        return 0

    if not (a.men or a.women):
        ap.error("give --men or --women")
    if len(a.rest) < 2:
        ap.error("give YEAR and NAME")
    y = int(a.rest[0]); name = " ".join(a.rest[1:])
    ranked = [n for r, n in sorted(R[g].get(y, []), key=lambda e: e[0] or 99) if n and (r or 99) <= 15]
    if not ranked:
        print(f"error: no {g} rankings for {y}", file=sys.stderr); return 2
    exact = [n for n in ranked if n == name] or [n for n in ranked if norm(n) == norm(name)]
    if not exact:
        sug = difflib.get_close_matches(norm(name), [norm(n) for n in ranked], n=5, cutoff=0.5)
        sugn = [n for n in ranked if norm(n) in sug]
        if not sugn:
            sugn = [n for n in ranked if any(w in norm(n) for w in norm(name).split() if len(w) > 2)]
        print(f'error: "{name}" is not ranked in the {g} top 15 of {y}.', file=sys.stderr)
        print("  ranked that year: " + "; ".join(ranked), file=sys.stderr)
        if sugn:
            print("  did you mean: " + "; ".join(sugn), file=sys.stderr)
        return 1
    real = exact[0]
    cur = C[g].setdefault(str(y), [])
    if a.uncheck:
        if real in cur: cur.remove(real); print(f"unchecked {g} {y}: {real}")
        else: print(f"was not checked {g} {y}: {real}")
    else:
        if real in cur: print(f"already checked {g} {y}: {real}")
        else: cur.append(real); print(f"checked {g} {y}: {real}")
    if not cur: C[g].pop(str(y), None)
    save_checked(C)
    if not a.no_rebuild:
        subprocess.run(["bash", os.path.join(ROOT, "rebuild.sh")], check=True)
    return 0

if __name__ == "__main__":
    sys.exit(main())
