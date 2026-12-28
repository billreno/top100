#!/usr/bin/env python3
"""Round 7: check keepers off (or undo) for the hidden Year-by-Year "Check" tab.

  python3 check.py --men 1974 "Mike Ivanow"        # check off
  python3 check.py --women 2019 "Alyssa Naeher"
  python3 check.py --men 1974 "Mike Ivanow" --uncheck
  python3 check.py --list                           # show everything checked off
  python3 check.py --list --men 1974                # show one year, with who is checked
  python3 check.py --men 2025 --note "All good."    # Round 8: note under that Check column
  python3 check.py --women 2025 --clear-note        # remove that column's note
  python3 check.py --notes                          # show all column notes
  ... add --no-rebuild to skip running rebuild.sh

The name must be ranked in that year's top 15 (case/accent differences are accepted and
stored as the exact display name). Otherwise close spellings are suggested.
Updates data/checked.json, then runs rebuild.sh so the checked list is embedded in the outputs.

Round 8: notes live in data/checked.json under "notes": {"men": {"2025": "..."}, "women": {...}}.
A note is shown under that year/gender column in the Check tab, labelled with the column's 3 highest
unchecked ranks (computed by the page). Checking keepers off never removes notes.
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
    d = json.load(open(CHECKED, encoding="utf-8")) if os.path.exists(CHECKED) else {}
    notes = d.get("notes") or {}
    out = {"men": d.get("men", {}), "women": d.get("women", {}),
           "notes": {"men": dict(notes.get("men") or {}), "women": dict(notes.get("women") or {})}}
    # Dec 27, 2026 (t623u): keep rows dismissed from the Year-to-Year Discontinuity table across check.py saves.
    if "discontinuityCleared" in d:
        out["discontinuityCleared"] = d["discontinuityCleared"]
    # Dec 27, 2026 (t628u): keep injury years across check.py saves.
    if "injured" in d:
        out["injured"] = d["injured"]
    # Dec 28, 2026 (t724u): keep retirement years across check.py saves.
    if "retiredAfter" in d:
        out["retiredAfter"] = d["retiredAfter"]
    # Dec 28, 2026: keep maternity-leave years across check.py saves (previously dropped on save).
    if "maternity" in d:
        out["maternity"] = d["maternity"]
    # Dec 28, 2026 (t123u): keep military service years across check.py saves.
    if "military" in d:
        out["military"] = d["military"]
    # Dec 28, 2026 (t148u): keep career break years across check.py saves.
    if "careerBreak" in d:
        out["careerBreak"] = d["careerBreak"]
    return out

def save_checked(d):
    for g in ("men", "women"):
        d[g] = {y: sorted(set(v)) for y, v in d[g].items() if v}
        d[g] = dict(sorted(d[g].items(), key=lambda kv: int(kv[0])))
    notes = d.get("notes") or {}
    notes = {g: dict(sorted(((str(y), t) for y, t in (notes.get(g) or {}).items() if str(t).strip()),
                            key=lambda kv: int(kv[0]))) for g in ("men", "women")}
    os.makedirs(os.path.dirname(CHECKED), exist_ok=True)
    with open(CHECKED, "w", encoding="utf-8") as f:
        out = {"men": d["men"], "women": d["women"], "notes": notes}
        if "discontinuityCleared" in d:
            out["discontinuityCleared"] = d["discontinuityCleared"]
        if "injured" in d:
            out["injured"] = d["injured"]
        if "retiredAfter" in d:
            out["retiredAfter"] = d["retiredAfter"]
        if "maternity" in d:
            out["maternity"] = d["maternity"]
        if "military" in d:
            out["military"] = d["military"]
        if "careerBreak" in d:
            out["careerBreak"] = d["careerBreak"]
        json.dump(out, f, ensure_ascii=False, indent=2)
        f.write("\n")

def main():
    ap = argparse.ArgumentParser(description="Check keepers off for the hidden Check tab.")
    gg = ap.add_mutually_exclusive_group()
    gg.add_argument("--men", action="store_true")
    gg.add_argument("--women", action="store_true")
    ap.add_argument("--uncheck", action="store_true", help="remove the check instead of adding it")
    ap.add_argument("--list", action="store_true", help="list checked-off keepers")
    ap.add_argument("--no-rebuild", action="store_true")
    ap.add_argument("--note", metavar="TEXT", help="set the note shown under this year/gender column in the Check tab")
    ap.add_argument("--clear-note", action="store_true", help="remove the note for this year/gender column")
    ap.add_argument("--notes", action="store_true", help="show all column notes")
    ap.add_argument("rest", nargs="*", help="YEAR NAME")
    a = ap.parse_args()
    g = "women" if a.women else "men"
    R = load_rankings()
    C = load_checked()

    if a.notes:
        any_ = False
        for gg2 in ("men", "women"):
            for y, t in C["notes"][gg2].items():
                print(f"{gg2} {y}: {t}"); any_ = True
        if not any_:
            print("no notes")
        return 0

    if a.note is not None or a.clear_note:
        if a.note is not None and a.clear_note:
            ap.error("use either --note or --clear-note")
        if not (a.men or a.women):
            ap.error("give --men or --women")
        if len(a.rest) != 1 or not a.rest[0].isdigit():
            ap.error("give the YEAR, e.g. --men 2025 --note \"All good.\"")
        y = int(a.rest[0])
        if not R[g].get(y):
            print(f"error: no {g} rankings for {y}", file=sys.stderr); return 2
        if a.clear_note:
            if C["notes"][g].pop(str(y), None) is None:
                print(f"no note for {g} {y}"); return 0
            print(f"cleared note for {g} {y}")
        else:
            if not a.note.strip():
                ap.error("--note text is empty (use --clear-note to remove a note)")
            C["notes"][g][str(y)] = a.note.strip()
            print(f"note for {g} {y}: {a.note.strip()}")
        save_checked(C)
        if not a.no_rebuild:
            subprocess.run(["bash", os.path.join(ROOT, "rebuild.sh")], check=True)
        return 0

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
