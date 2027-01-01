# Builds data-block-real.weighted.txt (yearly rankings, weighted-average method) from the Excel
# 'm.yearly' sheet (men 1920-2012; the sheet was called 'yearly' before Dec 17, 2026), the Excel
# 'w.historic.rank' sheet (women 1982-2014, December rank of each year) and the published monthly CSVs
# (men 2013+, women 2015+).
# Paths are relative to this file's folder (by-year/real-src). Data lives in ../data.
# Needs: python3, openpyxl.
import sys, json, csv, openpyxl, re, collections, os
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from annual import annual, MIN_MONTHS
# Billy's decision (Dec 16): 15 keepers every year for men and women (no scaling).
N_FIXED = 15
def N_MEN(year): return N_FIXED
def N_WOMEN(year): return N_FIXED
BASE = os.path.join(HERE, '..', 'data') + os.sep

def norm(s): return re.sub(r'\s+', ' ', str(s).replace('\xa0', ' ')).strip()

# ---- 1. Excel yearly sheet (1920-2012), data_only ----
wb = openpyxl.load_workbook(BASE + 'alltimegkrank.xlsx', data_only=True)
# Billy (Dec 17, 2026): the sheet was renamed 'yearly' -> 'm.yearly' (same content).
rows = list(wb['m.yearly' if 'm.yearly' in wb.sheetnames else 'yearly'].iter_rows(values_only=True))
years = rows[0]
excel = []
ws_changes = []
for j in range(1, len(years)):
    y = int(years[j])
    for i in range(1, len(rows)):
        v = rows[i][j]
        if v is None or not str(v).strip(): continue
        nm = norm(v)
        if nm != v: ws_changes.append((y, rows[i][0], repr(v)))
        excel.append({'year': y, 'rank': int(rows[i][0]), 'name': nm})
excel.sort(key=lambda r: (r['year'], r['rank']))
json.dump(excel, open(os.path.join(HERE, 'yearly.rebuilt.json'), 'w'), indent=1, ensure_ascii=False)

# ---- 2. annual rankings from monthly sheets ----
men_recent, _, _ = annual(BASE + 'pub/USMNT_gid0.csv', N_MEN)
won_recent, won_full, _ = annual(BASE + 'pub/USWNT_gid838428733.csv', N_WOMEN)
won_full_all = won_full
# Billy's decision (Dec 16, 2026): remove Lainey Burdett from 2024 Women completely; everyone below moves up.
EXCLUDE = {('women', 2024, 'Lainey Burdett')}
# Billy (Dec 17, 2026): "karen bardsley needs to be removed and a new name needs to be added".
# Remove Karen Bardsley from every women's yearly list (1982-2026); the next ranked keeper moves in.
EXCLUDE_WOMEN_ALL_YEARS = {'Karen Bardsley'}
won_recent = {y: [s for s in won_full[y] if ('women', y, s[2]) not in EXCLUDE and s[2] not in EXCLUDE_WOMEN_ALL_YEARS][:N_WOMEN(y)] for y in won_recent}

# Billy's decision (Dec 16, 2026): 2021 Men, move Matt Turner to #1; Zack Steffen #2, Ethan Horvath #3 (#4-#15 unchanged).
# Billy's decision (Dec 16, 2026): 2020 Men, move Matt Turner over Zack Steffen: Turner #1, Steffen #2 (#3-#15 unchanged).
# Billy's decision (Dec 16, 2026): 2019 Men, move Ethan Horvath under Tim Melia: Steffen #1, Guzan #2, Melia #3, Horvath #4 (#5-#15 unchanged).
# Billy's decision (Dec 16, 2026): 2015 Women, move Hope Solo over Ashlyn Harris: Solo #1, Harris #2 (#3-#15 unchanged).
REORDER = {('men', 2021): ['Matt Turner', 'Zack Steffen', 'Ethan Horvath'],
           ('men', 2020): ['Matt Turner', 'Zack Steffen'],
           ('men', 2019): ['Zack Steffen', 'Brad Guzan', 'Tim Melia', 'Ethan Horvath'],
           ('men', 2016): ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Tyler Deric', 'Bill Hamid'],
           ('women', 2015): ['Hope Solo', 'Ashlyn Harris'],
           # Billy (t188u): put betos at 3 for 2016
           ('women', 2016): ['Alyssa Naeher', 'Ashlyn Harris', 'Michelle Betos'],
           # Billy (t185u): put harris over franch for the number two spot (2018)
           # Billy (Dec 18, 2026): "move kingsbury to 4 for 2018 and clear her".
           # 2018 Women: Aubrey Kingsbury (then #6) to #4; Katie Fraine (#4) to #5, Haley Kopmeyer (#5) to #6; #1-#3 and #7-#15 unchanged
           ('women', 2018): ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Aubrey Kingsbury'],
           # Billy (Dec 19, 2026): "move fraine down to 10 in 2017. clear kopmeyer at 4. cameron at 5. clear her."
           # 2017 Women: Haley Kopmeyer (then #5) to #4, Brittany Cameron (then #7) to #5; Katie Fraine (then #4) to #10;
           # Gay, Stout, Betos, Barnhart fill #6-#9 and #11-#15 keep their relative order
           ('women', 2017): ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Brittany Cameron',
                             'Adelaide Gay', 'Libby Stout', 'Michelle Betos', 'Nicole Barnhart', 'Katie Fraine'],
           # Billy (Dec 18, 2026): "put franch at 4 for 2020 and clear her." and "move betos to 8 for 2020".
           # 2020 Women: Adrianna Franch (then #5) to #4; Michelle Betos (then #4) to #8; Heaberlin, Lindsey Harris and
           # Eckerstrom each move up one (#5-#7); #1-#3 and #9-#15 unchanged
           ('women', 2020): ['Aubrey Kingsbury', 'Alyssa Naeher', 'Jane Campbell', 'Adrianna Franch',
                             'Bryane Heaberlin', 'Lindsey Harris', 'Britt Eckerstrom', 'Michelle Betos'],
           # Billy (Dec 18, 2026): "move fraine on 2019 to 15" and "harris should be 4 for 2019. clear her."
           # 2019 Women: Ashlyn Harris (then #6) to #4; Katie Fraine (then #4) to #15; Betos, Eckerstrom, Dorsey,
           # Campbell, Lindsey Harris, Baldwin, Kopmeyer, Dolan, Heaberlin, Barnhart fill #5-#14 in relative order
           ('women', 2019): ['Alyssa Naeher', 'Aubrey Kingsbury', 'Adrianna Franch', 'Ashlyn Harris',
                             'Michelle Betos', 'Britt Eckerstrom', 'Megan Dorsey', 'Jane Campbell',
                             'Lindsey Harris', 'Audrey Baldwin', 'Haley Kopmeyer', 'Emily Dolan',
                             'Bryane Heaberlin', 'Nicole Barnhart', 'Katie Fraine'],
           # Billy (Dec 17, 2026): "put solo number one for 2014"
           ('women', 2014): ['Hope Solo', 'Alyssa Naeher'],
           # Billy (Dec 17, 2026): "bump barnhart over harris in 2013"
           ('women', 2013): ['Hope Solo', 'Nicole Barnhart', 'Alyssa Naeher'],  # t172u: Barnhart #2
           # Billy (t171u/t179u): Naeher and Harris should be beneath Barnhart/Loyden for 2012 women
           ('women', 2012): ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Alyssa Naeher', 'Ashlyn Harris'],
           # Billy (Dec 17, 2026): 2011 Women, put Jillian Loyden at #3 (Harris #4, Naeher #5; #1-#2 and #6-#15 unchanged)
           ('women', 2011): ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden'],
           # Billy (t181u): 2000 women should have mullinix number one
           ('women', 2000): ['Siri Mullinix'],
           # Billy (Dec 17, 2026): 1998 Women, put Tracy Noonan at #2 (Webber #3, Mead #4; #1 and #5-#15 unchanged)
           ('women', 1998): ['Briana Scurry', 'Tracy Noonan'],
           # Billy (Dec 17, 2026): 1999 Women, Saskia Webber #2 and Tracy Noonan #3 (Jen Mead moves to #4); #1 and #5-#15 unchanged
           ('women', 1999): ['Briana Scurry', 'Saskia Webber', 'Tracy Noonan'],
           # Billy (t187u): 1993 women should be webber first then harvey
           ('women', 1993): ['Saskia Webber', 'Mary Harvey'],
           # Billy (t194u): 92 women should be harvey / griffin 1/2
           ('women', 1992): ['Mary Harvey', 'Amy Griffin'],
           # t197u/t198u: unclear scurry and move her to 5 (Billy meant 2002, not 1992)
           # t206u: reorganize 2002 women (Luckenbill, Beene, Mullinix, Moore, Scurry); WUSA keepers ahead of college keepers
           ('women', 2002): ['Kristin Luckenbill', 'LaKeysia Beene', 'Siri Mullinix', 'Melissa Moore', 'Briana Scurry',
                             'Jaime Pagliarulo', 'Dawn Greathouse', 'Tracy Noonan', 'Melanie Wilson', 'Hope Solo',
                             'Nicole Barnhart', 'Jenni Branam'],
           # Billy (t203u): "yeah beene at 1 and then clear her" (2001 women); rest keep relative order
           ('women', 2001): ['LaKeysia Beene'],
           # Billy (Dec 17, 2026): "can bump branam under luckebill for 2008"
           ('women', 2008): ['Hope Solo', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam',
                             'Valerie Henderson', 'Alyssa Naeher', 'Ashlyn Harris'],  # Billy (Dec 18, 2026): Henderson #5, Naeher #6, Harris #7
           # Billy (Dec 17, 2026): "move surry up to 4 for 2007"
           ('women', 2007): ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Jenni Branam'],  # t183u: Scurry #2
           # Billy (Dec 18, 2026): 2007 Women, Barnhart #3, Branam #4, Luckenbill #5, Henderson #6, Naeher #7, Loyden #8 (Solo #1, Scurry #2; the rest keep relative order)
           ('women', 2007): ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Valerie Henderson', 'Alyssa Naeher', 'Jillian Loyden'],
           # Billy (Dec 16, 2026): "i want friedel to be the number two from 2007-2011" (Excel-sourced years)
           # Billy (Dec 17, 2026): 2012 Men, put Brad Friedel over Nick Rimando: Howard #1, Guzan #2, Friedel #3, Rimando #4 (#5-#15 unchanged)
           ('men', 2012): ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando'],
           ('men', 2011): ['Tim Howard', 'Brad Friedel'],
           # Billy (Dec 17, 2026): 2010 Men, Brad Guzan #3 and Kevin Hartman #4 (Rimando and the rest shift down in relative order)
           ('men', 2010): ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Kevin Hartman'],
           ('men', 2009): ['Tim Howard', 'Brad Friedel'],
           ('men', 2008): ['Tim Howard', 'Brad Friedel'],
           ('men', 2007): ['Tim Howard', 'Brad Friedel'],
           # Billy (Dec 16, 2026): "put friedel over howard in 2005 and put keller over howard from 2004 and before"
           ('men', 2005): ['Brad Friedel', 'Tim Howard'],
           ('men', 2004): ['Brad Friedel', 'Kasey Keller', 'Tim Howard'],
           ('men', 2003): ['Brad Friedel', 'Kasey Keller', 'Tim Howard'],
           ('men', 2002): ['Brad Friedel', 'Kasey Keller', 'Tim Howard'],
           # Billy (Dec 17, 2026): "put keller over friedel in 2000"
           ('men', 2000): ['Kasey Keller', 'Brad Friedel', 'Tony Meola'],  # Billy (Dec 17, 2026): "put meola at number 3 for 2000"
           # Billy (Dec 17, 2026): "put keller over friedel in 1999"
           ('men', 1999): ['Kasey Keller', 'Brad Friedel']}
# Billy (Dec 17, 2026): "kasey keller should always be over friedel before 2000".
# 1989-1998 Men had Friedel #1, Keller #2; Keller now #1, Friedel #2 (#3-#15 unchanged).
for _y in range(1989, 1999):
    REORDER[('men', _y)] = ['Kasey Keller', 'Brad Friedel']
# Billy (t186u): "1993 should be meola then friedel for 1/2." (overrides the Keller-over-Friedel rule for 1993 Men only)
REORDER[('men', 1993)] = ['Tony Meola', 'Brad Friedel', 'Kasey Keller']
# Billy (t189u): "1992 should be meola / dodd. keller should be below friedel" (overrides the Keller-over-Friedel rule for 1992 Men only)
REORDER[('men', 1992)] = ['Tony Meola', 'Mark Dodd', 'Brad Friedel', 'Kasey Keller']
# Billy (t200u): "1991 top 3 should be meola/dodd/keller" (overrides the Keller-over-Friedel rule for 1991 Men only)
REORDER[('men', 1991)] = ['Tony Meola', 'Mark Dodd', 'Kasey Keller']
# Billy (t207u): "1990 men meola should be 1 ... vanole 2 ... keller 3" (overrides the Keller-over-Friedel rule for 1990 Men only)
REORDER[('men', 1990)] = ['Tony Meola', 'David Vanole', 'Kasey Keller']
# Billy (Dec 17, 2026): 1989 Men, Tony Meola #1 and David Vanole #2 (Keller #3, Friedel #4; #5-#15 unchanged). Not cleared.
REORDER[('men', 1989)] = ['Tony Meola', 'David Vanole']
# Billy (Dec 17, 2026): "1988 should be meola then vanole 1/2. clear them" (1988 Men: Tony Meola #1, David Vanole #2; the rest keep relative order)
REORDER[('men', 1988)] = ['Tony Meola', 'David Vanole']
# Billy (Dec 17, 2026): "griffin should be number one for 1988. clear her" (1988 Women: Amy Griffin #1; the rest keep relative order)
REORDER[('women', 1988)] = ['Amy Griffin']
# Billy (Dec 17, 2026): "drop 2025 bixby to 12. clear tullis-joyce and dickey" (2025 Women: Bella Bixby #12; the rest keep relative order)
REORDER[('women', 2025)] = ['Aubrey Kingsbury', 'Mandy McGlynn', 'Jane Campbell', 'Phallon Tullis-Joyce', 'Claudia Dickey',
                           'Alyssa Naeher', 'Casey Murphy', 'Angelina Anderson', 'Jordan Silkowitz', 'Jordyn Bloomer',
                           'Katie Atkinson', 'Bella Bixby']
# Billy (Dec 17, 2026): "drop 2024 josh cohen to 12. clear willis/steffen/brady/celentano." (2024 Men: Josh Cohen #12; the rest keep relative order)
REORDER[('men', 2024)] = ['Matt Turner', 'Ethan Horvath', 'Brad Stuver', 'Joe Willis', 'Zack Steffen', 'Chris Brady',
                         'Roman Celentano', 'Tyler Miller', 'Zac MacMath', 'Drake Callender', 'Matt Freese', 'Josh Cohen']
# Billy (t79u, Dec 18, 2026): "move slonina to 15 for 2025" (2025 Men: Gabriel Slonina #5 -> #15; the rest keep relative order). Not cleared.
REORDER[('men', 2025)] = ['Matt Turner', 'Zack Steffen', 'Ethan Horvath', 'Joe Willis', 'Matt Freese', 'Chris Brady',
                         'Roman Celentano', 'Brad Stuver', 'John McCarthy', 'Josh Cohen', 'Bill Hamid',
                         'Jonathan Klinsmann', 'Stefan Frei', 'Carlos dos Santos', 'Gabriel Slonina']
# Billy (t80u, Dec 18, 2026): 1985 Men 1-15 = Mausser, DuBose, Brcic, Gorsek, Harris, Nogueira, Mayer, Gettemeier, Johns,
# Cioffi, Vanole, Swanner, Duback, Radovich, Dodd. Cleared the first 9.
REORDER[('men', 1985)] = ['Arnie Mausser', 'Winston DuBose', 'David Brcic', 'Jim Gorsek', 'Tim Harris', 'Victor Nogueira',
                         'Alan Mayer', 'Ed Gettemeier', 'P.J. Johns', 'Lou Cioffi', 'David Vanole', 'Jamie Swanner',
                         'Jeff Duback', 'Dragan Radovich', 'Mark Dodd']
def _reorder(lst, order):
    names = [s[2] for s in lst]
    assert all(n in names[:len(order)] or n in names for n in order), (order, names)
    top = [next(s for s in lst if s[2] == n) for n in order]
    return top + [s for s in lst if s[2] not in order]
for (g, y), order in REORDER.items():
    if g == 'men' and y in men_recent:
        men_recent[y] = _reorder(men_recent[y], order)[:N_MEN(y)]
    if g == 'women' and y in won_recent:
        won_recent[y] = _reorder(won_recent[y], order)[:N_WOMEN(y)]

# ---- 3. apply N rule to 1920-2012 and merge ----
by_year = collections.defaultdict(list)
for r in excel: by_year[r['year']].append(r)
# Permanent reorders for Excel-sourced men's years (1920-2012): move the named keepers to the top in this order,
# everyone else keeps their existing relative order; ranks are renumbered.
for (g, y), order in REORDER.items():
    if g == 'men' and y in by_year and y not in men_recent:
        lst = sorted(by_year[y], key=lambda r: r['rank'])
        names = [r['name'] for r in lst]
        assert all(n in names for n in order), (y, order, names)
        top = [next(r for r in lst if r['name'] == n) for n in order]
        lst = top + [r for r in lst if r['name'] not in order]
        for i, r in enumerate(lst): r['rank'] = i + 1
        by_year[y] = lst
# Billy (Dec 17, 2026): "1995 justin bryant should be listed at 15. remove matt reis".
# Remove the named keeper from that men's year; everyone below moves up one, and the named keeper goes in at the given rank.
REPLACE_MEN = {(1995, 'Matt Reis'): (15, 'Justin Bryant')}
for (y, gone), (rk, new) in REPLACE_MEN.items():
    lst = sorted(by_year[y], key=lambda r: r['rank'])
    names = [r['name'] for r in lst]
    if gone in names:
        lst = [r for r in lst if r['name'] != gone]
        lst.insert(rk - 1, {'year': y, 'rank': rk, 'name': new})
        for i, r in enumerate(lst): r['rank'] = i + 1
        by_year[y] = lst
# Billy (Dec 18, 2026): 2009 Men, "put marcus hahnemann at 5 ... zach thornton at 6 ... busch at 7 ... keller at 8"
# and "remove dan kennedy from 2009 (injured)". Dan Kennedy leaves the list and Zach Thornton (not previously listed) comes in;
# the list is then set to this order (others keep their relative order). Applied last for the Excel-sourced men's years.
_lst = sorted([r for r in by_year[2009] if r['rank'] <= 15], key=lambda r: r['rank'])
_lst = [r for r in _lst if r['name'] != 'Dan Kennedy']
if 'Zach Thornton' not in [r['name'] for r in _lst]:
    _lst.append({'year': 2009, 'rank': 16, 'name': 'Zach Thornton'})
_order = ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Nick Rimando', 'Marcus Hahnemann', 'Zach Thornton', 'Jon Busch', 'Kasey Keller']
_names = [r['name'] for r in _lst]
assert all(n in _names for n in _order), (_order, _names)
_lst = [next(r for r in _lst if r['name'] == n) for n in _order] + [r for r in _lst if r['name'] not in _order]
assert len(_lst) == 15 and len(set(r['name'] for r in _lst)) == 15, _lst
for i, r in enumerate(_lst): r['rank'] = i + 1
by_year[2009] = _lst
# Billy (Dec 18, 2026): 1987 Men, "kasey keller needs to move to 15 for 1987" and "vanole is number one. clear him."
# Kasey Keller moves to #15 and everyone else moves up one in the same relative order; David Vanole is #1.
# Applied last for the Excel-sourced men's years.
_lst = sorted([r for r in by_year[1987] if r['rank'] <= 15], key=lambda r: r['rank'])
assert 'Kasey Keller' in [r['name'] for r in _lst], _lst
_lst = [r for r in _lst if r['name'] != 'Kasey Keller'] + [r for r in _lst if r['name'] == 'Kasey Keller']
assert _lst[0]['name'] == 'David Vanole', _lst
for i, r in enumerate(_lst): r['rank'] = i + 1
by_year[1987] = _lst

# Billy (Dec 19, 2026, t211u): 2016 Men, "remove deric/dykstra. move everyone up accordingly. add evan bush and brian rowe".
# Tyler Deric and Andrew Dykstra leave the list; everyone else keeps their relative order and moves up; Evan Bush and
# Brian Rowe go in at the bottom.
# Billy (t212u-t214u): "move frei to 4. clear him. yarbrough at 5. clear him. bingham at 6. clear him.", "rimano 7. clear him.",
# "hamid/melia at 8/9. clear them." Final 2016 Men: Guzan, Howard, Robles, Frei, Yarbrough, Bingham, Rimando, Hamid, Melia,
# then the remaining keepers (Maurer, Willis, Clark, Horwath) in their existing relative order, then Bush #14, Rowe #15.
# Applied after the 2016 Men REORDER.
_lst = [s for s in men_recent[2016] if s[2] not in ('Tyler Deric', 'Andrew Dykstra')]
assert len(_lst) == 13 and not any(s[2] in ('Evan Bush', 'Brian Rowe') for s in _lst), men_recent[2016]
_lst = _lst + [(None, None, 'Evan Bush'), (None, None, 'Brian Rowe')]
_top = ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Stefan Frei', 'William Yarbrough', 'David Bingham', 'Nick Rimando',
        'Bill Hamid', 'Tim Melia']
assert all(n in [s[2] for s in _lst] for n in _top), _lst
men_recent[2016] = [next(s for s in _lst if s[2] == n) for n in _top] + [s for s in _lst if s[2] not in _top]
assert [s[2] for s in men_recent[2016]] == ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Stefan Frei', 'William Yarbrough',
    'David Bingham', 'Nick Rimando', 'Bill Hamid', 'Tim Melia', 'Jimmy Maurer', 'Joe Willis', 'Steve Clark', 'Alex Horwath',
    'Evan Bush', 'Brian Rowe'], men_recent[2016]

# Billy (Dec 19, 2026, t218u): 1982 Men, "1 dubose 2 brcic 3 mausser 4 nogueira 5 rigby 6 mayer 7 messing", "clear those 7".
# #1-#7 set to this order; #8-#15 = the remaining keepers in their existing relative order. All seven were already listed.
_top = ['Winston DuBose', 'David Brcic', 'Arnie Mausser', 'Victor Nogueira', 'Bob Rigby', 'Alan Mayer', 'Shep Messing']
_lst = sorted([r for r in by_year[1982] if r['rank'] <= 15], key=lambda r: r['rank'])
assert all(n in [r['name'] for r in _lst] for n in _top), _lst
_lst = [next(r for r in _lst if r['name'] == n) for n in _top] + [r for r in _lst if r['name'] not in _top]
for i, r in enumerate(_lst): r['rank'] = i + 1
by_year[1982] = _lst

# Billy (Dec 19, 2026, t225u): 2015 Men full 1-15: "1 guzan 2 howard 3 robles 4 rimando 5 yarbrough 6 friedel 7 frei
# 8 clark 9 melia 10 deric 11 hamid 12 seitz 13 bush 14 rowe 15 shuttleworth", "clear all 15".
# Tim Melia (in the 2015 Men Consider note) comes in; Joe Willis (was #15) leaves the list.
_top = ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Nick Rimando', 'William Yarbrough', 'Brad Friedel', 'Stefan Frei',
        'Steve Clark', 'Tim Melia', 'Tyler Deric', 'Bill Hamid', 'Chris Seitz', 'Evan Bush', 'Brian Rowe',
        'Bobby Shuttleworth']
_by = {s[2]: s for s in men_recent[2015]}
men_recent[2015] = [_by.get(n, (None, None, n)) for n in _top]

# Billy (Dec 19, 2026, t246u): 1981 Men, "1 mausser 2 dubose 3 messing 4 brcic 5 mayer 6 rigby 7 gorsek", "clear the 7".
# #1-#7 set to this order; #8-#15 = Jim May, Tad DeLorm, Dragan Radovich, Bill Mishalow, Lou Cioffi, Gary Allison,
# Marine Cano, Paul Coffee (unchanged). All seven were already listed.
_top = ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Jim Gorsek']
_lst = sorted([r for r in by_year[1981] if r['rank'] <= 15], key=lambda r: r['rank'])
assert all(n in [r['name'] for r in _lst] for n in _top), _lst
_lst = [next(r for r in _lst if r['name'] == n) for n in _top] + [r for r in _lst if r['name'] not in _top]
for i, r in enumerate(_lst): r['rank'] = i + 1
by_year[1981] = _lst

men = []
for y in sorted(by_year):
    men += [dict(r) for r in by_year[y] if r['rank'] <= N_MEN(y)]
for y in sorted(men_recent):
    men += [{'year': y, 'rank': i + 1, 'name': s[2]} for i, s in enumerate(men_recent[y])]
# ---- 3b. women 1980-1981 (researched AIAW/collegiate top-15 lists, Dec 18, 2026) ----
WOMEN_1980_1981 = {1980: ['Lori Kats', 'Joan Schockow', 'Mary Lou Breen', "Kelly O'Dell", 'Molly Current', 'Patti Cox', 'Kelly Tuller', 'Ann Diamond', 'Alex Smith', 'Robyn Waltz', 'Roxann Donatini', 'Priscilla Duffy', 'Janet Judge', 'Nancy Choate', 'Susan Dempf'], 1981: ['Mary Lou Breen', 'Marianne Johnson', 'Joan Schockow', 'Robyn Waltz', "Kelly O'Dell", 'Patti Cox', 'Cindy Hickel', 'Barb Mahon', 'Roxann Donatini', 'Alex Smith', 'Grace Cucchissi', 'Terry Perrault', 'Molly Current', 'Estey Ticknor', 'Melanie Moreau']}

# ---- 4. women 1982-2014 from the Excel 'w.historic.rank' sheet (Billy, Dec 17, 2026) ----
# Header row has 'goalkeeper', 'rating', 'b.mon', 'b.year', 'r.mon', 'r.year', then one column per
# December (2015-12 back to 1982-12) holding that keeper's rank ('x' = not ranked). A second block of
# columns (to the right) holds each keeper's rating at the same Decembers. The yearly list is the top 15
# by December rank; a tied rank is broken by the higher December rating, then name (A-Z).
# 2015+ stays computed from the monthly CSVs.
import datetime
wrows = [list(r) for r in wb['w.historic.rank'].iter_rows(values_only=True)]
whi = [i for i, r in enumerate(wrows) if 'goalkeeper' in r][0]
wh = wrows[whi]
wgi = wh.index('goalkeeper')
dec_cols = [(j, v.year) for j, v in enumerate(wh) if isinstance(v, datetime.datetime) and v.month == 12]
# rating columns: same December labels further right, in the same order
rating_col = {}
for j, v in enumerate(wh):
    if isinstance(v, datetime.datetime) and v.month == 12:
        rating_col.setdefault(v.year, []).append(j)
won_hist = {}
won_hist_full = {}
for j, y in dec_cols:
    if y > 2014 or j != rating_col[y][0]: continue
    rc = rating_col[y][1] if len(rating_col[y]) > 1 else None
    lst = []
    for r in wrows[whi + 1:]:
        if not r[wgi] or j >= len(r): continue
        v = r[j]
        if not isinstance(v, (int, float)): continue
        rt = r[rc] if rc is not None and rc < len(r) and isinstance(r[rc], (int, float)) else 0
        lst.append((v, -rt, norm(r[wgi])))
    lst.sort()
    won_hist_full[y] = [n for _, _, n in lst]
    won_hist[y] = [n for n in won_hist_full[y] if n not in EXCLUDE_WOMEN_ALL_YEARS][:N_WOMEN(y)]
assert sorted(won_hist) == list(range(1982, 2015)), sorted(won_hist)
# Permanent reorders for Excel-sourced women's years (1982-2014): named keepers to the top in this order,
# everyone else keeps their relative order.
for (g, y), order in REORDER.items():
    if g == 'women' and y in won_hist:
        names = won_hist[y]
        assert all(n in names for n in order), (y, order, names)
        won_hist[y] = order + [n for n in names if n not in order]
# Billy (Dec 17, 2026): "add Briana Scurry to the fifteen slot for 2008-2010 and remove whoever you think has the weakest case".
# Remove the named keeper from that women's year (1982-2014 Excel-sourced); everyone below moves up one, and the new keeper goes in at the given rank.
REPLACE_WOMEN = {(2008, 'Michelle Betos'): (15, 'Briana Scurry'),
                 (2009, 'Robyn Jones'): (15, 'Briana Scurry'),
                 (2010, 'Kelsey Davis'): (15, 'Briana Scurry')}
for (y, gone), (rk, new) in REPLACE_WOMEN.items():
    lst = list(won_hist[y])
    assert gone in lst and new not in lst, (y, gone, new, lst)
    lst.remove(gone)
    lst.insert(rk - 1, new)
    won_hist[y] = lst
# Billy (t190u-t193u): 2003 Women top 4 = Briana Scurry, Siri Mullinix, LaKeysia Beene, Hope Solo.
# Beene was not in the 2003 top 15; add her and drop #15 Allison Whitworth (weakest case), then set the top 4.
if 'LaKeysia Beene' not in won_hist[2003]:
    assert won_hist[2003][-1] == 'Allison Whitworth', won_hist[2003]
    won_hist[2003] = won_hist[2003][:-1] + ['LaKeysia Beene']
_o = ['Briana Scurry', 'Siri Mullinix', 'LaKeysia Beene', 'Hope Solo']
won_hist[2003] = _o + [n for n in won_hist[2003] if n not in _o]
assert len(won_hist[2003]) == 15 and len(set(won_hist[2003])) == 15, won_hist[2003]

# Billy (Dec 17, 2026): "i'm going to tell you to add some gks at certain slots. i know this will bump someone out of the
# top 15. just remove whoever you think has the weakest case to be there." Drops chosen: bottom/borderline keepers with the
# least  case that year (see HANDOFF section 30). Place the named keepers at the given slots (in slot order); the dropped
# keepers leave the list; everyone else keeps their relative order and fills the remaining slots.
SLOT_WOMEN = {
    2006: {'slots': {10: 'Aly Winget'}, 'drop': ['Robyn Jones']},
    # t181u: Mullinix moved to #1, so Billy's Webber slot shifts from #2 to #3; Fahey stays #8.
    2000: {'slots': {3: 'Saskia Webber', 8: 'Erin Fahey'}, 'drop': ['Emily Shaw', 'Danielle Dion']},
    1998: {'slots': {7: 'Karen Richter'}, 'drop': ['Danielle Dion']},
    1996: {'slots': {5: 'Mary Harvey', 11: 'Jen Grissinger'}, 'drop': ['Meredith Flaherty', 'Danielle Dion']},
    1995: {'slots': {10: 'Karen Romero', 12: 'Maja Hansen', 15: 'Melissa Carr'}, 'drop': ['Danielle Dion', 'Jaime Pagliarulo']},
    1991: {'slots': {3: 'Kim Maslin', 11: 'Lori Walker'}, 'drop': ['Sue Wall', 'Skye Eddy']},
    1990: {'slots': {4: 'Gretchen Zigante', 8: 'Merridee Proost', 9: 'Lindsay Brecher'}, 'drop': ['Sue Wall', 'Skye Eddy', 'Heather Taggart']},
}
for y, cfg in SLOT_WOMEN.items():
    lst = list(won_hist[y])
    placed = [cfg['slots'][k] for k in sorted(cfg['slots'])]
    for n in cfg['drop']:
        assert n in lst and n not in placed, (y, n, lst)
        lst.remove(n)
    rest = [n for n in lst if n not in placed]
    out = []
    for i in range(1, 16):
        out.append(cfg['slots'][i] if i in cfg['slots'] else rest.pop(0))
    assert len(out) == 15 and len(set(out)) == 15, (y, out)
    won_hist[y] = out
# Billy (Dec 17, 2026, t157u/t158u): more women's slot additions; "drop from the top 15 who you think is best".
# Applied after SLOT_WOMEN. 1989: also removes Briana Scurry (Bill's instruction).
SLOT_WOMEN_2 = {
    # Billy (Dec 17, 2026, t159u): 1988 Women #11-15.
    1988: {'slots': {11: 'Jen Starr', 12: 'Melissa Gambrell', 13: 'Wendy Johanson', 14: 'Kathy Carter', 15: 'Lindsay Brecher'},
           'drop': ['Sue Wall', 'Skye Eddy', 'Jen Mead', 'Shelley Finger', 'Tracy Noonan']},
    1991: {'slots': {9: 'Wendy Logan'}, 'drop': ['Jen Mead']},
    1990: {'slots': {12: 'Kathy Carter', 13: 'Andrea Rippe', 14: 'Deb Tripaldi', 15: 'Wendy Logan'},
           'drop': ['Jen Mead', 'Shelley Finger', 'Tracy Noonan', 'Erin Fahey']},
    1989: {'slots': {8: 'Jen Starr', 9: 'Melissa Gambrell', 10: 'Wendy Johanson', 13: 'Kathy Carter', 14: 'Andrea Rippe', 15: 'Deb Tripaldi'},
           'drop': ['Briana Scurry', 'Sue Wall', 'Skye Eddy', 'Shelley Finger', 'Tracy Noonan', 'Erin Fahey']},
}
for y, cfg in SLOT_WOMEN_2.items():
    lst = list(won_hist[y])
    placed = [cfg['slots'][k] for k in sorted(cfg['slots'])]
    for n in cfg['drop']:
        assert n in lst and n not in placed, (y, n, lst)
        lst.remove(n)
    # Keep every keeper already in the list in its current slot unless that slot is requested or the keeper is placed
    # elsewhere; dropped keepers leave gaps that the requested keepers (then the displaced keepers) fill.
    before = list(won_hist[y])
    out = [None] * 15
    for k, n in cfg['slots'].items(): out[k - 1] = n
    pending = []
    for i, n in enumerate(before):
        if n in cfg['drop'] or n in placed: continue
        if out[i] is None: out[i] = n
        else: pending.append(n)
    for i in range(15):
        if out[i] is None: out[i] = pending.pop(0)
    assert len(out) == 15 and len(set(out)) == 15 and None not in out, (y, out)
    won_hist[y] = out

# Billy (t201u): 1991 Women top 3 = Harvey / Maslin / Griffin. Applied after the 1991 slot steps, which add Kim Maslin.
_o = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin']
assert all(n in won_hist[1991] for n in _o), won_hist[1991]
won_hist[1991] = _o + [n for n in won_hist[1991] if n not in _o]
assert len(won_hist[1991]) == 15 and len(set(won_hist[1991])) == 15

# Billy (Dec 17, 2026, t161u): full 1987 Women top 15.
REPLACE_LIST_WOMEN = {
    # Billy (Dec 17, 2026, t167u): 1982 Women top 15.
    1982: ['Mary Lou Breen', 'Marianne Johnson', 'Lori Farber Taylor', 'Joan Schockow', 'Beth Huber', "Sue O'Hare",
           'Jeanne Paul', 'Monica Hall', 'Linda Hilberath', 'Lisa Frumhoff', 'Robyn Waltz', 'Gina Burrows', 'Ruth Harker',
           'Kim Wyant', 'Lori Kats'],
    # Billy (Dec 17, 2026, t166u): 1983 Women top 15.
    1983: ['Mary Lou Breen', 'Lori Farber Taylor', 'Beth Huber', "Sue O'Hare", 'Joan Schockow', 'Gina Burrows',
           'Ruth Harker', 'Kim Wyant', 'Jeanne Paul', 'Monica Hall', 'Linda Hilberath', 'Lisa Frumhoff', 'Robyn Waltz',
           'Ellen Corliss', 'Mary Harvey'],
    # Billy (Dec 17, 2026, t165u): 1984 Women top 15.
    1984: ['Kim Wyant', 'Gina Burrows', 'Ruth Harker', 'Beth Huber', "Sue O'Hare", 'Mary Harvey', 'Gretchen Zigante',
           'Jeanne Paul', 'Monica Hall', 'Linda Hilberath', 'Lisa Frumhoff', 'Robyn Waltz', 'Kim Maslin',
           'Kathleen O\u2019Dell', 'Kathy Kostic'],
    # Billy (Dec 17, 2026, t164u): 1985 Women #1-14; #15 Jan Holland (UMass) chosen as strongest verified Fall 1985 keeper not listed.
    # Billy (Dec 18, 2026, t83u): 1985 Women "1 wyant 2 harker 3 szpara 4 burrows 5 whitley 6 maslin 7 o'dell 8 wickstrand
    # 9 harvey", "clear the first 9"; #10-#15 = remaining keepers in their existing relative order.
    1985: ['Kim Wyant', 'Ruth Harker', 'Janine Szpara', 'Gina Burrows', 'Tracee Whitley', 'Kim Maslin',
           'Kathleen O\u2019Dell', 'Barb Wickstrand', 'Mary Harvey', 'Gretchen Zigante', 'Lori Kats', 'Joan Schockow',
           'Kathy Kostic', 'Noreen Paris', 'Jan Holland'],
    # Billy (Dec 17, 2026, t162u): 1986 Women top 15, Barb Wickstrand picked for #15.
    # Billy (Dec 18, 2026): 1986 Women, "1 szpara 2 wyant 3 gegg 4 harvey 5 maslin 6 wickstrand 7 desantis ...
    # then just fill in 8-15 with the remaining names" (remaining keepers keep their relative order).
    1986: ['Janine Szpara', 'Kim Wyant', 'Gretchen Zigante', 'Mary Harvey', 'Kim Maslin', 'Barb Wickstrand', 'Carla DeSantis',
           'Lori Kats', 'Kathleen O\u2019Dell', 'Joan Schockow', 'Kathy Kostic', 'Amy Griffin', 'Tracee Whitley', 'Jen Starr',
           'Anne Sherow'],
    1987: ['Gretchen Zigante', 'Kim Wyant', 'Kim Maslin', 'Mary Harvey', 'Lori Kats', 'Joan Schockow', 'Amy Griffin',
           'Tracee Whitley', 'Janine Szpara', 'Anne Sherow', 'Noreen Paris', 'Linn Gassaway', 'Carla DeSantis',
           'Lindsay Brecher', 'Melissa Gambrell'],
}
for y, lst in REPLACE_LIST_WOMEN.items():
    assert len(lst) == 15 and len(set(lst)) == 15, (y, lst)
    won_hist[y] = list(lst)
# Billy (Dec 17, 2026, t163u): "barb wickstrand should be in the top 15 from 1986-1989".
# 1987: replaces Melissa Gambrell at #15. 1988: replaces Heather Taggart at #10. 1989: replaces Heather Taggart at #12.
WICKSTRAND_WOMEN = {1987: (15, 'Melissa Gambrell'), 1988: (10, 'Heather Taggart'), 1989: (12, 'Heather Taggart')}
for y, (slot, drop) in WICKSTRAND_WOMEN.items():
    lst = list(won_hist[y])
    assert lst[slot - 1] == drop and 'Barb Wickstrand' not in lst, (y, lst)
    lst[slot - 1] = 'Barb Wickstrand'
    won_hist[y] = lst

# Billy (Dec 17, 2026): 2010 Women, "remove Jenni Branam from 2010 completely and add another gk to the list.
# put loyden at 3". Branam (then #5) is removed and everyone below moves up; Kristin Luckenbill is added at #15
# (highest-ranked American in the Excel 2010 column not already in the top 15: Excel #8; 2009 Women #6; played 5 WPS
# games for Sky Blue FC in 2010 before retiring in July 2010). Then Jillian Loyden moves to #3 (Harris #4, Naeher #5).
assert 'Jenni Branam' in won_hist[2010] and 'Kristin Luckenbill' not in won_hist[2010], won_hist[2010]
won_hist[2010] = [n for n in won_hist[2010] if n != 'Jenni Branam'] + ['Kristin Luckenbill']
_o = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden']
assert all(n in won_hist[2010] for n in _o), won_hist[2010]
won_hist[2010] = _o + [n for n in won_hist[2010] if n not in _o]
assert len(won_hist[2010]) == 15 and len(set(won_hist[2010])) == 15, won_hist[2010]

# Billy (Dec 18, 2026): 2009 Women, "branam for 3, 2009. clear her". Jenni Branam is already #3 (Solo #1, Barnhart #2);
# pinned here, after every other women's step, so nothing clobbers it.
_o = ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam']
assert won_hist[2009][:3] == _o, won_hist[2009]
# Billy (Dec 18, 2026): 2009 Women, "luckenbill 4, 2009. clear". Kristin Luckenbill (then #6) moves to #4;
# Harris and Naeher and everyone else keep their relative order.
_o = ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill']
assert all(n in won_hist[2009] for n in _o), won_hist[2009]
won_hist[2009] = _o + [n for n in won_hist[2009] if n not in _o]
assert len(won_hist[2009]) == 15 and len(set(won_hist[2009])) == 15, won_hist[2009]
# Billy (Dec 18, 2026): 2009 Women, "actually put loyden at 6 and naeher at 7. clear them and harris".
# Luckenbill #4, Ashlyn Harris #5, Jillian Loyden #6, Alyssa Naeher #7; everyone else keeps relative order.
_o = ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Ashlyn Harris', 'Jillian Loyden', 'Alyssa Naeher']
assert all(n in won_hist[2009] for n in _o), won_hist[2009]
won_hist[2009] = _o + [n for n in won_hist[2009] if n not in _o]
assert len(won_hist[2009]) == 15 and len(set(won_hist[2009])) == 15, won_hist[2009]
# Billy (Dec 18, 2026): 1997 Men, "clear friedel at 2, 1997". Brad Friedel is already #2 (Keller #1, Meola #3); pinned
# here, after the 1989-1998 Keller-over-Friedel rule and every other men's step.
assert [r['name'] for r in sorted(by_year[1997], key=lambda r: r['rank'])][:2] == ['Kasey Keller', 'Brad Friedel']
# Billy (Dec 18, 2026): 1997 Men, keep Keller #1 and Friedel #2, set #3-#15 to Sommer, Dodd, Meola, Ammann, Hahnemann,
# Feuer, Causey, Hartman, Oshoniyi, Busch, Howard, Reis, Cannon. Placed after the Keller-over-Friedel rule and the pin above.
_o = ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mike Ammann', 'Marcus Hahnemann',
      'Ian Feuer', 'Jeff Causey', 'Kevin Hartman', 'Bo Oshoniyi', 'Jon Busch', 'Tim Howard', 'Matt Reis', 'Joe Cannon']
_cur = sorted([r for r in by_year[1997] if r['rank'] <= 15], key=lambda r: r['rank'])
assert sorted(_o) == sorted(r['name'] for r in _cur), _cur
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1997] = sorted(_cur, key=lambda r: r['rank'])
# Billy (Dec 18, 2026): 1997 Men revised, keep Keller #1 and Friedel #2, set #3-#15 to Sommer, Dodd, Meola, Ammann,
# Hahnemann, Mark Dougherty, Scott Garlick, David Kramer, Feuer, Causey, Mark Simpson, Hartman, Oshoniyi.
# Dougherty, Garlick, Kramer and Simpson were not in the 1997 top 15 and are added; Busch, Howard, Reis and Cannon
# leave the top 15. Placed after the Keller-over-Friedel rule and the earlier 1997 steps.
_o = ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mike Ammann', 'Marcus Hahnemann',
      'Mark Dougherty', 'Scott Garlick', 'David Kramer', 'Ian Feuer', 'Jeff Causey', 'Mark Simpson', 'Kevin Hartman',
      'Bo Oshoniyi']
_prev = {r['name'] for r in by_year[1997] if r['rank'] <= 15}
assert set(_o[:7]) | {'Ian Feuer', 'Jeff Causey', 'Kevin Hartman', 'Bo Oshoniyi'} <= _prev, _prev
by_year[1997] = [{'year': 1997, 'rank': i + 1, 'name': n} for i, n in enumerate(_o)]
# Billy (Dec 18, 2026): 2023 Men, "put cleveland down to 15. sisniega down to 14." Stefan Cleveland (then #7) moves to
# #15 and Pablo Sisniega (then #10) to #14; everyone else keeps their relative order and moves up.
_cur = sorted([r for r in men if r['year'] == 2023 and r['rank'] <= 15], key=lambda r: r['rank'])
_names = [r['name'] for r in _cur]
assert _names[6] == 'Stefan Cleveland' and _names[9] == 'Pablo Sisniega', _names
_o = [n for n in _names if n not in ('Stefan Cleveland', 'Pablo Sisniega')] + ['Pablo Sisniega', 'Stefan Cleveland']
assert len(_o) == 15 and len(set(_o)) == 15, _o
for r in _cur: r['name'] = _o[r['rank'] - 1]
# Billy (Dec 18, 2026, revised): 2023 Men #1-#15 exactly Matt Turner, Ethan Horvath, Zack Steffen, Josh Cohen,
# Brad Stuver, Tyler Miller, JT Marcinkowski, Joe Willis, Stefan Frei, Roman Celentano, Drake Callender, John McCarthy,
# Zac MacMath, William Yarbrough, Earl Edwards. Stefan Frei and Roman Celentano were not in the 2023 top 15 and are
# added; Pablo Sisniega and Stefan Cleveland leave the top 15. Supersedes the Sisniega #14 / Cleveland #15 step above.
_o = ['Matt Turner', 'Ethan Horvath', 'Zack Steffen', 'Josh Cohen', 'Brad Stuver', 'Tyler Miller', 'JT Marcinkowski',
      'Joe Willis', 'Stefan Frei', 'Roman Celentano', 'Drake Callender', 'John McCarthy', 'Zac MacMath',
      'William Yarbrough', 'Earl Edwards']
# Billy (Dec 18, 2026): 1996 Men, Meola #3, Mark Dodd #4, Marcus Hahnemann #15. Tony Meola stays #3 and Mark Dodd
# (then #6) moves to #4; Marcus Hahnemann (then #4) moves to #15; everyone else keeps relative order. Keller #1, Friedel #2.
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_cur = sorted([r for r in by_year[1996] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Kasey Keller', 'Brad Friedel', 'Tony Meola', 'Marcus Hahnemann', 'Joe Cannon', 'Mark Dodd',
    'Juergen Sommer', 'Kevin Hartman', 'Matt Reis', 'Tim Howard', 'Ian Feuer', 'Jon Busch', 'Bo Oshoniyi', 'Mike Ammann',
    'Jeff Causey'], [r['name'] for r in _cur]
_o = ['Kasey Keller', 'Brad Friedel', 'Tony Meola', 'Mark Dodd', 'Joe Cannon', 'Juergen Sommer', 'Kevin Hartman',
      'Matt Reis', 'Tim Howard', 'Ian Feuer', 'Jon Busch', 'Bo Oshoniyi', 'Mike Ammann', 'Jeff Causey', 'Marcus Hahnemann']
assert sorted(_o) == sorted(r['name'] for r in _cur)
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1996] = sorted(_cur, key=lambda r: r['rank'])
assert len(_o) == 15 and len(set(_o)) == 15
_cur = sorted([r for r in men if r['year'] == 2023 and r['rank'] <= 15], key=lambda r: r['rank'])
assert len(_cur) == 15, _cur
for r in _cur: r['name'] = _o[r['rank'] - 1]

# Billy (Dec 18, 2026): 2009 Women, "actually go 5-15 for 2009" and "clear all them". #1-#4 unchanged
# (Solo, Barnhart, Branam, Luckenbill); #5-#15 set to this exact order. Applied last for the women's lists.
_o = ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Valerie Henderson', 'Ashlyn Harris',
      'Jillian Loyden', 'Briana Scurry', 'Alyssa Naeher', 'Allison Whitworth', 'Kati Jo Spisak', 'Brittany Cameron',
      'Meghann Burke', 'Katie Fraine', 'Michelle Betos']
assert sorted(_o) == sorted(won_hist[2009]), (_o, won_hist[2009])
won_hist[2009] = list(_o)
# Billy (Dec 18, 2026): 1997 Women #1-#15 = Scurry, Noonan, Webber, Mead, Pagliarulo, Szpara, Wyant, Finger, Fahey,
# Mullinix, Beene, Dion, Hornbacher, Moore (Melissa Moore), Meredith Flaherty. Flaherty was not in the 1997 top 15 and is
# added; Karen Richter leaves the top 15. Applied last for the women's lists.
_o = ['Briana Scurry', 'Tracy Noonan', 'Saskia Webber', 'Jen Mead', 'Jaime Pagliarulo', 'Janine Szpara', 'Kim Wyant',
      'Shelley Finger', 'Erin Fahey', 'Siri Mullinix', 'LaKeysia Beene', 'Danielle Dion', 'Rebecca Hornbacher',
      'Melissa Moore', 'Meredith Flaherty']
assert len(_o) == 15 and set(_o[:14]) <= set(won_hist[1997]), won_hist[1997]
won_hist[1997] = list(_o)
# Billy (Dec 18, 2026): 1987 Women #1-#15 = Griffin, Szpara, Wyant, Harvey, Maslin, Gegg, Whitley, Wickstrand, Sherow,
# DeSantis, Gassaway, Brecher, Paris, Schockow, Kats. Applied after the 1987 full-list step and last for women's lists.
_o = ['Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Mary Harvey', 'Kim Maslin', 'Gretchen Zigante', 'Tracee Whitley', 'Barb Wickstrand', 'Anne Sherow', 'Carla DeSantis', 'Linn Gassaway', 'Lindsay Brecher', 'Noreen Paris', 'Joan Schockow', 'Lori Kats']
assert sorted(_o) == sorted(won_hist[1987]), won_hist[1987]
won_hist[1987] = list(_o)

# Billy (Dec 18, 2026): 1996 Women, "harvey at 2 for 1996. clear her. noonan at 3 and webber at 4. clear all of them."
# Scurry stays #1; Mary Harvey (then #5) to #2, Tracy Noonan (then #8) to #3, Saskia Webber (then #2) to #4;
# everyone else keeps relative order. Applied last for the women's lists.
_o = ['Briana Scurry', 'Mary Harvey', 'Tracy Noonan', 'Saskia Webber']
assert won_hist[1996][0] == 'Briana Scurry' and all(n in won_hist[1996] for n in _o), won_hist[1996]
won_hist[1996] = _o + [n for n in won_hist[1996] if n not in _o]
assert len(won_hist[1996]) == 15 and len(set(won_hist[1996])) == 15, won_hist[1996]

# Billy (Dec 18, 2026): 1986 Men, "vanole at 1 for 1986. clear him." David Vanole (then #2) moves to #1;
# Arnie Mausser (then #1) moves to #2; #3-#15 keep their order (Mausser/DuBose #2/#3 still undecided).
_cur = sorted([r for r in by_year[1986] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur][:3] == ['Arnie Mausser', 'David Vanole', 'Winston DuBose'], [r['name'] for r in _cur]
_o = ['David Vanole'] + [r['name'] for r in _cur if r['name'] != 'David Vanole']
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1986] = sorted(_cur, key=lambda r: r['rank'])

# Billy (Dec 18, 2026): 1995 Men, "clear friedel for 1995. sommer next. meola next. dodd next. clear all of them."
# Keller stays #1; Brad Friedel #2, Juergen Sommer (then #6) #3, Tony Meola (then #3) #4, Mark Dodd (then #5) #5;
# everyone else keeps relative order (#6-#15: Hahnemann, Cannon, Hartman, Feuer, Busch, Simpson, Oshoniyi, Ammann,
# Andracki, Bryant). Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_cur = sorted([r for r in by_year[1995] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Kasey Keller', 'Brad Friedel', 'Tony Meola', 'Marcus Hahnemann', 'Mark Dodd',
    'Juergen Sommer', 'Joe Cannon', 'Kevin Hartman', 'Ian Feuer', 'Jon Busch', 'Mark Simpson', 'Bo Oshoniyi',
    'Mike Ammann', 'Bill Andracki', 'Justin Bryant'], [r['name'] for r in _cur]
_top = ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd']
_o = _top + [r['name'] for r in _cur if r['name'] not in _top]
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1995] = sorted(_cur, key=lambda r: r['rank'])

# Billy (t84u, Dec 18, 2026): 2006 Men, "#3 keller 4 hahnemann 5 guzan 6 perkins 7 reis 8 cannon 9 pickens 10 hartman
# 11 meola; clear the top 10". Tim Howard #1 and Brad Friedel #2 stay; #3-#11 set to this order; the remaining four
# (Rimando, Busch, Gruenebaum, Kennedy) fill #12-#15 in their existing relative order. Applied last for the men's lists.
_cur = sorted([r for r in by_year[2006] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Tim Howard', 'Brad Friedel', 'Joe Cannon', 'Nick Rimando', 'Matt Reis',
    'Brad Guzan', 'Kevin Hartman', 'Marcus Hahnemann', 'Jon Busch', 'Kasey Keller', 'Tony Meola', 'Matt Pickens',
    'Andy Gruenebaum', 'Troy Perkins', 'Dan Kennedy'], [r['name'] for r in _cur]
_top = ['Tim Howard', 'Brad Friedel', 'Kasey Keller', 'Marcus Hahnemann', 'Brad Guzan', 'Troy Perkins', 'Matt Reis',
    'Joe Cannon', 'Matt Pickens', 'Kevin Hartman', 'Tony Meola']
_o = _top + [r['name'] for r in _cur if r['name'] not in _top]
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[2006] = sorted(_cur, key=lambda r: r['rank'])


# Billy (t94u, Dec 18, 2026): 1994 Men, "1 meola 2 friedel 3 sommer 4 keller 5 ammann 6 dodd 7 feuer 8 hahnemann;
# clear all of them". #1-#8 set to Meola, Friedel, Sommer, Keller, Ammann, Dodd, Feuer, Hahnemann; the remaining seven
# (Cannon, Duback, Hartman, Reis, Johnston, Simpson, Swanner) fill #9-#15 in their existing relative order.
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step, so Keller does not get forced over Friedel.
_cur = sorted([r for r in by_year[1994] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Kasey Keller', 'Brad Friedel', 'Tony Meola', 'Marcus Hahnemann', 'Mark Dodd',
    'Juergen Sommer', 'Joe Cannon', 'Jeff Duback', 'Kevin Hartman', 'Matt Reis', 'Ian Feuer', 'Pat Johnston',
    'Mark Simpson', 'Jamie Swanner', 'Mike Ammann'], [r['name'] for r in _cur]
_top = ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mike Ammann', 'Mark Dodd', 'Ian Feuer',
    'Marcus Hahnemann']
_o = _top + [r['name'] for r in _cur if r['name'] not in _top]
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1994] = sorted(_cur, key=lambda r: r['rank'])


# Billy (t96u, Dec 18, 2026): 2005 Men, "1 keller 2 friedel 3 howard 4 hahnemann 5 hartman 6 reis 7 meola 8 cannon
# 9 rimando 10 thornton 11 pickens; clear all of them". #1-#11 set to Keller, Friedel, Howard, Hahnemann, Hartman, Reis,
# Meola, Cannon, Rimando, Thornton, Pickens; the remaining four (Guzan, Busch, Gruenebaum, Perkins) fill #12-#15 in
# their existing relative order. Applied last for the men's lists.
_cur = sorted([r for r in by_year[2005] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Brad Friedel', 'Tim Howard', 'Joe Cannon', 'Marcus Hahnemann', 'Nick Rimando',
    'Matt Reis', 'Kasey Keller', 'Kevin Hartman', 'Brad Guzan', 'Jon Busch', 'Tony Meola', 'Matt Pickens',
    'Zach Thornton', 'Andy Gruenebaum', 'Troy Perkins'], [r['name'] for r in _cur]
_top = ['Kasey Keller', 'Brad Friedel', 'Tim Howard', 'Marcus Hahnemann', 'Kevin Hartman', 'Matt Reis', 'Tony Meola',
    'Joe Cannon', 'Nick Rimando', 'Zach Thornton', 'Matt Pickens']
_o = _top + [r['name'] for r in _cur if r['name'] not in _top]
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[2005] = sorted(_cur, key=lambda r: r['rank'])


# Billy (t85u, Dec 18, 2026): 2006 Women, "3 scurry 4 branam 5 luckenbill 6 henderson 7 alexander 8 loyden; clear all of them".
# Hope Solo #1 and Nicole Barnhart #2 stay; #3-#8 set to Scurry, Branam, Luckenbill, Henderson, Alexander, Loyden; the
# remaining seven (Burke, Harris, Naeher, Winget, Spisak, Whitworth, Fraine) fill #9-#15 in their existing relative order.
# Applied last for the women's lists.
assert won_hist[2006] == ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Meghann Burke',
    'Ashlyn Harris', 'Briana Scurry', 'Jillian Loyden', 'Alyssa Naeher', 'Aly Winget', 'Kati Jo Spisak', 'Cori Alexander',
    'Allison Whitworth', 'Valerie Henderson', 'Katie Fraine'], won_hist[2006]
_top = ['Hope Solo', 'Nicole Barnhart', 'Briana Scurry', 'Jenni Branam', 'Kristin Luckenbill', 'Valerie Henderson',
    'Cori Alexander', 'Jillian Loyden']
won_hist[2006] = _top + [n for n in won_hist[2006] if n not in _top]
assert len(won_hist[2006]) == 15 and len(set(won_hist[2006])) == 15, won_hist[2006]


# Billy (t95u, Dec 18, 2026): 1994 Women, "1 scurry 2 webber 3 harvey 4 wyant 5 noonan 6 mead 7 finger 8 fahey
# 9 grissinger 10 hornbecker; clear the top 9". #1-#10 set to Scurry, Webber, Harvey, Wyant, Noonan, Mead, Finger,
# Fahey, Grissinger, Hornbacher (Billy's "hornbecker" = Rebecca Hornbacher, the dataset spelling); the remaining five
# (Szpara, Richter, Hansen, Moore, Pagliarulo) fill #11-#15 in their existing relative order.
# Applied last for the women's lists.
assert won_hist[1994] == ['Briana Scurry', 'Mary Harvey', 'Janine Szpara', 'Saskia Webber', 'Kim Wyant', 'Jen Mead',
    'Karen Richter', 'Tracy Noonan', 'Shelley Finger', 'Erin Fahey', 'Maja Hansen', 'Rebecca Hornbacher',
    'Jen Grissinger', 'Melissa Moore', 'Jaime Pagliarulo'], won_hist[1994]
_top = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Tracy Noonan', 'Jen Mead', 'Shelley Finger',
    'Erin Fahey', 'Jen Grissinger', 'Rebecca Hornbacher']
won_hist[1994] = _top + [n for n in won_hist[1994] if n not in _top]
assert len(won_hist[1994]) == 15 and len(set(won_hist[1994])) == 15, won_hist[1994]

# Billy (t97u, Dec 18, 2026): 2005 Women, "1 solo 2 scurry 3 barnhart 4 luckenbill 5 branam 6 alexander 7 spisak
# 8 winget 9 loyden; clear all of them". #1-#9 set to Solo, Scurry, Barnhart, Luckenbill, Branam, Alexander, Spisak,
# Winget, Loyden; the remaining six (Burke, Harris, Whitworth, Naeher, Jones, Rodenbough) fill #10-#15 in their
# existing relative order. Applied last for the women's lists.
assert won_hist[2005] == ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Briana Scurry',
    'Meghann Burke', 'Ashlyn Harris', 'Jillian Loyden', 'Aly Winget', 'Kati Jo Spisak', 'Cori Alexander',
    'Allison Whitworth', 'Alyssa Naeher', 'Robyn Jones', 'Anna Rodenbough'], won_hist[2005]
_top = ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam', 'Cori Alexander',
    'Kati Jo Spisak', 'Aly Winget', 'Jillian Loyden']
won_hist[2005] = _top + [n for n in won_hist[2005] if n not in _top]
assert len(won_hist[2005]) == 15 and len(set(won_hist[2005])) == 15, won_hist[2005]

# Billy (t101u, Dec 18, 2026): 1984 Men, "1 dubose 2 brcic 3 nogueira 4 swanner 5 rigby 6 mausser 7 gorsek 8 mayer
# 9 gettemeier 10 harris 11 coffi 12 johns 13 may 14 radovich 15 vanole; clear top 2". #1-#15 set to this exact order
# (all 15 were already in the 1984 Men top 15; "coffi" = Lou Cioffi). Applied last for the men's lists.
_cur = sorted([r for r in by_year[1984] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Arnie Mausser', 'Winston DuBose', 'Alan Mayer', 'David Brcic', 'Jim Gorsek',
    'David Vanole', 'Dragan Radovich', 'Lou Cioffi', 'Victor Nogueira', 'Tim Harris', 'P.J. Johns', 'Ed Gettemeier',
    'Jamie Swanner', 'Jim May', 'Bob Rigby'], [r['name'] for r in _cur]
_o = ['Winston DuBose', 'David Brcic', 'Victor Nogueira', 'Jamie Swanner', 'Bob Rigby', 'Arnie Mausser', 'Jim Gorsek',
    'Alan Mayer', 'Ed Gettemeier', 'Tim Harris', 'Lou Cioffi', 'P.J. Johns', 'Jim May', 'Dragan Radovich',
    'David Vanole']
assert len(_o) == 15 and set(_o) == set(r['name'] for r in _cur), _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1984] = sorted(_cur, key=lambda r: r['rank'])


# Billy (t104u, Dec 18, 2026): 2004 Men, "clear the top 5 for 2004 men. put busch at 6, clear him." #1-#5 stay
# Friedel, Keller, Howard, Hahnemann, Cannon; Jon Busch moves from #9 to #6; the remaining keepers (Reis, Rimando,
# Hartman, Guzan, Meola, Thornton, Garlick, Oshoniyi, Walker) fill #7-#15 in their existing relative order.
# Applied last for the men's lists.
_cur = sorted([r for r in by_year[2004] if r['rank'] <= 15], key=lambda r: r['rank'])
assert [r['name'] for r in _cur] == ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Marcus Hahnemann', 'Joe Cannon',
    'Matt Reis', 'Nick Rimando', 'Kevin Hartman', 'Jon Busch', 'Brad Guzan', 'Tony Meola', 'Zach Thornton',
    'Scott Garlick', 'Bo Oshoniyi', 'Jonny Walker'], [r['name'] for r in _cur]
_top = ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Marcus Hahnemann', 'Joe Cannon', 'Jon Busch']
_o = _top + [r['name'] for r in _cur if r['name'] not in _top]
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[2004] = sorted(_cur, key=lambda r: r['rank'])


# Billy (t102u, Dec 18, 2026): 1984 Women, "1 wyant 2 harker 3 hall 4 burrows 5 whitley 6 o'dell 7 maslin 8 harvey
# 9 paul 10 waltz; clear the top 5". #1-#10 set to Wyant, Harker, Monica Hall, Burrows, Tracee Whitley (new to 1984),
# Kathleen O’Dell, Maslin, Harvey, Jeanne Paul, Robyn Waltz; the remaining keepers (Huber, O'Hare, Gegg,
# Hilberath, Frumhoff) fill #11-#15 in their existing relative order; previous #15 Kathy Kostic drops out.
# Applied last for the women's lists.
assert won_hist[1984] == ['Kim Wyant', 'Gina Burrows', 'Ruth Harker', 'Beth Huber', "Sue O'Hare", 'Mary Harvey',
    'Gretchen Zigante', 'Jeanne Paul', 'Monica Hall', 'Linda Hilberath', 'Lisa Frumhoff', 'Robyn Waltz', 'Kim Maslin',
    'Kathleen O’Dell', 'Kathy Kostic'], won_hist[1984]
_top = ['Kim Wyant', 'Ruth Harker', 'Monica Hall', 'Gina Burrows', 'Tracee Whitley', 'Kathleen O’Dell',
    'Kim Maslin', 'Mary Harvey', 'Jeanne Paul', 'Robyn Waltz']
won_hist[1984] = _top + [n for n in won_hist[1984] if n not in _top and n != 'Kathy Kostic']
assert len(won_hist[1984]) == 15 and len(set(won_hist[1984])) == 15, won_hist[1984]

# Billy (t105u, Dec 18, 2026): 2004 Women, "1 scurry 2 luckenbill 3 solo 4 branam 5 harris 6 barnhart 7 spisak
# 8 henderson 9 winget 10 alexander 11 loyden 12 jones; clear top 9". #1-#12 set to Scurry, Luckenbill, Solo, Branam,
# Ashlyn Harris, Barnhart, Spisak, Valerie Henderson, Winget, Alexander, Loyden, Robyn Jones; the remaining three
# (Burke, Whitworth, Rodenbough) fill #13-#15 in their existing relative order. Applied last for the women's lists.
assert won_hist[2004] == ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill',
    'Meghann Burke', 'Ashlyn Harris', 'Jillian Loyden', 'Aly Winget', 'Kati Jo Spisak', 'Cori Alexander',
    'Allison Whitworth', 'Robyn Jones', 'Anna Rodenbough', 'Valerie Henderson'], won_hist[2004]
_top = ['Briana Scurry', 'Kristin Luckenbill', 'Hope Solo', 'Jenni Branam', 'Ashlyn Harris', 'Nicole Barnhart',
    'Kati Jo Spisak', 'Valerie Henderson', 'Aly Winget', 'Cori Alexander', 'Jillian Loyden', 'Robyn Jones']
won_hist[2004] = _top + [n for n in won_hist[2004] if n not in _top]
assert len(won_hist[2004]) == 15 and len(set(won_hist[2004])) == 15, won_hist[2004]

# Billy (t108u, Dec 18, 2026): 1983 Men, "1 dubose 2 mausser 3 mayer 4 brcic 5 nogueira 6 rigby 7 radovich;
# clear the top 4". #1-#7 set to DuBose, Mausser, Mayer, Brcic, Nogueira, Rigby, Radovich (all already in the
# 1983 Men top 15); the remaining keepers (Gorsek, Cioffi, Coffee, Vanole, Harris, Johns, May, Gettemeier) fill
# #8-#15 in their existing relative order. Applied last for the men's lists.
#
# Updated in place for Billy (Dec 24, 2026, t197u): "1 dubose / mausser / brcic / mayer / rigby / radovich;
# clear them". #1-#6 = Winston DuBose, Arnie Mausser, David Brcic, Alan Mayer, Bob Rigby, Dragan Radovich (all
# already in the 1983 Men top 15); the remaining keepers (Nogueira, Gorsek, Cioffi, Coffee, Vanole, Harris,
# Johns, May, Gettemeier) fill #7-#15 in their existing relative order. #1-#6 cleared (6/15); 1983 Men Consider
# note unchanged. Now also written into the output list `men` (this step previously only edited by_year).
_cur = sorted([r for r in by_year[1983] if r['rank'] <= 15], key=lambda r: r['rank'])
_m1983_excel = ['Arnie Mausser', 'Winston DuBose', 'Alan Mayer', 'David Brcic', 'Jim Gorsek',
    'Bob Rigby', 'Dragan Radovich', 'Lou Cioffi', 'Victor Nogueira', 'Paul Coffee', 'David Vanole', 'Tim Harris',
    'P.J. Johns', 'Jim May', 'Ed Gettemeier']
_m1983_t108 = ['Winston DuBose', 'Arnie Mausser', 'Alan Mayer', 'David Brcic', 'Victor Nogueira', 'Bob Rigby',
    'Dragan Radovich', 'Jim Gorsek', 'Lou Cioffi', 'Paul Coffee', 'David Vanole', 'Tim Harris', 'P.J. Johns',
    'Jim May', 'Ed Gettemeier']
_o = ['Winston DuBose', 'Arnie Mausser', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Dragan Radovich',
    'Victor Nogueira', 'Jim Gorsek', 'Lou Cioffi', 'Paul Coffee', 'David Vanole', 'Tim Harris', 'P.J. Johns',
    'Jim May', 'Ed Gettemeier']
assert [r['name'] for r in _cur] in (_m1983_excel, _m1983_t108, _o), [r['name'] for r in _cur]
assert len(_o) == 15 and len(set(_o)) == 15, _o
for i, n in enumerate(_o):
    next(r for r in _cur if r['name'] == n)['rank'] = i + 1
by_year[1983] = sorted(_cur, key=lambda r: r['rank'])
_i1983 = [i for i, r in enumerate(men) if r['year'] == 1983]
assert len(_i1983) == 15 and _i1983 == list(range(_i1983[0], _i1983[-1] + 1)), _i1983
men[_i1983[0]:_i1983[-1] + 1] = [dict(r) for r in by_year[1983]]


# Billy (t110u, Dec 18, 2026): 1983 Women, "1 schockow 2 lou breen 3 huber 4 wyant 5 frumhoff 6 corliss 7 harker
# 8 hilberath 9 paul 10 o'hare 11 burrows; clear these 11". #1-#11 set to Joan Schockow, Mary Lou Breen, Beth Huber,
# Kim Wyant, Lisa Frumhoff, Ellen Corliss, Ruth Harker, Linda Hilberath, Jeanne Paul, Sue O'Hare, Gina Burrows (all
# already in the 1983 Women top 15); the remaining keepers (Lori Farber Taylor, Monica Hall, Robyn Waltz, Mary Harvey)
# fill #12-#15 in their existing relative order. Applied last for the women's lists.
assert won_hist[1983] == ['Mary Lou Breen', 'Lori Farber Taylor', 'Beth Huber', "Sue O'Hare", 'Joan Schockow',
    'Gina Burrows', 'Ruth Harker', 'Kim Wyant', 'Jeanne Paul', 'Monica Hall', 'Linda Hilberath', 'Lisa Frumhoff',
    'Robyn Waltz', 'Ellen Corliss', 'Mary Harvey'], won_hist[1983]
_top = ['Joan Schockow', 'Mary Lou Breen', 'Beth Huber', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss',
    'Ruth Harker', 'Linda Hilberath', 'Jeanne Paul', "Sue O'Hare", 'Gina Burrows']
won_hist[1983] = _top + [n for n in won_hist[1983] if n not in _top]
assert len(won_hist[1983]) == 15 and len(set(won_hist[1983])) == 15, won_hist[1983]

# Billy (Dec 19, 2026, t217u): 2016 Women full 1-15: "1 solo 2 harris 3 naeher 4 franch 5 betos 6 stout 7 barnhart
# 8 kopmeyer 9 fraine 10 maron 11 wys 12 cameron 13 gay 14 dalton 15 kingsbury", "clear everyone on this list".
# Kelsey Wys and Aubrey Kingsbury come in; Ashley Thompson and Arianna Criscione leave the 2016 Women top 15.
W2016 = ['Hope Solo', 'Ashlyn Harris', 'Alyssa Naeher', 'Adrianna Franch', 'Michelle Betos', 'Libby Stout',
         'Nicole Barnhart', 'Haley Kopmeyer', 'Katie Fraine', 'Brett Maron', 'Kelsey Wys', 'Brittany Cameron',
         'Adelaide Gay', 'Michele Dalton', 'Aubrey Kingsbury']
_known = set(s[2] for y in won_recent for s in won_recent[y]) | set(n for y in won_hist for n in won_hist[y])
assert all(n in _known or n == 'Kelsey Wys' for n in W2016), [n for n in W2016 if n not in _known]
won_recent[2016] = [(None, None, n) for n in W2016]

# Billy (Dec 19, 2026, t219u): 1985 Women, "add Lori Farber Taylor to 1985 women at the 11 spot but make sure holland is
# listed as a possible gk to add on the year's notes". Lori Farber Taylor goes in at #11; Lori Kats, Joan Schockow,
# Kathy Kostic and Noreen Paris move down one; #15 Jan Holland leaves the list (now in the 1985 Women Consider note).
assert won_hist[1985][14] == 'Jan Holland' and 'Lori Farber Taylor' not in won_hist[1985], won_hist[1985]
won_hist[1985] = won_hist[1985][:10] + ['Lori Farber Taylor'] + won_hist[1985][10:14]
assert len(won_hist[1985]) == 15 and len(set(won_hist[1985])) == 15, won_hist[1985]

# Billy (Dec 19, 2026, t220u/t221u): 1982 Women #1-#14 = Schockow, Marianne Johnson, O'Dell, Wyant, Breen, Huber, O'Hare,
# Harker, Paul, Waltz, Hilberath, Frumhoff, Burrows, Hall; "you can clear these top 14". #15 is undecided (Bill asked for a
# suggestion), so #15 holds the highest-ranked remaining keeper from the previous list, Lori Farber Taylor (was #3);
# Lori Kats (was #15) leaves the list. "o'dell" is taken as Kelly O'Dell (Princeton 1980-1983, named in the 1982 Women
# Consider note), not Kathleen O'Dell (listed only 1984-1986).
_top = ['Joan Schockow', 'Marianne Johnson', "Kelly O'Dell", 'Kim Wyant', 'Mary Lou Breen', 'Beth Huber', "Sue O'Hare",
        'Ruth Harker', 'Jeanne Paul', 'Robyn Waltz', 'Linda Hilberath', 'Lisa Frumhoff', 'Gina Burrows', 'Monica Hall']
_rest = [n for n in won_hist[1982] if n not in _top]
won_hist[1982] = _top + _rest[:1]
assert won_hist[1982][14] == 'Lori Farber Taylor', won_hist[1982]
assert len(won_hist[1982]) == 15 and len(set(won_hist[1982])) == 15, won_hist[1982]

# Billy (Dec 19, 2026, t223u): 1982 Women, "let's put kats at 13, push burrows/hall down to 14/15. clear them all."
# Lori Kats (in the 1982 Women Consider note) comes in at #13; Lori Farber Taylor (was #15) leaves the list.
won_hist[1982] = ['Joan Schockow', 'Marianne Johnson', "Kelly O'Dell", 'Kim Wyant', 'Mary Lou Breen', 'Beth Huber',
                 "Sue O'Hare", 'Ruth Harker', 'Jeanne Paul', 'Robyn Waltz', 'Linda Hilberath', 'Lisa Frumhoff',
                 'Lori Kats', 'Gina Burrows', 'Monica Hall']

# Billy (Dec 19, 2026, t222u): 2002 Women full 1-15: "1 luckenbill 2 mullinix 3 scurry 4 beene 5 moore 6 pagliarulo
# 7 noonan 8 webber 9 solo 10 branam 11 barnhart 12 greathouse 13 wilson 14 slater 15 pells", "clear all of them".
# Saskia Webber (in the 2002 Women Consider note) comes in; Katie Carson (was #14) leaves the list.
won_hist[2002] = ['Kristin Luckenbill', 'Siri Mullinix', 'Briana Scurry', 'LaKeysia Beene', 'Melissa Moore',
                  'Jaime Pagliarulo', 'Tracy Noonan', 'Saskia Webber', 'Hope Solo', 'Jenni Branam', 'Nicole Barnhart',
                  'Dawn Greathouse', 'Melanie Wilson', 'Kristin Slater', 'Laurie Pells']

# Billy (Dec 19, 2026, t233u): 2015 Women #4-#15: "4 betos 5 barnhart 6 stout 7 cameron 8 kopmeyer 9 fraine 10 franch
# 11 dalton 12 wys 13 maron 14 kingsbury 15 chantel jones", "clear that 15". #1-#3 (Solo, Harris, Naeher) unchanged.
# Haley Kopmeyer, Kelsey Wys and Aubrey Kingsbury (2015 Women Consider note) come in; Ashley Thompson (was #8),
# Adelaide Gay (was #12) and Allysa Clark (was #15) leave the list.
W2015 = ['Hope Solo', 'Ashlyn Harris', 'Alyssa Naeher', 'Michelle Betos', 'Nicole Barnhart', 'Libby Stout',
         'Brittany Cameron', 'Haley Kopmeyer', 'Katie Fraine', 'Adrianna Franch', 'Michele Dalton', 'Kelsey Wys',
         'Brett Maron', 'Aubrey Kingsbury', 'Chantel Jones']
won_recent[2015] = [(None, None, n) for n in W2015]

# Billy (Dec 19, 2026, t231u): "joan schockow should be somewhere in 1984. remove whoever has the weakest case to be there".
# Kim Maslin (was #7) leaves the list: she played her first two seasons at George Mason (1983-84) as a field player while
# Linda Hilberath was Mason's 1984 GK. #8-#15 move up to #7-#14; Joan Schockow goes in at #15.
assert won_hist[1984][6] == 'Kim Maslin', won_hist[1984]
won_hist[1984] = won_hist[1984][:6] + won_hist[1984][7:] + ['Joan Schockow']
assert won_hist[1984] == ['Kim Wyant', 'Ruth Harker', 'Monica Hall', 'Gina Burrows', 'Tracee Whitley', 'Kathleen ’Dell',
                          'Mary Harvey', 'Jeanne Paul', 'Robyn Waltz', 'Beth Huber', "Sue O'Hare", 'Gretchen Zigante',
                          'Linda Hilberath', 'Lisa Frumhoff', 'Joan Schockow'], won_hist[1984]

# Billy (Dec 19, 2026, t245u): 1990 Women #1-#11 = Harvey, Maslin, Griffin, Szpara, Taggart, Wyant, Romero, Logan,
# Webber, Rippe, Carter; "clear those 11". #12-#15 are the top 4 remaining keepers from the previous list in their
# original relative order (Gegg, Scurry, Proost, Brecher). Heather Taggart (1990 Women Consider note) and
# Karen Romero come in; Karen Richter (was #11) and Deb Tripaldi (was #14) leave the list.
won_hist[1990] = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Heather Taggart', 'Kim Wyant',
                  'Karen Romero', 'Wendy Logan', 'Saskia Webber', 'Andrea Rippe', 'Kathy Carter',
                  'Gretchen Zigante', 'Briana Scurry', 'Merridee Proost', 'Lindsay Brecher']

women = []
for y, names in sorted(WOMEN_1980_1981.items()):
    won_hist[y] = list(names)

# Billy (Dec 19, 2026): 1981 Women #1-#9 = Breen, Marianne Johnson, Schockow, Waltz, Kelly O'Dell, Hickel, Mahon,
# Patti Cox, Donatini; "clear" #1-#9. #10-#14 = Alex Smith, Terry Perrault, Estey Ticknor, Melanie Moreau,
# Grace Cucchissi. Molly Current (was #13) leaves the list: UNC's 1981 final stats list her as a back (B), not a
# goalie (UNC goalies in 1981: Marianne Johnson 18 starts, Beth Huber 5 starts). Janet Judge (Harvard's 1981
# starting goalkeeper; 1981 Women Consider note) goes in at #15, and the 1981 Women Consider note is removed.
won_hist[1981] = ['Mary Lou Breen', 'Marianne Johnson', 'Joan Schockow', 'Robyn Waltz', "Kelly O'Dell",
                  'Cindy Hickel', 'Barb Mahon', 'Patti Cox', 'Roxann Donatini', 'Alex Smith', 'Terry Perrault',
                  'Estey Ticknor', 'Melanie Moreau', 'Grace Cucchissi', 'Janet Judge']
# Billy (Dec 19, 2026): 2014 Women #1-#3 stay Hope Solo, Alyssa Naeher, Ashlyn Harris; #4-#11 = Nicole Barnhart,
# Jillian Loyden, Libby Stout, Katie Fraine, Brittany Cameron, Haley Kopmeyer, Michelle Betos, Chantel Jones;
# "clear" #1-#11. #12-#15 (unchecked) = Adrianna Franch, Robyn Jones, Allison Lipsher, Aubrey Kingsbury.
# Same 15 keepers as before; 2014 Women Consider note unchanged.
_w2014 = ['Hope Solo', 'Alyssa Naeher', 'Ashlyn Harris', 'Nicole Barnhart', 'Jillian Loyden', 'Libby Stout',
          'Katie Fraine', 'Brittany Cameron', 'Haley Kopmeyer', 'Michelle Betos', 'Chantel Jones',
          'Adrianna Franch', 'Robyn Jones', 'Allison Lipsher', 'Aubrey Kingsbury']
assert sorted(_w2014) == sorted(won_hist[2014]), won_hist[2014]
won_hist[2014] = _w2014

# Billy (Dec 20, 2026, t260u): 2001 Women "1 beene 2 mullinix 3 scurry 4 noonan 5 shaw 6 pagliarulo 7 webber",
# "clear them". #1-#7 = LaKeysia Beene, Siri Mullinix, Briana Scurry, Tracy Noonan, Emily Shaw, Jaime Pagliarulo,
# Saskia Webber. #8-#15 (unchecked) = the remaining keepers from the previous list in their relative order
# (Hope Solo, Melissa Moore, Shelley Finger, Nicole Barnhart, Kristin Luckenbill, Jenni Branam, Melanie Wilson,
# Dawn Greathouse). Saskia Webber (2001 Women Consider note) comes in; Laurie Pells (was #15) leaves the list.
_w2001 = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Emily Shaw', 'Jaime Pagliarulo',
          'Saskia Webber', 'Hope Solo', 'Melissa Moore', 'Shelley Finger', 'Nicole Barnhart', 'Kristin Luckenbill',
          'Jenni Branam', 'Melanie Wilson', 'Dawn Greathouse']
assert sorted(_w2001) == sorted([n for n in won_hist[2001] if n != 'Laurie Pells'] + ['Saskia Webber']), won_hist[2001]
won_hist[2001] = _w2001

# Billy (Dec 20, 2026, t261u): 1989 Women "1 harvey 2 maslin 3 griffin", "clear those three".
# #1-#3 = Mary Harvey, Kim Maslin, Amy Griffin. #4-#15 (unchecked) = the remaining keepers in their previous
# relative order (Kim Wyant moves from #2 to #4; #5-#15 unchanged). Same 15 keepers; 1989 Women Consider note unchanged.
_w1989 = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin'] + [n for n in won_hist[1989] if n not in ('Mary Harvey', 'Kim Maslin', 'Amy Griffin')]
assert len(_w1989) == 15 and len(set(_w1989)) == 15 and sorted(_w1989) == sorted(won_hist[1989]), won_hist[1989]
won_hist[1989] = _w1989

# Billy (Dec 20, 2026, t262u; #5 "france" confirmed as Adrianna Franch, t262s1020): 2013 Women
# "1 solo 2 barnhart 3 loyden 4 harris 5 france 6 cameron 7 naeher 8 betos", "clear those 8".
# #1-#8 = Hope Solo, Nicole Barnhart, Jillian Loyden, Ashlyn Harris, Adrianna Franch, Brittany Cameron,
# Alyssa Naeher, Michelle Betos. #9-#15 (unchecked) = the remaining keepers in their previous relative order
# (Katie Fraine, Robyn Jones, Allison Lipsher, Chantel Jones, Libby Stout, Haley Kopmeyer, Aubrey Kingsbury).
# Same 15 keepers; 2013 Women Consider note unchanged.
_w2013 = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Ashlyn Harris', 'Adrianna Franch', 'Brittany Cameron',
          'Alyssa Naeher', 'Michelle Betos'] + [n for n in won_hist[2013] if n not in (
          'Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Ashlyn Harris', 'Adrianna Franch', 'Brittany Cameron',
          'Alyssa Naeher', 'Michelle Betos')]
assert len(_w2013) == 15 and len(set(_w2013)) == 15 and sorted(_w2013) == sorted(won_hist[2013]), won_hist[2013]
won_hist[2013] = _w2013

# Billy (Dec 20, 2026, t264u/t265u): 1980 Men "1 Mausser 2 Dubose 3 mayer 4 rigby 5 messing 6 duchateau 7 stetler
# 8 brcic 9 radovich 10 cioffi 11 gorsek 12 mishalow 13 delorm 14 arnautoff 15 ivanow", "clear all those".
# #1-#15 = Arnie Mausser, Winston DuBose, Alan Mayer, Bob Rigby, Shep Messing, Gene DuChateau, Bob Stetler,
# David Brcic, Dragan Radovich, Lou Cioffi, Jim Gorsek, Bill Mishalow, Tad DeLorm, Peter Arnautoff, Mike Ivanow.
# Dragan Radovich and Lou Cioffi (1980 Men Consider note) come in; Jim May (was #10) and Gary Allison (was #13) leave.
# All 15 cleared; 1980 Men Consider note removed.
_m1980 = ['Arnie Mausser', 'Winston DuBose', 'Alan Mayer', 'Bob Rigby', 'Shep Messing', 'Gene DuChateau',
          'Bob Stetler', 'David Brcic', 'Dragan Radovich', 'Lou Cioffi', 'Jim Gorsek', 'Bill Mishalow',
          'Tad DeLorm', 'Peter Arnautoff', 'Mike Ivanow']
_prev1980 = sorted([r for r in men if r['year'] == 1980], key=lambda r: r['rank'])
assert len(_prev1980) == 15 and sorted(r['name'] for r in _prev1980) == sorted(
    [n for n in _m1980 if n not in ('Dragan Radovich', 'Lou Cioffi')] + ['Jim May', 'Gary Allison']), _prev1980
assert len(set(_m1980)) == 15
for r, n in zip(_prev1980, _m1980):
    r['name'] = n

# Billy (Dec 20, 2026, t266u): 1980 Women "1 kats 2 schockow 3 o'dell 4 breen 5 current 6 tuller 7 waltz 8 abkowitz",
# "clear those", "look into more options to check as we have some gks on the same teams".
# #1-#8 = Lori Kats, Joan Schockow, Kelly O'Dell, Mary Lou Breen, Molly Current, Kelly Tuller, Robyn Waltz, Sue Abkowitz.
# #9-#15 = remaining keepers in previous relative order: Patti Cox, Ann Diamond, Alex Smith, Roxann Donatini,
# Priscilla Duffy, Janet Judge, Nancy Choate. Sue Abkowitz (1980 Women Consider note; Penn goalkeeper, 1980
# second-team All-Ivy) comes in; Susan Dempf (was #15) leaves the list. #1-#8 cleared; #9-#15 unchecked.
# 1980 Women Consider note now lists verified unlisted 1980 goalkeepers Terry Perrault (Rochester, goalie
# 1980-81, 83) and Susan Dempf (William Smith, GK on the 1980 roster).
_w1980 = ['Lori Kats', 'Joan Schockow', "Kelly O'Dell", 'Mary Lou Breen', 'Molly Current', 'Kelly Tuller',
          'Robyn Waltz', 'Sue Abkowitz', 'Patti Cox', 'Ann Diamond', 'Alex Smith', 'Roxann Donatini',
          'Priscilla Duffy', 'Janet Judge', 'Nancy Choate']
assert len(_w1980) == 15 and len(set(_w1980)) == 15
assert sorted(won_hist[1980]) == sorted([n for n in _w1980 if n != 'Sue Abkowitz'] + ['Susan Dempf']), won_hist[1980]
won_hist[1980] = _w1980

# Billy (Dec 21, 2026, t267u): 1999 Men "1 keller 2 friedel 3 thornton 4 hartman 5 hahnemann 6 presthus 7 meola
# 8 dougherty 9 garlick 10 cannon 11 ammann 12 howard 13 feuer 14 reis 15 busch", "clear all 15".
# #1-#15 = Kasey Keller, Brad Friedel, Zach Thornton, Kevin Hartman, Marcus Hahnemann, Tom Presthus, Tony Meola,
# Mark Dougherty, Scott Garlick, Joe Cannon, Mike Ammann, Tim Howard, Ian Feuer, Matt Reis, Jon Busch.
# Zach Thornton, Mark Dougherty and Mike Ammann (1999 Men Consider note) come in; Juergen Sommer (was #9),
# Nick Rimando (was #11) and Bo Oshoniyi (was #13) leave. All 15 cleared; 1999 Men Consider note removed.
_m1999 = ['Kasey Keller', 'Brad Friedel', 'Zach Thornton', 'Kevin Hartman', 'Marcus Hahnemann', 'Tom Presthus',
          'Tony Meola', 'Mark Dougherty', 'Scott Garlick', 'Joe Cannon', 'Mike Ammann', 'Tim Howard', 'Ian Feuer',
          'Matt Reis', 'Jon Busch']
_prev1999 = sorted([r for r in men if r['year'] == 1999], key=lambda r: r['rank'])
assert len(_prev1999) == 15 and sorted(r['name'] for r in _prev1999) == sorted(
    [n for n in _m1999 if n not in ('Zach Thornton', 'Mark Dougherty', 'Mike Ammann')]
    + ['Juergen Sommer', 'Nick Rimando', 'Bo Oshoniyi']), _prev1999
assert len(set(_m1999)) == 15
for r, n in zip(_prev1999, _m1999):
    r['name'] = n

# Billy (Dec 21, 2026, t270u/t271u): 1988 Women "1 griffin 2 maslin 3 harvey 4 szpara 5 desantis 6 brecher 7 taggart
# 8 wyant 9 gegg 10 sherow 11 richter 12 carter 13 gambrell 14 starr 15 johanson", "clear them".
# #1-#15 = Amy Griffin, Kim Maslin, Mary Harvey, Janine Szpara, Carla DeSantis, Lindsay Brecher, Heather Taggart,
# Kim Wyant, Gretchen Zigante, Anne Sherow, Karen Richter, Kathy Carter, Melissa Gambrell, Jen Starr, Wendy Johanson.
# Heather Taggart, Gretchen Zigante and Anne Sherow (1988 Women Consider note) come in; Briana Scurry (was #8),
# Saskia Webber (was #9) and Barb Wickstrand (was #10) leave. All 15 cleared; 1988 Women Consider note removed.
_w1988 = ['Amy Griffin', 'Kim Maslin', 'Mary Harvey', 'Janine Szpara', 'Carla DeSantis', 'Lindsay Brecher',
          'Heather Taggart', 'Kim Wyant', 'Gretchen Zigante', 'Anne Sherow', 'Karen Richter', 'Kathy Carter',
          'Melissa Gambrell', 'Jen Starr', 'Wendy Johanson']
assert len(_w1988) == 15 and len(set(_w1988)) == 15
assert sorted(won_hist[1988]) == sorted(
    [n for n in _w1988 if n not in ('Heather Taggart', 'Gretchen Zigante', 'Anne Sherow')]
    + ['Briana Scurry', 'Saskia Webber', 'Barb Wickstrand']), won_hist[1988]
won_hist[1988] = _w1988

# Billy (Dec 21, 2026, t272u): 1979 Men "1 mausser 2 dubose 3 messing 4 ivanow 5 rigby 6 mayer 7 nogueira
# 8 gorsek 9 radovich 10 arnautoff 11 stetler 12 delorm 13 brcic 14 duchateau 15 mishalow", "clear the top 6".
# #1-#15 = Arnie Mausser, Winston DuBose, Shep Messing, Mike Ivanow, Bob Rigby, Alan Mayer, Victor Nogueira,
# Jim Gorsek, Dragan Radovich, Peter Arnautoff, Bob Stetler, Tad DeLorm, David Brcic, Gene DuChateau, Bill Mishalow.
# Victor Nogueira, Dragan Radovich and Tad DeLorm (1979 Men Consider note) come in; Jim May (was #10),
# Dave Jokerst (was #13) and Gary Allison (was #14) leave. #1-#6 cleared; #7-#15 unchecked.
# 1979 Men Consider note removed.
_m1979 = ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'Mike Ivanow', 'Bob Rigby', 'Alan Mayer',
          'Victor Nogueira', 'Jim Gorsek', 'Dragan Radovich', 'Peter Arnautoff', 'Bob Stetler', 'Tad DeLorm',
          'David Brcic', 'Gene DuChateau', 'Bill Mishalow']
_prev1979 = sorted([r for r in men if r['year'] == 1979], key=lambda r: r['rank'])
assert len(_prev1979) == 15 and sorted(r['name'] for r in _prev1979) == sorted(
    [n for n in _m1979 if n not in ('Victor Nogueira', 'Dragan Radovich', 'Tad DeLorm')]
    + ['Jim May', 'Dave Jokerst', 'Gary Allison']), _prev1979
assert len(set(_m1979)) == 15
for r, n in zip(_prev1979, _m1979):
    r['name'] = n
# Billy (Dec 21, 2026, t273u): 1998 Men "1 keller 2 friedel 3 sommer 4 meola 5 thornton 6 hartman 7 dodd
# 8 garlick 9 hahnemann 10 ammann 11 feuer 12 causey 13 reis 14 howard 15 busch", "clear those 15".
# #1-#15 = Kasey Keller, Brad Friedel, Juergen Sommer, Tony Meola, Zach Thornton, Kevin Hartman, Mark Dodd,
# Scott Garlick, Marcus Hahnemann, Mike Ammann, Ian Feuer, Jeff Causey, Matt Reis, Tim Howard, Jon Busch.
# Zach Thornton, Scott Garlick and Mike Ammann (1998 Men Consider note) come in; Joe Cannon (was #6),
# Nick Rimando (was #13) and Bo Oshoniyi (was #14) leave. All 15 cleared; 1998 Men Consider note removed.
_m1998 = ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Zach Thornton', 'Kevin Hartman',
          'Mark Dodd', 'Scott Garlick', 'Marcus Hahnemann', 'Mike Ammann', 'Ian Feuer', 'Jeff Causey',
          'Matt Reis', 'Tim Howard', 'Jon Busch']
_prev1998 = sorted([r for r in men if r['year'] == 1998], key=lambda r: r['rank'])
assert len(_prev1998) == 15 and sorted(r['name'] for r in _prev1998) == sorted(
    [n for n in _m1998 if n not in ('Zach Thornton', 'Scott Garlick', 'Mike Ammann')]
    + ['Joe Cannon', 'Nick Rimando', 'Bo Oshoniyi']), _prev1998
assert len(set(_m1998)) == 15
for r, n in zip(_prev1998, _m1998):
    r['name'] = n
# Billy (Dec 21, 2026, t274u): 1998 Women "1 scurry 2 noonan 3 webber 4 mead 5 wyant 6 fahey 7 finger
# 8 moore 9 richter 10 luckenbill 11 pagliarulo 12 mullinix 13 greathouse 14 beene 15 shaw", "clear them all".
# #1-#15 = Briana Scurry, Tracy Noonan, Saskia Webber, Jen Mead, Kim Wyant, Erin Fahey, Shelley Finger,
# Melissa Moore, Karen Richter, Kristin Luckenbill, Jaime Pagliarulo, Siri Mullinix, Dawn Greathouse,
# LaKeysia Beene, Emily Shaw. Dawn Greathouse and Emily Shaw (1998 Women Consider note) come in;
# Janine Szpara (was #5) and Rebecca Hornbacher (was #11) leave. All 15 cleared; 1998 Women Consider note removed.
_w1998 = ['Briana Scurry', 'Tracy Noonan', 'Saskia Webber', 'Jen Mead', 'Kim Wyant', 'Erin Fahey',
          'Shelley Finger', 'Melissa Moore', 'Karen Richter', 'Kristin Luckenbill', 'Jaime Pagliarulo',
          'Siri Mullinix', 'Dawn Greathouse', 'LaKeysia Beene', 'Emily Shaw']
assert len(_w1998) == 15 and len(set(_w1998)) == 15
assert sorted(won_hist[1998]) == sorted(
    [n for n in _w1998 if n not in ('Dawn Greathouse', 'Emily Shaw')]
    + ['Janine Szpara', 'Rebecca Hornbacher']), won_hist[1998]
won_hist[1998] = _w1998
# Billy (Dec 21, 2026, t275u): 2011 Men "1 howard 2 friedel 3 guzan 4 keller 5 rimando 6 hall 7 hartman
# 8 pickens 9 hesmer 10 hamid 11 kennedy 12 busch 13 perkins 14 reis 15 cannon", "clear all 15".
# #1-#15 = Tim Howard, Brad Friedel, Brad Guzan, Kasey Keller, Nick Rimando, Tally Hall, Kevin Hartman,
# Matt Pickens, Will Hesmer, Bill Hamid, Dan Kennedy, Jon Busch, Troy Perkins, Matt Reis, Joe Cannon.
# Kasey Keller, Tally Hall and Bill Hamid (2011 Men Consider note) come in; Andy Gruenebaum (was #8),
# Steve Clark (was #11) and Joe Bendik (was #13) leave. All 15 cleared; 2011 Men Consider note removed.
_m2011 = ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Kasey Keller', 'Nick Rimando', 'Tally Hall',
          'Kevin Hartman', 'Matt Pickens', 'Will Hesmer', 'Bill Hamid', 'Dan Kennedy', 'Jon Busch',
          'Troy Perkins', 'Matt Reis', 'Joe Cannon']
_prev2011 = sorted([r for r in men if r['year'] == 2011], key=lambda r: r['rank'])
assert len(_prev2011) == 15 and sorted(r['name'] for r in _prev2011) == sorted(
    [n for n in _m2011 if n not in ('Kasey Keller', 'Tally Hall', 'Bill Hamid')]
    + ['Andy Gruenebaum', 'Steve Clark', 'Joe Bendik']), _prev2011
assert len(set(_m2011)) == 15
for r, n in zip(_prev2011, _m2011):
    r['name'] = n
# Billy (Dec 21, 2026, t279u): 2011 Women "1 solo 2 barnhart 3 loyden 4 harris 5 naeher 6 henderson
# 7 whitworth 8 lipsher 9 cameron 10 jones 11 maron 12 phillips 13 spisak 14 fraine 15 betos",
# "clear those 15" (t279s1066: #10 = Robyn Jones).
# #1-#15 = Hope Solo, Nicole Barnhart, Jillian Loyden, Ashlyn Harris, Alyssa Naeher, Valerie Henderson,
# Allison Whitworth, Allison Lipsher, Brittany Cameron, Robyn Jones, Brett Maron, Ashley Phillips,
# Kati Jo Spisak, Katie Fraine, Michelle Betos. Allison Whitworth, Brett Maron and Kati Jo Spisak
# (2011 Women Consider note) come in; Adrianna Franch (was #13), Chantel Jones (was #14) and
# Jillian Mastroianni (was #15) leave. All 15 cleared; 2011 Women Consider note removed.
_w2011 = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Ashlyn Harris', 'Alyssa Naeher',
          'Valerie Henderson', 'Allison Whitworth', 'Allison Lipsher', 'Brittany Cameron', 'Robyn Jones',
          'Brett Maron', 'Ashley Phillips', 'Kati Jo Spisak', 'Katie Fraine', 'Michelle Betos']
assert len(_w2011) == 15 and len(set(_w2011)) == 15
assert sorted(won_hist[2011]) == sorted(
    [n for n in _w2011 if n not in ('Allison Whitworth', 'Brett Maron', 'Kati Jo Spisak')]
    + ['Adrianna Franch', 'Chantel Jones', 'Jillian Mastroianni']), won_hist[2011]
won_hist[2011] = _w2011
# Billy (Dec 21, 2026, t280u): 1987 Men #1-#15 = Vanole, Duback, Brcic, Nogueira, Swanner, DuBose, Mausser,
# Gorsek, Johns, Gettemeier, Harris, Cioffi, Radovich, Meola, Dodd. Ed Gettemeier (1987 Men Consider note) and
# Lou Cioffi (1987 Men Consider note) come in; Stephen Fuchs (was #10) and Kasey Keller (was #15) leave.
# #1-#4 cleared.
_m1987 = ['David Vanole', 'Jeff Duback', 'David Brcic', 'Victor Nogueira', 'Jamie Swanner', 'Winston DuBose',
          'Arnie Mausser', 'Jim Gorsek', 'P.J. Johns', 'Ed Gettemeier', 'Tim Harris', 'Lou Cioffi',
          'Dragan Radovich', 'Tony Meola', 'Mark Dodd']
assert len(_m1987) == 15 and len(set(_m1987)) == 15
assert sorted(r['name'] for r in by_year[1987]) == sorted(
    [n for n in _m1987 if n not in ('Ed Gettemeier', 'Lou Cioffi')] + ['Stephen Fuchs', 'Kasey Keller']), by_year[1987]
by_year[1987] = [{'year': 1987, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1987)]
_i1987 = [i for i, r in enumerate(men) if r['year'] == 1987]
assert _i1987 == list(range(_i1987[0], _i1987[-1] + 1)) and len(_i1987) == 15, _i1987
men[_i1987[0]:_i1987[-1] + 1] = by_year[1987]

# Billy (Dec 21, 2026, t283u): 2025 Men #1-#15 = Turner, Freese, Steffen, Horvath, Willis, Brady, Stuver,
# Celentano, dos Santos, Klinsmann, Frei, McCarthy, Slonina, Cohen, Hamid. Same 15 goalkeepers, reordered;
# #1-#11 cleared. 2025 Men Consider note: Patrick Schulte, Sean Johnson, John Pulskamp.
_m2025 = ['Matt Turner', 'Matt Freese', 'Zack Steffen', 'Ethan Horvath', 'Joe Willis', 'Chris Brady',
          'Brad Stuver', 'Roman Celentano', 'Carlos dos Santos', 'Jonathan Klinsmann', 'Stefan Frei',
          'John McCarthy', 'Gabriel Slonina', 'Josh Cohen', 'Bill Hamid']
assert len(_m2025) == 15 and len(set(_m2025)) == 15
assert sorted(r['name'] for r in by_year[2025]) == sorted(_m2025), by_year[2025]
by_year[2025] = [{'year': 2025, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2025)]
_i2025 = [i for i, r in enumerate(men) if r['year'] == 2025]
assert _i2025 == list(range(_i2025[0], _i2025[-1] + 1)) and len(_i2025) == 15, _i2025
men[_i2025[0]:_i2025[-1] + 1] = by_year[2025]

# Billy (Dec 21, 2026, t288u): 2010 Women "1 solo 2 barnhart 3 loyden 4 branam 5 naeher 6 harris
# 7 whitworth 8 cameron 9 henderson 10 philips 11 spisak 12 luckenbill 13 maron 14 r jones 15 fraine",
# "clear top top 14". #1-#15 = Hope Solo, Nicole Barnhart, Jillian Loyden, Jenni Branam, Alyssa Naeher,
# Ashlyn Harris, Allison Whitworth, Brittany Cameron, Valerie Henderson, Ashley Phillips, Kati Jo Spisak,
# Kristin Luckenbill, Brett Maron, Robyn Jones, Katie Fraine. Jenni Branam and Brett Maron (2010 Women
# Consider note) come in; Michelle Betos (was #10) and Briana Scurry (was #14) leave. #1-#14 cleared;
# 2010 Women Consider note removed.
_w2010 = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Jenni Branam', 'Alyssa Naeher',
          'Ashlyn Harris', 'Allison Whitworth', 'Brittany Cameron', 'Valerie Henderson', 'Ashley Phillips',
          'Kati Jo Spisak', 'Kristin Luckenbill', 'Brett Maron', 'Robyn Jones', 'Katie Fraine']
assert len(_w2010) == 15 and len(set(_w2010)) == 15
assert sorted(won_hist[2010]) == sorted(
    [n for n in _w2010 if n not in ('Jenni Branam', 'Brett Maron')]
    + ['Michelle Betos', 'Briana Scurry']), won_hist[2010]
won_hist[2010] = _w2010

# Billy (Dec 21, 2026, t291u): 1978 Men "1 mausser 2 mayer 3 rigby 4 ivanow 5 dubose 6 messing
# 7 radovich 8 kukendall 9 jokerst 10 arnautoff 11 stetler 12 duchateau 13 delorm 14 mishalow 15 may",
# "clear the top 10". #1-#15 = Arnie Mausser, Alan Mayer, Bob Rigby, Mike Ivanow, Winston DuBose,
# Shep Messing, Dragan Radovich, Kurt Kuykendall, Dave Jokerst, Peter Arnautoff, Bob Stetler,
# Gene DuChateau, Tad DeLorm, Bill Mishalow, Jim May. Dragan Radovich and Tad DeLorm (1978 Men
# Consider note) come in; Jim Gorsek (was #13) and Gary Allison (was #15) leave. #1-#10 cleared;
# 1978 Men Consider note removed.
_m1978 = ['Arnie Mausser', 'Alan Mayer', 'Bob Rigby', 'Mike Ivanow', 'Winston DuBose',
          'Shep Messing', 'Dragan Radovich', 'Kurt Kuykendall', 'Dave Jokerst', 'Peter Arnautoff',
          'Bob Stetler', 'Gene DuChateau', 'Tad DeLorm', 'Bill Mishalow', 'Jim May']
assert len(_m1978) == 15 and len(set(_m1978)) == 15
assert sorted(r['name'] for r in by_year[1978] if r['rank'] <= 15) == sorted(
    [n for n in _m1978 if n not in ('Dragan Radovich', 'Tad DeLorm')]
    + ['Jim Gorsek', 'Gary Allison']), by_year[1978]
by_year[1978] = [{'year': 1978, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1978)]
_i1978 = [i for i, r in enumerate(men) if r['year'] == 1978]
assert _i1978 == list(range(_i1978[0], _i1978[-1] + 1)) and len(_i1978) == 15, _i1978
men[_i1978[0]:_i1978[-1] + 1] = by_year[1978]

# Billy (Dec 21, 2026, t292u): 1986 Men "1 vanole 2 brcic 3 nogueira 4 mayer 5 swanner 6 dubose
# 7 gorsek 8 johns 9 mausser 10 harris 11 gettemeier 12 cioffi 13 radovich 14 duback 15 dodd",
# "clear the top 4". #1-#15 = David Vanole, David Brcic, Victor Nogueira, Alan Mayer, Jamie Swanner,
# Winston DuBose, Jim Gorsek, P.J. Johns, Arnie Mausser, Tim Harris, Ed Gettemeier, Lou Cioffi,
# Dragan Radovich, Jeff Duback, Mark Dodd. Alan Mayer (1986 Men Consider note) comes in;
# Stephen Fuchs (was #11) leaves. #1-#4 cleared; 1986 Men Consider note now Keith Van Eron.
_m1986 = ['David Vanole', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jamie Swanner',
          'Winston DuBose', 'Jim Gorsek', 'P.J. Johns', 'Arnie Mausser', 'Tim Harris',
          'Ed Gettemeier', 'Lou Cioffi', 'Dragan Radovich', 'Jeff Duback', 'Mark Dodd']
assert len(_m1986) == 15 and len(set(_m1986)) == 15
assert sorted(r['name'] for r in by_year[1986] if r['rank'] <= 15) == sorted(
    [n for n in _m1986 if n != 'Alan Mayer'] + ['Stephen Fuchs']), by_year[1986]
by_year[1986] = [{'year': 1986, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1986)]
_i1986 = [i for i, r in enumerate(men) if r['year'] == 1986]
assert _i1986 == list(range(_i1986[0], _i1986[-1] + 1)) and len(_i1986) == 15, _i1986
men[_i1986[0]:_i1986[-1] + 1] = by_year[1986]

# Billy (Dec 21, 2026, t293u): 1977 Men "1 mausser 2 mayer 3 messing 4 rigby 5 jokerst 6 mishalow
# 7 dubose 8 stetler 9 gorsek 10 may 11 arnautoff 12 duchateau 13 allison 14 kuykendall 15 radovich",
# "Clear all 15". #1-#15 = Arnie Mausser, Alan Mayer, Shep Messing, Bob Rigby, Dave Jokerst,
# Bill Mishalow, Winston DuBose, Bob Stetler, Jim Gorsek, Jim May, Peter Arnautoff, Gene DuChateau,
# Gary Allison, Kurt Kuykendall, Dragan Radovich. Dragan Radovich (1977 Men Consider note) comes in;
# Mike Ivanow (was #6) leaves. All 15 cleared; 1977 Men Consider note removed.
_m1977 = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst',
          'Bill Mishalow', 'Winston DuBose', 'Bob Stetler', 'Jim Gorsek', 'Jim May',
          'Peter Arnautoff', 'Gene DuChateau', 'Gary Allison', 'Kurt Kuykendall', 'Dragan Radovich']
assert len(_m1977) == 15 and len(set(_m1977)) == 15
assert sorted(r['name'] for r in by_year[1977] if r['rank'] <= 15) == sorted(
    [n for n in _m1977 if n != 'Dragan Radovich'] + ['Mike Ivanow']), by_year[1977]
by_year[1977] = [{'year': 1977, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1977)]
_i1977 = [i for i, r in enumerate(men) if r['year'] == 1977]
assert _i1977 == list(range(_i1977[0], _i1977[-1] + 1)) and len(_i1977) == 15, _i1977
men[_i1977[0]:_i1977[-1] + 1] = by_year[1977]

# Billy (Dec 21, 2026, t294u): 2008 Men "1 howard 2 friedel 3 guzan 4 hahnemann 5 busch 6 reis
# 7 hesmer 8 conway 9 rimando 10 hartman 11 perkins 12 cannon 13 wells 14 kennedy 15 pickens",
# "clear the top 5". #1-#15 = Tim Howard, Brad Friedel, Brad Guzan, Marcus Hahnemann, Jon Busch,
# Matt Reis, Will Hesmer, Jon Conway, Nick Rimando, Kevin Hartman, Troy Perkins, Joe Cannon,
# Zach Wells, Dan Kennedy, Matt Pickens. Jon Conway and Zach Wells (2008 Men Consider note) come in;
# Kasey Keller (was #10) and Andy Gruenebaum (was #12) leave. #1-#5 cleared; 2008 Men Consider note removed.
_m2008 = ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Marcus Hahnemann', 'Jon Busch',
          'Matt Reis', 'Will Hesmer', 'Jon Conway', 'Nick Rimando', 'Kevin Hartman',
          'Troy Perkins', 'Joe Cannon', 'Zach Wells', 'Dan Kennedy', 'Matt Pickens']
assert len(_m2008) == 15 and len(set(_m2008)) == 15
assert sorted(r['name'] for r in by_year[2008] if r['rank'] <= 15) == sorted(
    [n for n in _m2008 if n not in ('Jon Conway', 'Zach Wells')] + ['Kasey Keller', 'Andy Gruenebaum']), by_year[2008]
by_year[2008] = [{'year': 2008, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2008)]
_i2008 = [i for i, r in enumerate(men) if r['year'] == 2008]
assert _i2008 == list(range(_i2008[0], _i2008[-1] + 1)) and len(_i2008) == 15, _i2008
men[_i2008[0]:_i2008[-1] + 1] = by_year[2008]

# Billy (Dec 21, 2026, t295u): 2007 Men "1 howard 2 friedel 3 keller 4 guzan 5 hahnemann 6 perkins
# 7 reis 8 hartman 9 pickens 10 cannon 11 rimando 12 hesmer 13 busch 14 kennedy 15 gruenebaum",
# "clear top 15". #1-#15 = Tim Howard, Brad Friedel, Kasey Keller, Brad Guzan, Marcus Hahnemann,
# Troy Perkins, Matt Reis, Kevin Hartman, Matt Pickens, Joe Cannon, Nick Rimando, Will Hesmer,
# Jon Busch, Dan Kennedy, Andy Gruenebaum. Will Hesmer (2007 Men Consider note) comes in;
# Tony Meola (was #15) leaves. All 15 cleared; 2007 Men Consider note removed.
_m2007 = ['Tim Howard', 'Brad Friedel', 'Kasey Keller', 'Brad Guzan', 'Marcus Hahnemann',
          'Troy Perkins', 'Matt Reis', 'Kevin Hartman', 'Matt Pickens', 'Joe Cannon',
          'Nick Rimando', 'Will Hesmer', 'Jon Busch', 'Dan Kennedy', 'Andy Gruenebaum']
assert len(_m2007) == 15 and len(set(_m2007)) == 15
assert sorted(r['name'] for r in by_year[2007] if r['rank'] <= 15) == sorted(
    [n for n in _m2007 if n != 'Will Hesmer'] + ['Tony Meola']), by_year[2007]
by_year[2007] = [{'year': 2007, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2007)]
_i2007 = [i for i, r in enumerate(men) if r['year'] == 2007]
assert _i2007 == list(range(_i2007[0], _i2007[-1] + 1)) and len(_i2007) == 15, _i2007
men[_i2007[0]:_i2007[-1] + 1] = by_year[2007]

# Billy (Dec 21, 2026, t300u): 1976 Men "1 mausser 2 mayer 3 messing 4 rigby 5 jokerst 6 ivanow
# 7 stetler 8 may 9 mishalow 10 cohen", "clear the top 5". #1-#15 = Arnie Mausser, Alan Mayer,
# Shep Messing, Bob Rigby, Dave Jokerst, Mike Ivanow, Bob Stetler, Jim May, Bill Mishalow,
# Mickey Cohen; #11-#15 = the remaining 5 in their existing relative order: Winston DuBose,
# Gene DuChateau, Kurt Kuykendall, Gary Allison, Peter Arnautoff. Same 15 goalkeepers, reordered.
# #1-#5 cleared.
_m1976 = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst',
          'Mike Ivanow', 'Bob Stetler', 'Jim May', 'Bill Mishalow', 'Mickey Cohen',
          'Winston DuBose', 'Gene DuChateau', 'Kurt Kuykendall', 'Gary Allison', 'Peter Arnautoff']
assert len(_m1976) == 15 and len(set(_m1976)) == 15
assert sorted(r['name'] for r in by_year[1976] if r['rank'] <= 15) == sorted(_m1976), by_year[1976]
by_year[1976] = [{'year': 1976, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1976)]
_i1976 = [i for i, r in enumerate(men) if r['year'] == 1976]
assert _i1976 == list(range(_i1976[0], _i1976[-1] + 1)) and len(_i1976) == 15, _i1976
men[_i1976[0]:_i1976[-1] + 1] = by_year[1976]

# Billy (Dec 21, 2026, t301u): 2022 Women "1 bixby 2 kingsbury 3 naeher 4 campbell 5 murphy 6 franch
# 7 tullis-joyce 8 betos 9 mcglynn 10 harris 11 fraine 12 gay 13 boyd 14 rowland 15 miller",
# "clear all 15". #1-#15 = Bella Bixby, Aubrey Kingsbury, Alyssa Naeher, Jane Campbell, Casey Murphy,
# Adrianna Franch, Phallon Tullis-Joyce, Michelle Betos, Mandy McGlynn, Ashlyn Harris, Katie Fraine,
# Adelaide Gay, Emily Boyd, Katelyn Rowland, Cassie Miller. Same 15 goalkeepers, reordered. All 15 cleared.
_w2022 = ['Bella Bixby', 'Aubrey Kingsbury', 'Alyssa Naeher', 'Jane Campbell', 'Casey Murphy',
          'Adrianna Franch', 'Phallon Tullis-Joyce', 'Michelle Betos', 'Mandy McGlynn', 'Ashlyn Harris',
          'Katie Fraine', 'Adelaide Gay', 'Emily Boyd', 'Katelyn Rowland', 'Cassie Miller']
assert len(_w2022) == 15 and len(set(_w2022)) == 15
assert sorted(s[2] for s in won_recent[2022]) == sorted(_w2022), won_recent[2022]
won_recent[2022] = [(None, None, n) for n in _w2022]

# Billy (Dec 21, 2026, t50u): 1993 Men "1 meola 2 friedel 3 dodd 4 keller 5 sommer 6 feuer
# 7 johnston 8 nogueira 9 swanner 10 simpson 11 duback 12 cannon 13 hahnemann", "clear the top 6".
# #1-#13 = Tony Meola, Brad Friedel, Mark Dodd, Kasey Keller, Juergen Sommer, Ian Feuer, Pat Johnston,
# Victor Nogueira, Jamie Swanner, Mark Simpson, Jeff Duback, Joe Cannon, Marcus Hahnemann;
# #14-#15 = the remaining 2 in their existing relative order: Kevin Hartman, Matt Reis.
# Same 15 goalkeepers, reordered. #1-#6 cleared; 1993 Men Consider note removed (all three now on the list).
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_m1993 = ['Tony Meola', 'Brad Friedel', 'Mark Dodd', 'Kasey Keller', 'Juergen Sommer',
          'Ian Feuer', 'Pat Johnston', 'Victor Nogueira', 'Jamie Swanner', 'Mark Simpson',
          'Jeff Duback', 'Joe Cannon', 'Marcus Hahnemann', 'Kevin Hartman', 'Matt Reis']
assert len(_m1993) == 15 and len(set(_m1993)) == 15
assert sorted(r['name'] for r in by_year[1993] if r['rank'] <= 15) == sorted(_m1993), by_year[1993]
by_year[1993] = [{'year': 1993, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1993)]
_i1993 = [i for i, r in enumerate(men) if r['year'] == 1993]
assert _i1993 == list(range(_i1993[0], _i1993[-1] + 1)) and len(_i1993) == 15, _i1993
men[_i1993[0]:_i1993[-1] + 1] = by_year[1993]

# Billy (Dec 21, 2026, t52u): 1993 Women "1 webber 2 harvey 3 wyant 4 griffin 5 richter 6 scurry
# 7 mead 8 finger 9 fahey 10 noonan 11 grissinger 12 hansen", "clear the top 11".
# #1-#12 = Saskia Webber, Mary Harvey, Kim Wyant, Amy Griffin, Karen Richter, Briana Scurry, Jen Mead,
# Shelley Finger, Erin Fahey, Tracy Noonan, Jen Grissinger, Maja Hansen;
# #13-#15 = the remaining 3 in their existing relative order: Janine Szpara, Rebecca Hornbacher, Melissa Moore.
# Same 15 goalkeepers, reordered. #1-#11 cleared. 1993 Women Consider note now Janine Szpara
# (Kim Wyant and Jen Mead are now on the list).
_w1993 = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter',
          'Briana Scurry', 'Jen Mead', 'Shelley Finger', 'Erin Fahey', 'Tracy Noonan',
          'Jen Grissinger', 'Maja Hansen', 'Janine Szpara', 'Rebecca Hornbacher', 'Melissa Moore']
assert len(_w1993) == 15 and len(set(_w1993)) == 15
assert sorted(won_hist[1993]) == sorted(_w1993), won_hist[1993]
won_hist[1993] = list(_w1993)

# Billy (Dec 21, 2026, t54u): 2021 Women "1 kingsbury 2 bixby 3 naeher 4 campbell 5 betos 6 franch
# 7 murphy 8 abby smith 9 fraine 10 heaberlin 11 c miller 12 rowland 13 harris 14 mcglynn 15 baldwin",
# "clear the top 7". #1-#15 = Aubrey Kingsbury, Bella Bixby, Alyssa Naeher, Jane Campbell, Michelle Betos,
# Adrianna Franch, Casey Murphy, Abby Smith, Katie Fraine, Bryane Heaberlin, Cassie Miller, Katelyn Rowland,
# Lindsey Harris, Mandy McGlynn, Audrey Baldwin. Same 15 goalkeepers, reordered. #1-#7 cleared.
# 2021 Women Consider note removed (Murphy, Franch and Betos are all on the list).
_w2021 = ['Aubrey Kingsbury', 'Bella Bixby', 'Alyssa Naeher', 'Jane Campbell', 'Michelle Betos',
          'Adrianna Franch', 'Casey Murphy', 'Abby Smith', 'Katie Fraine', 'Bryane Heaberlin',
          'Cassie Miller', 'Katelyn Rowland', 'Lindsey Harris', 'Mandy McGlynn', 'Audrey Baldwin']
assert len(_w2021) == 15 and len(set(_w2021)) == 15
assert sorted(s[2] for s in won_recent[2021]) == sorted(_w2021), won_recent[2021]
won_recent[2021] = [(None, None, n) for n in _w2021]

# Billy (Dec 21, 2026): 1975 Men "1 rigby 2 mausser 3 ivanow 4 messing 5 mayer 6 nuttall 7 may",
# "clear the top 5". #1-#7 = Bob Rigby, Arnie Mausser, Mike Ivanow, Shep Messing, Alan Mayer, Bill Nuttall,
# Jim May; #8-#15 = the remaining 8 in their existing relative order: Dave Jokerst, Bill Mishalow,
# Winston DuBose, Bob Stetler, Norm Wingert, Mickey Cohen, Gene DuChateau, Bruce Arena.
# Same 15 goalkeepers, reordered. #1-#5 cleared.
_m1975 = ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall', 'Jim May',
          'Dave Jokerst', 'Bill Mishalow', 'Winston DuBose', 'Bob Stetler', 'Norm Wingert', 'Mickey Cohen',
          'Gene DuChateau', 'Bruce Arena']
assert len(_m1975) == 15 and len(set(_m1975)) == 15
assert sorted(r['name'] for r in by_year[1975] if r['rank'] <= 15) == sorted(_m1975), by_year[1975]
by_year[1975] = [{'year': 1975, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1975)]
_i1975 = [i for i, r in enumerate(men) if r['year'] == 1975]
assert _i1975 == list(range(_i1975[0], _i1975[-1] + 1)) and len(_i1975) == 15, _i1975
men[_i1975[0]:_i1975[-1] + 1] = by_year[1975]

# Billy (Dec 21, 2026): 2020 Women "1 kingsbury 2 naeher 3 harris 4 campbell 5 franch 6 eckerstrom
# 7 betos 8 heaberlin 9 harris", "clear top 7". #3 = Ashlyn Harris, #9 = Lindsey Harris.
# #1-#9 = Aubrey Kingsbury, Alyssa Naeher, Ashlyn Harris, Jane Campbell, Adrianna Franch, Britt Eckerstrom,
# Michelle Betos, Bryane Heaberlin, Lindsey Harris; #10-#15 = the remaining 6 in their existing relative order:
# Katie Fraine, Audrey Baldwin, Katelyn Rowland, Emily Armstrong, Megan Dorsey, Jennifer Pelley.
# Same 15 goalkeepers, reordered. #1-#7 cleared.
_w2020 = ['Aubrey Kingsbury', 'Alyssa Naeher', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch',
          'Britt Eckerstrom', 'Michelle Betos', 'Bryane Heaberlin', 'Lindsey Harris', 'Katie Fraine',
          'Audrey Baldwin', 'Katelyn Rowland', 'Emily Armstrong', 'Megan Dorsey', 'Jennifer Pelley']
assert len(_w2020) == 15 and len(set(_w2020)) == 15
assert sorted(s[2] for s in won_recent[2020]) == sorted(_w2020), won_recent[2020]
won_recent[2020] = [(None, None, n) for n in _w2020]

# Billy (Dec 21, 2026): 1992 Men "1 meola 2 dodd 3 keller 4 friedel 5 feuer 6 broujos 7 sommer 8 nogueira",
# "clear top 7". #1-#8 = Tony Meola, Mark Dodd, Kasey Keller, Brad Friedel, Ian Feuer, Nicky Broujos,
# Juergen Sommer, Victor Nogueira; #9-#15 = the remaining 7 in their existing relative order:
# Marcus Hahnemann, Jeff Duback, Jamie Swanner, Pat Johnston, Mark Simpson, Kevin Hartman, Joe Cannon.
# Same 15 goalkeepers, reordered. #1-#7 cleared.
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_m1992 = ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Ian Feuer', 'Nicky Broujos',
          'Juergen Sommer', 'Victor Nogueira', 'Marcus Hahnemann', 'Jeff Duback', 'Jamie Swanner',
          'Pat Johnston', 'Mark Simpson', 'Kevin Hartman', 'Joe Cannon']
assert len(_m1992) == 15 and len(set(_m1992)) == 15
assert sorted(r['name'] for r in by_year[1992] if r['rank'] <= 15) == sorted(_m1992), by_year[1992]
by_year[1992] = [{'year': 1992, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1992)]
_i1992 = [i for i, r in enumerate(men) if r['year'] == 1992]
assert _i1992 == list(range(_i1992[0], _i1992[-1] + 1)) and len(_i1992) == 15, _i1992
men[_i1992[0]:_i1992[-1] + 1] = by_year[1992]

# Billy (Dec 21, 2026): 1992 Women "1 webber 2 harvey 3 wyant 4 griffin 5 richter 6 wall 7 scurry
# 8 mead 9 finger 10 noonan 11 fahey", "clear top 10". #1-#11 = Saskia Webber, Mary Harvey, Kim Wyant,
# Amy Griffin, Karen Richter, Sue Wall, Briana Scurry, Jen Mead, Shelley Finger, Tracy Noonan, Erin Fahey;
# #12-#15 = the remaining 4 in their existing relative order: Janine Szpara, Skye Eddy, Maja Hansen,
# Rebecca Hornbacher. Same 15 goalkeepers, reordered. #1-#10 cleared.
_w1992 = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Sue Wall',
          'Briana Scurry', 'Jen Mead', 'Shelley Finger', 'Tracy Noonan', 'Erin Fahey', 'Janine Szpara',
          'Skye Eddy', 'Maja Hansen', 'Rebecca Hornbacher']
assert len(_w1992) == 15 and len(set(_w1992)) == 15
assert sorted(won_hist[1992]) == sorted(_w1992), won_hist[1992]
won_hist[1992] = list(_w1992)

# Billy (Dec 21, 2026): 2019 Women "1 naher 2 kingsbury 3 harris 4 campbell 5 franch 6 betos
# 7 heaberlin 8 harris", "clear top 5". #3 = Ashlyn Harris, #8 = Lindsey Harris.
# #1-#8 = Alyssa Naeher, Aubrey Kingsbury, Ashlyn Harris, Jane Campbell, Adrianna Franch, Michelle Betos,
# Bryane Heaberlin, Lindsey Harris; #9-#15 = the remaining 7 in their existing relative order:
# Britt Eckerstrom, Megan Dorsey, Audrey Baldwin, Haley Kopmeyer, Emily Dolan, Nicole Barnhart, Katie Fraine.
# Same 15 goalkeepers, reordered. #1-#5 cleared.
_w2019 = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch',
          'Michelle Betos', 'Bryane Heaberlin', 'Lindsey Harris', 'Britt Eckerstrom', 'Megan Dorsey',
          'Audrey Baldwin', 'Haley Kopmeyer', 'Emily Dolan', 'Nicole Barnhart', 'Katie Fraine']
assert len(_w2019) == 15 and len(set(_w2019)) == 15
assert sorted(s[2] for s in won_recent[2019]) == sorted(_w2019), won_recent[2019]
won_recent[2019] = [(None, None, n) for n in _w2019]

# Billy (Dec 21, 2026): 1974 Men "1 rigby 2 ivanow 3 winter 4 mayer 5 messing 6 nuttall 7 jokerst
# 8 wingert 9 cohen", "clear top 5". #1-#9 = Bob Rigby, Mike Ivanow, Mike Winter, Alan Mayer, Shep Messing,
# Bill Nuttall, Dave Jokerst, Norm Wingert, Mickey Cohen; #10-#15 = the remaining 6 in their existing
# relative order: Arnie Mausser, Bill Mishalow, Bob Stetler, Bruce Arena, Jim May, Winston DuBose.
# Same 15 goalkeepers, reordered. #1-#5 cleared.
_m1974 = ['Bob Rigby', 'Mike Ivanow', 'Mike Winter', 'Alan Mayer', 'Shep Messing', 'Bill Nuttall',
          'Dave Jokerst', 'Norm Wingert', 'Mickey Cohen', 'Arnie Mausser', 'Bill Mishalow', 'Bob Stetler',
          'Bruce Arena', 'Jim May', 'Winston DuBose']
assert len(_m1974) == 15 and len(set(_m1974)) == 15
assert sorted(r['name'] for r in by_year[1974] if r['rank'] <= 15) == sorted(_m1974), by_year[1974]
by_year[1974] = [{'year': 1974, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1974)]
_i1974 = [i for i, r in enumerate(men) if r['year'] == 1974]
assert _i1974 == list(range(_i1974[0], _i1974[-1] + 1)) and len(_i1974) == 15, _i1974
men[_i1974[0]:_i1974[-1] + 1] = by_year[1974]

# Billy (Dec 21, 2026): 2003 Men "1 friedel 2 keller 3 howard 4 hahnemann 5 cannon 6 hartman 7 busch
# 8 thornton 9 rimando 10 meola 11 walker 12 garlick", "clear the top 11".
# #1-#12 = Brad Friedel, Kasey Keller, Tim Howard, Marcus Hahnemann, Joe Cannon, Kevin Hartman, Jon Busch,
# Zach Thornton, Nick Rimando, Tony Meola, Jonny Walker, Scott Garlick; #13-#15 = the remaining 3 in their
# existing relative order: Matt Reis, Brad Guzan, Bo Oshoniyi. Same 15 goalkeepers, reordered. #1-#11 cleared.
_m2003 = ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Marcus Hahnemann', 'Joe Cannon', 'Kevin Hartman',
          'Jon Busch', 'Zach Thornton', 'Nick Rimando', 'Tony Meola', 'Jonny Walker', 'Scott Garlick',
          'Matt Reis', 'Brad Guzan', 'Bo Oshoniyi']
assert len(_m2003) == 15 and len(set(_m2003)) == 15
assert sorted(r['name'] for r in by_year[2003] if r['rank'] <= 15) == sorted(_m2003), by_year[2003]
by_year[2003] = [{'year': 2003, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2003)]
_i2003 = [i for i, r in enumerate(men) if r['year'] == 2003]
assert _i2003 == list(range(_i2003[0], _i2003[-1] + 1)) and len(_i2003) == 15, _i2003
men[_i2003[0]:_i2003[-1] + 1] = by_year[2003]

# Billy (Dec 21, 2026): 1973 Men "1 rigby 2 winter 3 ivanow 4 jokerst 5 wingert 6 messing
# 7 cohen 8 nuttall 9 arena 10 zorumski", "clear the top 3". #1-#10 = Bob Rigby, Mike Winter, Mike Ivanow,
# Dave Jokerst, Norm Wingert, Shep Messing, Mickey Cohen, Bill Nuttall, Bruce Arena, Chuck Zorumski;
# #11-#15 = the remaining keepers in their existing relative order: Alan Mayer, Arnie Mausser, Bill Mishalow,
# Bob Stetler, Jim May. Chuck Zorumski (1973 Men Consider note) comes in; Kurt Kuykendall (was #15) leaves.
# #1-#3 cleared; 1973 Men Consider note now Frank Tusinski, Gary Allison, Gene DuChateau.
_m1973 = ['Bob Rigby', 'Mike Winter', 'Mike Ivanow', 'Dave Jokerst', 'Norm Wingert',
          'Shep Messing', 'Mickey Cohen', 'Bill Nuttall', 'Bruce Arena', 'Chuck Zorumski',
          'Alan Mayer', 'Arnie Mausser', 'Bill Mishalow', 'Bob Stetler', 'Jim May']
assert len(_m1973) == 15 and len(set(_m1973)) == 15
assert sorted(r['name'] for r in by_year[1973] if r['rank'] <= 15) == sorted(
    [n for n in _m1973 if n != 'Chuck Zorumski'] + ['Kurt Kuykendall']), by_year[1973]
by_year[1973] = [{'year': 1973, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1973)]
_i1973 = [i for i, r in enumerate(men) if r['year'] == 1973]
assert _i1973 == list(range(_i1973[0], _i1973[-1] + 1)) and len(_i1973) == 15, _i1973
men[_i1973[0]:_i1973[-1] + 1] = by_year[1973]

# Billy (Dec 21, 2026): 2003 Women "1 scurry 2 mullinix 3 beene 4 luckenbill 5 branam 6 solo",
# "clear the top 5". #1-#6 = Briana Scurry, Siri Mullinix, LaKeysia Beene, Kristin Luckenbill, Jenni Branam,
# Hope Solo; #7-#15 = the remaining 9 in their existing relative order: Nicole Barnhart, Meghann Burke,
# Maite Zabala, Ruth Montgomery, Ashlyn Harris, Jillian Loyden, Kati Jo Spisak, Aly Winget, Cori Alexander.
# Same 15 goalkeepers, reordered. #1-#5 cleared.
_w2003 = ['Briana Scurry', 'Siri Mullinix', 'LaKeysia Beene', 'Kristin Luckenbill', 'Jenni Branam',
          'Hope Solo', 'Nicole Barnhart', 'Meghann Burke', 'Maite Zabala', 'Ruth Montgomery', 'Ashlyn Harris',
          'Jillian Loyden', 'Kati Jo Spisak', 'Aly Winget', 'Cori Alexander']
assert len(_w2003) == 15 and len(set(_w2003)) == 15
assert sorted(won_hist[2003]) == sorted(_w2003), won_hist[2003]
won_hist[2003] = list(_w2003)

# Billy (Dec 21, 2026): 2018 Women "1 naeher 2 A harris 3 campbell 4 franch 5 kingsbury 6 smith 7 betos
# 8 fraine 9 heaberlin 10 kopmeyer 11 L harris 12 eckerstrom 13 barnhart", "clear the top 13".
# #1-#13 = Alyssa Naeher, Ashlyn Harris, Jane Campbell, Adrianna Franch, Aubrey Kingsbury, Abby Smith,
# Michelle Betos, Katie Fraine, Bryane Heaberlin, Haley Kopmeyer, Lindsey Harris, Britt Eckerstrom, Nicole Barnhart;
# #14-#15 = the remaining keepers in their existing relative order: Adelaide Gay, Didi Haracic.
# Jane Campbell and Bryane Heaberlin (both in the 2018 Women Consider note) come in; the two lowest-ranked
# unlisted keepers, Megan Dorsey (was #11) and Audrey Baldwin (was #13), leave the list and join the Consider note.
_w2018 = ['Alyssa Naeher', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Aubrey Kingsbury', 'Abby Smith',
          'Michelle Betos', 'Katie Fraine', 'Bryane Heaberlin', 'Haley Kopmeyer', 'Lindsey Harris',
          'Britt Eckerstrom', 'Nicole Barnhart', 'Adelaide Gay', 'Didi Haracic']
assert len(_w2018) == 15 and len(set(_w2018)) == 15
_prev2018 = [s[2] for s in won_recent[2018]]
assert _prev2018 == ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Aubrey Kingsbury', 'Katie Fraine',
    'Haley Kopmeyer', 'Michelle Betos', 'Adelaide Gay', 'Didi Haracic', 'Lindsey Harris', 'Megan Dorsey',
    'Britt Eckerstrom', 'Audrey Baldwin', 'Nicole Barnhart', 'Abby Smith'], _prev2018
won_recent[2018] = [(None, None, n) for n in _w2018]

# Billy (Dec 21, 2026): 2002 Men "1 friedel 2 keller 3 howard 4 cannon 5 hartman 6 hahnemann 7 meola
# 8 rimando 9 busch 10 garlick 11 thornton 12 walker 13 sommer 14 presthus 15 reis", "clear top 9".
# #1-#15 = Brad Friedel, Kasey Keller, Tim Howard, Joe Cannon, Kevin Hartman, Marcus Hahnemann, Tony Meola,
# Nick Rimando, Jon Busch, Scott Garlick, Zach Thornton, Jonny Walker, Juergen Sommer, Tom Presthus, Matt Reis.
# Jonny Walker and Juergen Sommer (both in the 2002 Men Consider note) come in; Brad Guzan (was #12) and
# Bo Oshoniyi (was #14) leave the list and join the Consider note. #1-#9 cleared.
_m2002 = ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Joe Cannon', 'Kevin Hartman', 'Marcus Hahnemann',
          'Tony Meola', 'Nick Rimando', 'Jon Busch', 'Scott Garlick', 'Zach Thornton', 'Jonny Walker',
          'Juergen Sommer', 'Tom Presthus', 'Matt Reis']
assert len(_m2002) == 15 and len(set(_m2002)) == 15
assert sorted(r['name'] for r in by_year[2002] if r['rank'] <= 15) == sorted(
    [n for n in _m2002 if n not in ('Jonny Walker', 'Juergen Sommer')] + ['Brad Guzan', 'Bo Oshoniyi']), by_year[2002]
by_year[2002] = [{'year': 2002, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2002)]
_i2002 = [i for i, r in enumerate(men) if r['year'] == 2002]
assert _i2002 == list(range(_i2002[0], _i2002[-1] + 1)) and len(_i2002) == 15, _i2002
men[_i2002[0]:_i2002[-1] + 1] = by_year[2002]

# Billy (Dec 21, 2026): 2001 Men "1 friedel 2 keller 3 howard 4 cannon 5 thornton 6 hartman 7 rimando
# 8 presthus 9 meola 10 sommer 11 hahnemann", "clear top 11".
# #1-#11 = Brad Friedel, Kasey Keller, Tim Howard, Joe Cannon, Zach Thornton, Kevin Hartman, Nick Rimando,
# Tom Presthus, Tony Meola, Juergen Sommer, Marcus Hahnemann; #12-#15 = the remaining 4 in their existing
# relative order: Matt Reis, Jon Busch, Ian Feuer, Bo Oshoniyi. Same 15 goalkeepers, reordered. #1-#11 cleared.
_m2001 = ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Joe Cannon', 'Zach Thornton', 'Kevin Hartman',
          'Nick Rimando', 'Tom Presthus', 'Tony Meola', 'Juergen Sommer', 'Marcus Hahnemann', 'Matt Reis',
          'Jon Busch', 'Ian Feuer', 'Bo Oshoniyi']
assert len(_m2001) == 15 and len(set(_m2001)) == 15
assert sorted(r['name'] for r in by_year[2001] if r['rank'] <= 15) == sorted(_m2001), by_year[2001]
by_year[2001] = [{'year': 2001, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2001)]
_i2001 = [i for i, r in enumerate(men) if r['year'] == 2001]
assert _i2001 == list(range(_i2001[0], _i2001[-1] + 1)) and len(_i2001) == 15, _i2001
men[_i2001[0]:_i2001[-1] + 1] = by_year[2001]

# Billy (Dec 21, 2026): 1989 Men "1 meola 2 vanole 3 duback 4 dubose 5 white 6 nogueira 7 swanner
# 8 johns 9 brcic 10 dodd", "clear top 4".
# #1-#10 = Tony Meola, David Vanole, Jeff Duback, Winston DuBose, Mark White, Victor Nogueira,
# Jamie Swanner, P.J. Johns, David Brcic, Mark Dodd; #11-#15 = the remaining 5 in their existing relative
# order: Kasey Keller, Brad Friedel, Juergen Sommer, Pat Johnston, Dragan Radovich. Same 15 goalkeepers,
# reordered. #1-#4 cleared. Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_m1989 = ['Tony Meola', 'David Vanole', 'Jeff Duback', 'Winston DuBose', 'Mark White', 'Victor Nogueira',
          'Jamie Swanner', 'P.J. Johns', 'David Brcic', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel',
          'Juergen Sommer', 'Pat Johnston', 'Dragan Radovich']
assert len(_m1989) == 15 and len(set(_m1989)) == 15
assert sorted(r['name'] for r in by_year[1989] if r['rank'] <= 15) == sorted(_m1989), by_year[1989]
by_year[1989] = [{'year': 1989, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1989)]
_i1989 = [i for i, r in enumerate(men) if r['year'] == 1989]
assert _i1989 == list(range(_i1989[0], _i1989[-1] + 1)) and len(_i1989) == 15, _i1989
men[_i1989[0]:_i1989[-1] + 1] = by_year[1989]

# Billy (Dec 21, 2026): 1972 Men "1 winter 2 ivanow 3 messing 4 jokerst", "clear the top 3".
# #1-#4 = Mike Winter, Mike Ivanow, Shep Messing, Dave Jokerst; #5-#15 = the remaining 11 in their existing
# relative order: Bob Rigby, Alan Mayer, Bill Nuttall, Mickey Cohen, Arnie Mausser, Norm Wingert,
# Frank Tusinski, Bill Mishalow, Bruce Arena, Bob Stetler, Chuck Zorumski. Same 15 goalkeepers, reordered.
# #1-#3 cleared.
_m1972 = ['Mike Winter', 'Mike Ivanow', 'Shep Messing', 'Dave Jokerst', 'Bob Rigby', 'Alan Mayer',
          'Bill Nuttall', 'Mickey Cohen', 'Arnie Mausser', 'Norm Wingert', 'Frank Tusinski', 'Bill Mishalow',
          'Bruce Arena', 'Bob Stetler', 'Chuck Zorumski']
assert len(_m1972) == 15 and len(set(_m1972)) == 15
assert sorted(r['name'] for r in by_year[1972] if r['rank'] <= 15) == sorted(_m1972), by_year[1972]
by_year[1972] = [{'year': 1972, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1972)]
_i1972 = [i for i, r in enumerate(men) if r['year'] == 1972]
assert _i1972 == list(range(_i1972[0], _i1972[-1] + 1)) and len(_i1972) == 15, _i1972
men[_i1972[0]:_i1972[-1] + 1] = by_year[1972]

# Billy (Dec 21, 2026): 2000 Men "1 keller 2 friedel 3 meola 4 hartman 5 thornton 6 rimando 7 cannon
# 8 feuer 9 howard 10 presthus", "clear top 10".
# #1-#10 = Kasey Keller, Brad Friedel, Tony Meola, Kevin Hartman, Zach Thornton, Nick Rimando, Joe Cannon,
# Ian Feuer, Tim Howard, Tom Presthus; #11-#15 = the remaining 5 in their existing relative order:
# Marcus Hahnemann, Matt Reis, Jon Busch, Juergen Sommer, Bo Oshoniyi. Same 15 goalkeepers, reordered. #1-#10 cleared.
_m2000 = ['Kasey Keller', 'Brad Friedel', 'Tony Meola', 'Kevin Hartman', 'Zach Thornton', 'Nick Rimando',
          'Joe Cannon', 'Ian Feuer', 'Tim Howard', 'Tom Presthus', 'Marcus Hahnemann', 'Matt Reis',
          'Jon Busch', 'Juergen Sommer', 'Bo Oshoniyi']
assert len(_m2000) == 15 and len(set(_m2000)) == 15
assert sorted(r['name'] for r in by_year[2000] if r['rank'] <= 15) == sorted(_m2000), by_year[2000]
by_year[2000] = [{'year': 2000, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2000)]
_i2000 = [i for i, r in enumerate(men) if r['year'] == 2000]
assert _i2000 == list(range(_i2000[0], _i2000[-1] + 1)) and len(_i2000) == 15, _i2000
men[_i2000[0]:_i2000[-1] + 1] = by_year[2000]

# Billy (Dec 21, 2026): 2000 Women "1 mullinix 2 scurry 3 beene 4 solo 5 branam 6 webber 7 noonan
# 8 pagliarulo 9 mead 10 fahey 11 finger", "clear top 9".
# #1-#11 = Siri Mullinix, Briana Scurry, LaKeysia Beene, Hope Solo, Jenni Branam, Saskia Webber, Tracy Noonan,
# Jaime Pagliarulo, Jen Mead, Erin Fahey, Shelley Finger; #12-#15 = the remaining 4 in their existing relative
# order: Melissa Moore, Rebecca Hornbacher, Janine Szpara, Kristin Luckenbill. Same 15 goalkeepers, reordered.
# #1-#9 cleared.
_w2000 = ['Siri Mullinix', 'Briana Scurry', 'LaKeysia Beene', 'Hope Solo', 'Jenni Branam', 'Saskia Webber',
          'Tracy Noonan', 'Jaime Pagliarulo', 'Jen Mead', 'Erin Fahey', 'Shelley Finger', 'Melissa Moore',
          'Rebecca Hornbacher', 'Janine Szpara', 'Kristin Luckenbill']
assert len(_w2000) == 15 and len(set(_w2000)) == 15
assert sorted(s[2] for s in won_recent[2000]) == sorted(_w2000), won_recent[2000]
won_recent[2000] = [(None, None, n) for n in _w2000]

# Billy (Dec 21, 2026): 1988 Men "1 vanole 2 meola 3 duback 4 dubose 5 forsek 6 nogeira 7 johns
# 8 brcic", "clear top 4". "forsek" = Jim Gorsek; "nogeira" = Victor Nogueira.
# #1-#8 = David Vanole, Tony Meola, Jeff Duback, Winston DuBose, Jim Gorsek, Victor Nogueira, P.J. Johns,
# David Brcic; #9-#15 = the remaining 7 in their existing relative order: Kasey Keller, Brad Friedel, Mark Dodd,
# Tim Harris, Jamie Swanner, Arnie Mausser, Dragan Radovich. Same 15 goalkeepers, reordered. #1-#4 cleared.
_m1988 = ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Jim Gorsek', 'Victor Nogueira',
          'P.J. Johns', 'David Brcic', 'Kasey Keller', 'Brad Friedel', 'Mark Dodd', 'Tim Harris',
          'Jamie Swanner', 'Arnie Mausser', 'Dragan Radovich']
assert len(_m1988) == 15 and len(set(_m1988)) == 15
assert sorted(r['name'] for r in by_year[1988] if r['rank'] <= 15) == sorted(_m1988), by_year[1988]
by_year[1988] = [{'year': 1988, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1988)]
_i1988 = [i for i, r in enumerate(men) if r['year'] == 1988]
assert _i1988 == list(range(_i1988[0], _i1988[-1] + 1)) and len(_i1988) == 15, _i1988
men[_i1988[0]:_i1988[-1] + 1] = by_year[1988]

# Billy (Dec 22, 2026): 1999 Women "1 scurry 2 webber 3 nooan 4 mullinix 5 mead 6 fahey 7 pagliarulo
# 8 finger 9 moore 10 beene", "clear top 4". "nooan" = Tracy Noonan.
# #1-#10 = Briana Scurry, Saskia Webber, Tracy Noonan, Siri Mullinix, Jen Mead, Erin Fahey, Jaime Pagliarulo,
# Shelley Finger, Melissa Moore, LaKeysia Beene; #11-#15 = the remaining 5 in their existing relative order:
# Janine Szpara, Rebecca Hornbacher, Hope Solo, Danielle Dion, Kristin Luckenbill. Same 15 goalkeepers, reordered.
# #1-#4 cleared.
_w1999 = ['Briana Scurry', 'Saskia Webber', 'Tracy Noonan', 'Siri Mullinix', 'Jen Mead', 'Erin Fahey',
          'Jaime Pagliarulo', 'Shelley Finger', 'Melissa Moore', 'LaKeysia Beene', 'Janine Szpara',
          'Rebecca Hornbacher', 'Hope Solo', 'Danielle Dion', 'Kristin Luckenbill']
assert len(_w1999) == 15 and len(set(_w1999)) == 15
if 1999 in won_recent:
    assert sorted(s[2] for s in won_recent[1999]) == sorted(_w1999), won_recent[1999]
    won_recent[1999] = [(None, None, n) for n in _w1999]
else:
    assert sorted(won_hist[1999]) == sorted(_w1999), won_hist[1999]
    won_hist[1999] = list(_w1999)

# Billy (Dec 22, 2026): 2012 Men "1 howard 2 guzan 3 friedel 4 rimando 5 hamid 6 Sean johnson 7 kennedy
# 8 busch 9 gruenebaum 10 cannon 11 hartman 12 pickens 13 hall 14 perkins 15 s clark", "clear those 15".
# #1-#15 = Tim Howard, Brad Guzan, Brad Friedel, Nick Rimando, Bill Hamid, Sean Johnson, Dan Kennedy, Jon Busch,
# Andy Gruenebaum, Joe Cannon, Kevin Hartman, Matt Pickens, Tally Hall, Troy Perkins, Steve Clark.
# Bill Hamid, Sean Johnson and Kevin Hartman (all in the 2012 Men Consider note) come in; Joe Bendik (was #9),
# Matt Reis (was #13) and Clint Irwin (was #14) leave the list. All 15 cleared; 2012 Men Consider note removed.
_m2012 = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Bill Hamid', 'Sean Johnson',
          'Dan Kennedy', 'Jon Busch', 'Andy Gruenebaum', 'Joe Cannon', 'Kevin Hartman', 'Matt Pickens',
          'Tally Hall', 'Troy Perkins', 'Steve Clark']
assert len(_m2012) == 15 and len(set(_m2012)) == 15
assert sorted(r['name'] for r in by_year[2012] if r['rank'] <= 15) == sorted(
    [n for n in _m2012 if n not in ('Bill Hamid', 'Sean Johnson', 'Kevin Hartman')]
    + ['Joe Bendik', 'Matt Reis', 'Clint Irwin']), by_year[2012]
by_year[2012] = [{'year': 2012, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2012)]
_i2012 = [i for i, r in enumerate(men) if r['year'] == 2012]
assert _i2012 == list(range(_i2012[0], _i2012[-1] + 1)) and len(_i2012) == 15, _i2012
men[_i2012[0]:_i2012[-1] + 1] = by_year[2012]

# Billy (Dec 22, 2026): 2012 Women "1 solo 2 barnhart 3 loyden 4 naeher 5 harris 6 betos 7 cameron 8 c jones
# 9 philips 10 r jones 11 maron 12 henderson 13 fraine 14 lipsher 15 stout", "clear the top 6".
# #1-#15 = Hope Solo, Nicole Barnhart, Jillian Loyden, Alyssa Naeher, Ashlyn Harris, Michelle Betos,
# Brittany Cameron, Chantel Jones, Ashley Phillips, Robyn Jones, Brett Maron, Valerie Henderson, Katie Fraine,
# Allison Lipsher, Libby Stout. Brett Maron and Libby Stout (both in the 2012 Women Consider note) come in;
# Adrianna Franch (was #13) and Emily Oliver (was #15) leave the list. #1-#6 cleared.
_w2012 = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Alyssa Naeher', 'Ashlyn Harris', 'Michelle Betos',
          'Brittany Cameron', 'Chantel Jones', 'Ashley Phillips', 'Robyn Jones', 'Brett Maron',
          'Valerie Henderson', 'Katie Fraine', 'Allison Lipsher', 'Libby Stout']
assert len(_w2012) == 15 and len(set(_w2012)) == 15
_w2012_prev = [n for n in _w2012 if n not in ('Brett Maron', 'Libby Stout')] + ['Adrianna Franch', 'Emily Oliver']
if 2012 in won_recent:
    assert sorted(s_[2] for s_ in won_recent[2012]) == sorted(_w2012_prev), won_recent[2012]
    won_recent[2012] = [(None, None, n) for n in _w2012]
else:
    assert sorted(won_hist[2012]) == sorted(_w2012_prev), won_hist[2012]
    won_hist[2012] = list(_w2012)

# Billy (Dec 22, 2026): 2010 Men "1 howard 2 friedel 3 guzan 4 hahnemann 5 rimando 6 perkins 7 hartman
# 8 busch 9 perkins 10 hesmer 11 keller 12 thornton 13 s johnson 14 hamid 15 clark", "clear those 15";
# "9 should be pickens, sorry".
# #1-#15 = Tim Howard, Brad Friedel, Brad Guzan, Marcus Hahnemann, Nick Rimando, Troy Perkins, Kevin Hartman,
# Jon Busch, Matt Pickens, Will Hesmer, Kasey Keller, Zach Thornton, Sean Johnson, Bill Hamid, Steve Clark.
# Will Hesmer, Zach Thornton, Sean Johnson and Bill Hamid (all in the 2010 Men Consider note) come in;
# Joe Cannon (was #7), Matt Reis (was #8), Andy Gruenebaum (was #10) and Dan Kennedy (was #11) leave the list.
# All 15 cleared; 2010 Men Consider note removed.
_m2010 = ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Marcus Hahnemann', 'Nick Rimando', 'Troy Perkins',
          'Kevin Hartman', 'Jon Busch', 'Matt Pickens', 'Will Hesmer', 'Kasey Keller', 'Zach Thornton',
          'Sean Johnson', 'Bill Hamid', 'Steve Clark']
assert len(_m2010) == 15 and len(set(_m2010)) == 15
assert sorted(r['name'] for r in by_year[2010] if r['rank'] <= 15) == sorted(
    [n for n in _m2010 if n not in ('Will Hesmer', 'Zach Thornton', 'Sean Johnson', 'Bill Hamid')]
    + ['Joe Cannon', 'Matt Reis', 'Andy Gruenebaum', 'Dan Kennedy']), by_year[2010]
by_year[2010] = [{'year': 2010, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2010)]
_i2010 = [i for i, r in enumerate(men) if r['year'] == 2010]
assert _i2010 == list(range(_i2010[0], _i2010[-1] + 1)) and len(_i2010) == 15, _i2010
men[_i2010[0]:_i2010[-1] + 1] = by_year[2010]

# Billy (Dec 22, 2026): 1970 Men "1-15 in order. clear these all": Orest Banach, Joe Right, Dave Jokerst,
# Sandy Feher (up from Consider), Mike Ivanow, Victor Gerley (up from Consider), Gary DeLong, Shep Messing,
# Ron Mella, Bill Nuttall, Cal Kern, Norm Wingert, Joe Baum, Mickey Cohen, Bob Rigby.
# Sandy Feher and Victor Gerley (both in the 1970 Men Consider note) come in; Alan Mayer (was #13) and
# Dave Robben (was #15) leave the list. All 15 cleared; 1970 Men Consider note removed.
_m1970 = ['Orest Banach', 'Joe Right', 'Dave Jokerst', 'Sandy Feher', 'Mike Ivanow', 'Victor Gerley',
          'Gary DeLong', 'Shep Messing', 'Ron Mella', 'Bill Nuttall', 'Cal Kern', 'Norm Wingert',
          'Joe Baum', 'Mickey Cohen', 'Bob Rigby']
assert len(_m1970) == 15 and len(set(_m1970)) == 15
assert sorted(r['name'] for r in by_year[1970] if r['rank'] <= 15) == sorted(
    [n for n in _m1970 if n not in ('Sandy Feher', 'Victor Gerley')] + ['Alan Mayer', 'Dave Robben']), by_year[1970]
by_year[1970] = [{'year': 1970, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1970)]
_i1970 = [i for i, r in enumerate(men) if r['year'] == 1970]
assert _i1970 == list(range(_i1970[0], _i1970[-1] + 1)) and len(_i1970) == 15, _i1970
men[_i1970[0]:_i1970[-1] + 1] = by_year[1970]

# Billy (Dec 22, 2026): 1995 Women "1 scurry 2 webber 3 harvey 4 wyant 5 richter 6 romero 7 mead 8 hansen
# 9 noonan 10 grissinger 11 fahey 12 carr 13 moore 14 pagliarulo 15 hornbacher", "clear the 15".
# #1-#15 = Briana Scurry, Saskia Webber, Mary Harvey, Kim Wyant, Karen Richter, Karen Romero, Jen Mead,
# Maja Hansen, Tracy Noonan, Jen Grissinger, Erin Fahey, Melissa Carr, Melissa Moore, Jaime Pagliarulo,
# Rebecca Hornbacher. Melissa Moore and Jaime Pagliarulo (both in the 1995 Women Consider note) come in;
# Janine Szpara (was #4) and Shelley Finger (was #9) leave the list. All 15 cleared; 1995 Women Consider note removed.
_w1995 = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Karen Richter', 'Karen Romero',
          'Jen Mead', 'Maja Hansen', 'Tracy Noonan', 'Jen Grissinger', 'Erin Fahey', 'Melissa Carr',
          'Melissa Moore', 'Jaime Pagliarulo', 'Rebecca Hornbacher']
assert len(_w1995) == 15 and len(set(_w1995)) == 15
_w1995_prev = [n for n in _w1995 if n not in ('Melissa Moore', 'Jaime Pagliarulo')] + ['Janine Szpara', 'Shelley Finger']
assert 1995 in won_hist, sorted(won_recent)
assert sorted(won_hist[1995]) == sorted(_w1995_prev), won_hist[1995]
won_hist[1995] = list(_w1995)

# Billy (Dec 22, 2026): 2025 Women "1 dickey 2 kingsbury 3 mcglynn 4 campbell 5 tullis-joyce 6 bloomer
# 7 anderson 8 c murphy 9 silkowitz 10 naeher 11 atkinson 12 s murphy 13 beall 14 gay 15 hogan"; clear all 15.
# #1-#15 = Claudia Dickey, Aubrey Kingsbury, Mandy McGlynn, Jane Campbell, Phallon Tullis-Joyce, Jordyn Bloomer,
# Angelina Anderson, Casey Murphy, Jordan Silkowitz, Alyssa Naeher, Katie Atkinson, Samantha Murphy,
# Hillary Beall, Adelaide Gay, Shelby Hogan. Adelaide Gay and Shelby Hogan (both in the 2025 Women Consider note)
# come in; Bella Bixby (was #12) and Cassie Miller (was #14) leave the list. All 15 cleared; 2025 Women Consider note removed.
_w2025 = ['Claudia Dickey', 'Aubrey Kingsbury', 'Mandy McGlynn', 'Jane Campbell', 'Phallon Tullis-Joyce',
          'Jordyn Bloomer', 'Angelina Anderson', 'Casey Murphy', 'Jordan Silkowitz', 'Alyssa Naeher',
          'Katie Atkinson', 'Samantha Murphy', 'Hillary Beall', 'Adelaide Gay', 'Shelby Hogan']
assert len(_w2025) == 15 and len(set(_w2025)) == 15
_w2025_prev = [n for n in _w2025 if n not in ('Adelaide Gay', 'Shelby Hogan')] + ['Bella Bixby', 'Cassie Miller']
assert 2025 in won_recent, sorted(won_recent)
assert sorted(s[2] for s in won_recent[2025]) == sorted(_w2025_prev), won_recent[2025]
won_recent[2025] = [(None, None, n) for n in _w2025]

# Billy (Dec 22, 2026): 2022 Men "1 turner 2 horvath 3 steffen 4 cohen 5 stuver 6 s johnson 7 frei 8 clark
# 9 slonina 10 willis 11 t miller 12 macmath 13 yarbrough 14 morton 15 s lewis", "clear the 15".
# #1-#15 = Matt Turner, Ethan Horvath, Zack Steffen, Josh Cohen, Brad Stuver, Sean Johnson, Stefan Frei,
# Steve Clark, Gabriel Slonina, Joe Willis, Tyler Miller, Zac MacMath, William Yarbrough, Kyle Morton,
# Sean Lewis. Gabriel Slonina, Joe Willis and William Yarbrough (all in the 2022 Men Consider note) come in;
# Stefan Cleveland (was #8), Bill Hamid (was #12) and Jimmy Maurer (was #13) leave the list.
# All 15 cleared; 2022 Men Consider note removed.
_m2022 = ['Matt Turner', 'Ethan Horvath', 'Zack Steffen', 'Josh Cohen', 'Brad Stuver', 'Sean Johnson',
          'Stefan Frei', 'Steve Clark', 'Gabriel Slonina', 'Joe Willis', 'Tyler Miller', 'Zac MacMath',
          'William Yarbrough', 'Kyle Morton', 'Sean Lewis']
assert len(_m2022) == 15 and len(set(_m2022)) == 15
_i2022 = [i for i, r in enumerate(men) if r['year'] == 2022]
assert _i2022 == list(range(_i2022[0], _i2022[-1] + 1)) and len(_i2022) == 15, _i2022
assert sorted(men[i]['name'] for i in _i2022) == sorted(
    [n for n in _m2022 if n not in ('Gabriel Slonina', 'Joe Willis', 'William Yarbrough')]
    + ['Stefan Cleveland', 'Bill Hamid', 'Jimmy Maurer']), [men[i] for i in _i2022]
by_year[2022] = [{'year': 2022, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2022)]
men[_i2022[0]:_i2022[-1] + 1] = by_year[2022]

# Billy (Dec 22, 2026): 1969 Men "clear all": 1. Gary DeLong 2. Sandy Feher 3. Victor Gerley 4. Orest Banach
# 5. Dave Jokerst 6. Mike Ivanow 7. Bruce Parkhill 8. Mario Jelencovich (from Consider) 9. Shep Messing
# 10. Bill Nuttall 11. Ron Mella 12. Cal Kern 13. Joe Baum 14. Mickey Cohen 15. Craig Hannas.
# Mario Jelencovich (in the 1969 Men Consider note) comes in; Bob Rigby (was #11) leaves the list.
# All 15 cleared; 1969 Men Consider note removed.
_m1969 = ['Gary DeLong', 'Sandy Feher', 'Victor Gerley', 'Orest Banach', 'Dave Jokerst', 'Mike Ivanow',
          'Bruce Parkhill', 'Mario Jelencovich', 'Shep Messing', 'Bill Nuttall', 'Ron Mella', 'Cal Kern',
          'Joe Baum', 'Mickey Cohen', 'Craig Hannas']
assert len(_m1969) == 15 and len(set(_m1969)) == 15
_i1969 = [i for i, r in enumerate(men) if r['year'] == 1969]
assert _i1969 == list(range(_i1969[0], _i1969[-1] + 1)) and len(_i1969) == 15, _i1969
assert sorted(men[i]['name'] for i in _i1969) == sorted(
    [n for n in _m1969 if n != 'Mario Jelencovich'] + ['Bob Rigby']), [men[i] for i in _i1969]
by_year[1969] = [{'year': 1969, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1969)]
men[_i1969[0]:_i1969[-1] + 1] = by_year[1969]

# Billy (Dec 22, 2026): 1984 Men top 15, "clear top 9": 1. Winston DuBose 2. Arnie Mausser 3. David Brcic
# 4. Paul Coffee 5. Alan Mayer 6. Victor Nogueira 7. Jamie Swanner 8. Lou Cioffi 9. Jim Gorsek
# 10. Dragan Radovich 11. Bob Rigby 12. P.J. Johns 13. Ed Gettemeier 14. Tim Harris 15. Jim May.
# Paul Coffee (in the 1984 Men Consider note) comes in; David Vanole (was #15) leaves the list.
# #1-#9 cleared; #10-#15 unchecked; 1984 Men Consider note -> Jeff Duback, Mark Dodd, David Vanole.
_m1984 = ['Winston DuBose', 'Arnie Mausser', 'David Brcic', 'Paul Coffee', 'Alan Mayer', 'Victor Nogueira',
          'Jamie Swanner', 'Lou Cioffi', 'Jim Gorsek', 'Dragan Radovich', 'Bob Rigby', 'P.J. Johns',
          'Ed Gettemeier', 'Tim Harris', 'Jim May']
assert len(_m1984) == 15 and len(set(_m1984)) == 15
_i1984 = [i for i, r in enumerate(men) if r['year'] == 1984]
assert _i1984 == list(range(_i1984[0], _i1984[-1] + 1)) and len(_i1984) == 15, _i1984
assert sorted(men[i]['name'] for i in _i1984) == sorted(
    [n for n in _m1984 if n != 'Paul Coffee'] + ['David Vanole']), [men[i] for i in _i1984]
by_year[1984] = [{'year': 1984, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1984)]
men[_i1984[0]:_i1984[-1] + 1] = by_year[1984]

# Billy (Dec 22, 2026): 1991 Men "1 meola 2 dodd 3 keller 4 friedel 5 broujos 6 duback 7 johnston 8 vanole
# 9 nogueira 10 swanner 11 gorsek 12 johns 13 simpson 14 pierce 15 sommer", "clear those 15".
# #1-#15 = Tony Meola, Mark Dodd, Kasey Keller, Brad Friedel, Nicky Broujos, Jeff Duback, Pat Johnston,
# David Vanole, Victor Nogueira, Jamie Swanner, Jim Gorsek, P.J. Johns, Mark Simpson, Tony Pierce,
# Juergen Sommer. David Vanole and Jim Gorsek (both in the 1991 Men Consider note) come in;
# Marcus Hahnemann (was #6) and Matthew Olson (was #14) leave the list. All 15 cleared; 1991 Men Consider note removed.
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_m1991 = ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Nicky Broujos', 'Jeff Duback',
          'Pat Johnston', 'David Vanole', 'Victor Nogueira', 'Jamie Swanner', 'Jim Gorsek', 'P.J. Johns',
          'Mark Simpson', 'Tony Pierce', 'Juergen Sommer']
assert len(_m1991) == 15 and len(set(_m1991)) == 15
_i1991 = [i for i, r in enumerate(men) if r['year'] == 1991]
assert _i1991 == list(range(_i1991[0], _i1991[-1] + 1)) and len(_i1991) == 15, _i1991
assert sorted(men[i]['name'] for i in _i1991) == sorted(
    [n for n in _m1991 if n not in ('David Vanole', 'Jim Gorsek')] + ['Marcus Hahnemann', 'Matthew Olson']), [men[i] for i in _i1991]
by_year[1991] = [{'year': 1991, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1991)]
men[_i1991[0]:_i1991[-1] + 1] = by_year[1991]

# Billy (Dec 22, 2026): 1991 Women "1 harvey 2 maslin 3 griffin 4 szpara 5 wyant 6 richter 7 taggart 8 webber
# 9 scurry 10 finger 11 walker 12 logan 13 fahey 14 mead 15 hansen", "clear those 15".
# #1-#15 = Mary Harvey, Kim Maslin, Amy Griffin, Janine Szpara, Kim Wyant, Karen Richter, Heather Taggart,
# Saskia Webber, Briana Scurry, Shelley Finger, Lori Walker, Wendy Logan, Erin Fahey, Jen Mead, Maja Hansen.
# Jen Mead (in the 1991 Women Consider note) comes in; Tracy Noonan (was #13) leaves the list.
# All 15 cleared; 1991 Women Consider note removed. Applied after every other 1991 women's step.
_w1991 = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Karen Richter',
          'Heather Taggart', 'Saskia Webber', 'Briana Scurry', 'Shelley Finger', 'Lori Walker', 'Wendy Logan',
          'Erin Fahey', 'Jen Mead', 'Maja Hansen']
assert len(_w1991) == 15 and len(set(_w1991)) == 15
assert 1991 in won_hist, sorted(won_hist)
assert sorted(won_hist[1991]) == sorted([n for n in _w1991 if n != 'Jen Mead'] + ['Tracy Noonan']), won_hist[1991]
won_hist[1991] = list(_w1991)

# Billy (Dec 22, 2026): 1990 Men "1 meola 2 keller 3 vanole 4 dodd 5 broujos 6 duback 7 white 8 johnston
# 9 nogueira 10 swanner 11 papaleo 12 johns 13 manning 14 arndt 15 radovich", "clear those 15".
# #1-#15 = Tony Meola, Kasey Keller, David Vanole, Mark Dodd, Nicky Broujos, Jeff Duback, Mark White,
# Pat Johnston, Victor Nogueira, Jamie Swanner, Joe Papaleo, P.J. Johns, Scott Manning, Charles Arndt,
# Dragan Radovich. Joe Papaleo, Scott Manning and Dragan Radovich (all in the 1990 Men Consider note) come in;
# Brad Friedel (was #4), Juergen Sommer (was #7) and Marcus Hahnemann (was #8) leave the list.
# All 15 cleared; 1990 Men Consider note removed.
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_m1990 = ['Tony Meola', 'Kasey Keller', 'David Vanole', 'Mark Dodd', 'Nicky Broujos', 'Jeff Duback',
          'Mark White', 'Pat Johnston', 'Victor Nogueira', 'Jamie Swanner', 'Joe Papaleo', 'P.J. Johns',
          'Scott Manning', 'Charles Arndt', 'Dragan Radovich']
assert len(_m1990) == 15 and len(set(_m1990)) == 15
_i1990 = [i for i, r in enumerate(men) if r['year'] == 1990]
assert _i1990 == list(range(_i1990[0], _i1990[-1] + 1)) and len(_i1990) == 15, _i1990
assert sorted(men[i]['name'] for i in _i1990) == sorted(
    [n for n in _m1990 if n not in ('Joe Papaleo', 'Scott Manning', 'Dragan Radovich')]
    + ['Brad Friedel', 'Juergen Sommer', 'Marcus Hahnemann']), [men[i] for i in _i1990]
by_year[1990] = [{'year': 1990, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1990)]
men[_i1990[0]:_i1990[-1] + 1] = by_year[1990]

# Billy (Dec 23, 2026, t108u): 2019 Women "1 naeher 2 kingsbury 3 harris 4 campbell 5 franch 6 barnhart
# 7 heaberlin 8 eckerstrom 9 kopmeyer 10 rowland 11 betos 12 L harris 13 e armstrong 14 dolan 15 dorsey",
# "clear those 15". #3 = Ashlyn Harris, #12 = Lindsey Harris.
# #1-#15 = Alyssa Naeher, Aubrey Kingsbury, Ashlyn Harris, Jane Campbell, Adrianna Franch, Nicole Barnhart,
# Bryane Heaberlin, Britt Eckerstrom, Haley Kopmeyer, Katelyn Rowland, Michelle Betos, Lindsey Harris,
# Emily Armstrong, Emily Dolan, Megan Dorsey. Katelyn Rowland and Emily Armstrong (both in the 2019 Women
# Consider note) come in; Audrey Baldwin (was #11) and Katie Fraine (was #15) leave the list.
# All 15 cleared; 2019 Women Consider note removed. Applied after every other 2019 women's step.
_w2019b = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch',
           'Nicole Barnhart', 'Bryane Heaberlin', 'Britt Eckerstrom', 'Haley Kopmeyer', 'Katelyn Rowland',
           'Michelle Betos', 'Lindsey Harris', 'Emily Armstrong', 'Emily Dolan', 'Megan Dorsey']
assert len(_w2019b) == 15 and len(set(_w2019b)) == 15
assert sorted(s_[2] for s_ in won_recent[2019]) == sorted(
    [n for n in _w2019b if n not in ('Katelyn Rowland', 'Emily Armstrong')] + ['Audrey Baldwin', 'Katie Fraine']), won_recent[2019]
won_recent[2019] = [(None, None, n) for n in _w2019b]

# Billy (Dec 23, 2026, t109u + t109s383): 1989 Women "1 maslin 2 maslin 3 griffin 4 szpara 5 wyant 6 gegg
# 7 starr 8 richter 9 johanson 10 taggart 11 carter 12 wickstrand 13 gambrell 14 rippe 15 tripaldi", then
# confirmed "1 Mary Harvey, 2 Kim Maslin"; "clear those 15".
# #1-#15 = Mary Harvey, Kim Maslin, Amy Griffin, Janine Szpara, Kim Wyant, Gretchen Zigante, Jen Starr,
# Karen Richter, Wendy Johanson, Heather Taggart, Kathy Carter, Barb Wickstrand, Melissa Gambrell,
# Andrea Rippe, Deb Tripaldi. Gretchen Zigante (#6) and Heather Taggart (#10), both in the 1989 Women Consider
# note, come in; Saskia Webber (was #6) and Jen Mead (was #11) leave the list.
# All 15 cleared; 1989 Women Consider note removed. Applied after every other 1989 women's step.
_w1989b = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Kim Wyant',
           'Gretchen Zigante', 'Jen Starr', 'Karen Richter', 'Wendy Johanson', 'Heather Taggart',
           'Kathy Carter', 'Barb Wickstrand', 'Melissa Gambrell', 'Andrea Rippe', 'Deb Tripaldi']
assert len(_w1989b) == 15 and len(set(_w1989b)) == 15
assert sorted(won_hist[1989]) == sorted(
    [n for n in _w1989b if n not in ('Gretchen Zigante', 'Heather Taggart')] + ['Saskia Webber', 'Jen Mead']), won_hist[1989]
won_hist[1989] = list(_w1989b)

# Billy (Dec 23, 2026, t110u): 2017 Women "1 naeher 2 harris 3 franch 4 kopmeyer 5 barnhart 6 betos
# 7 kingsbury 8 stout 9 cameron 10 haracic 11 gay 12 harris 13 fraine 14 ritichie", "clear the top 13.
# remove criscione and solo." #2 = Ashlyn Harris, #12 = Lindsey Harris, #14 = Rebecca Ritchie.
# #1-#15 = Alyssa Naeher, Ashlyn Harris, Adrianna Franch, Haley Kopmeyer, Nicole Barnhart, Michelle Betos,
# Aubrey Kingsbury, Libby Stout, Brittany Cameron, Didi Haracic, Adelaide Gay, Lindsey Harris, Katie Fraine,
# Rebecca Ritchie, Audrey Baldwin. Arianna Criscione (was #12) and Hope Solo (was #14) are removed.
# Lindsey Harris (#12) comes in from the 2017 Women Consider note. No other existing top-15 keeper was left,
# so #15 = Audrey Baldwin, the highest-ranked American in the 2017 women monthly rankings not already listed
# (annual #16, weighted avg 16.467 over 12 months).
# #1-#13 cleared; #14 Rebecca Ritchie and #15 Audrey Baldwin left unchecked. 2017 Women Consider note replaced
# with Billy's list (Lindsey Harris dropped because she is now #12). Applied after every other 2017 women's step.
_w2017b = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Nicole Barnhart',
           'Michelle Betos', 'Aubrey Kingsbury', 'Libby Stout', 'Brittany Cameron', 'Didi Haracic',
           'Adelaide Gay', 'Lindsey Harris', 'Katie Fraine', 'Rebecca Ritchie', 'Audrey Baldwin']
assert len(_w2017b) == 15 and len(set(_w2017b)) == 15
assert sorted(s_[2] for s_ in won_recent[2017]) == sorted(
    [n for n in _w2017b if n not in ('Lindsey Harris', 'Audrey Baldwin')] + ['Arianna Criscione', 'Hope Solo']), won_recent[2017]
won_recent[2017] = [(None, None, n) for n in _w2017b]

# Billy (Dec 23, 2026, t114u): 1999 Women "1 scurry 2 webber 3 noonan 4 mullinix 5 mead 6 fahey
# 7 pagliarulo 8 finger 9 moore 10 oleksiuk 11 beene 12 branam 13 luckenbill 14 greathouse 15 solo",
# "clear top 13". #8 = Shelley Finger, #9 = Melissa Moore, #10 = Emily Oleksiuk.
# #1-#15 = Briana Scurry, Saskia Webber, Tracy Noonan, Siri Mullinix, Jen Mead, Erin Fahey, Jaime Pagliarulo,
# Shelley Finger, Melissa Moore, Emily Oleksiuk, LaKeysia Beene, Jenni Branam, Kristin Luckenbill,
# Dawn Greathouse, Hope Solo. Emily Oleksiuk, Jenni Branam and Dawn Greathouse (1999 Women Consider note)
# come in; Janine Szpara (was #11), Rebecca Hornbacher (was #12) and Danielle Dion (was #14) leave the list.
# #1-#13 cleared; #14 Dawn Greathouse and #15 Hope Solo left unchecked. 1999 Women Consider note reduced to
# Emily Shaw. Applied after every other 1999 women's step.
_w1999b = ['Briana Scurry', 'Saskia Webber', 'Tracy Noonan', 'Siri Mullinix', 'Jen Mead',
           'Erin Fahey', 'Jaime Pagliarulo', 'Shelley Finger', 'Melissa Moore', 'Emily Oleksiuk',
           'LaKeysia Beene', 'Jenni Branam', 'Kristin Luckenbill', 'Dawn Greathouse', 'Hope Solo']
assert len(_w1999b) == 15 and len(set(_w1999b)) == 15
if 1999 in won_recent:
    assert sorted(s_[2] for s_ in won_recent[1999]) == sorted(
        [n for n in _w1999b if n not in ('Emily Oleksiuk', 'Jenni Branam', 'Dawn Greathouse')]
        + ['Janine Szpara', 'Rebecca Hornbacher', 'Danielle Dion']), won_recent[1999]
    won_recent[1999] = [(None, None, n) for n in _w1999b]
else:
    assert sorted(won_hist[1999]) == sorted(
        [n for n in _w1999b if n not in ('Emily Oleksiuk', 'Jenni Branam', 'Dawn Greathouse')]
        + ['Janine Szpara', 'Rebecca Hornbacher', 'Danielle Dion']), won_hist[1999]
    won_hist[1999] = list(_w1999b)

# Billy (Dec 23, 2026, t118u/t119u): 1999 Women "keep top 10 as is / 11 pells 12 oleksiuk ...", then confirmed
# "10 Laurie Pells, 11 Oleksiuk, 12 Beene, 13 Branam, 14 Luckenbill, 15 Dawn Greathouse", "clear all of 1999".
# #1-#15 = Briana Scurry, Saskia Webber, Tracy Noonan, Siri Mullinix, Jen Mead, Erin Fahey, Jaime Pagliarulo,
# Shelley Finger, Melissa Moore, Laurie Pells, Emily Oleksiuk, LaKeysia Beene, Jenni Branam, Kristin Luckenbill,
# Dawn Greathouse. Laurie Pells (#10) comes in; Hope Solo (was #15) leaves the list.
# All 15 cleared; 1999 Women Consider note (Emily Shaw) removed. Applied after every other 1999 women's step.
_w1999c = ['Briana Scurry', 'Saskia Webber', 'Tracy Noonan', 'Siri Mullinix', 'Jen Mead',
           'Erin Fahey', 'Jaime Pagliarulo', 'Shelley Finger', 'Melissa Moore', 'Laurie Pells',
           'Emily Oleksiuk', 'LaKeysia Beene', 'Jenni Branam', 'Kristin Luckenbill', 'Dawn Greathouse']
assert len(_w1999c) == 15 and len(set(_w1999c)) == 15
if 1999 in won_recent:
    assert sorted(s_[2] for s_ in won_recent[1999]) == sorted(
        [n for n in _w1999c if n != 'Laurie Pells'] + ['Hope Solo']), won_recent[1999]
    won_recent[1999] = [(None, None, n) for n in _w1999c]
else:
    assert sorted(won_hist[1999]) == sorted(
        [n for n in _w1999c if n != 'Laurie Pells'] + ['Hope Solo']), won_hist[1999]
    won_hist[1999] = list(_w1999c)

# Billy (Dec 23, 2026, t116u): 2016 Men "1 guzan 2 howard 3 robles 4 rimando 5 frei 6 yarbrough 7 bingham
# 8 s johnson 9 melia 10 willis 11 maurer 12 s clark 13 hamid 14 seitz 15 rowe", "clear those 15".
# #1-#15 = Brad Guzan, Tim Howard, Luis Robles, Nick Rimando, Stefan Frei, William Yarbrough, David Bingham,
# Sean Johnson, Tim Melia, Joe Willis, Jimmy Maurer, Steve Clark, Bill Hamid, Chris Seitz, Brian Rowe.
# Sean Johnson (#8) and Chris Seitz (#14), both in the 2016 Men Consider note, come in; Alex Horwath (was #13)
# and Evan Bush (was #14) leave the list.
# All 15 cleared; 2016 Men Consider note removed.
# Placed after every other men's step.
_m2016b = ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Nick Rimando', 'Stefan Frei', 'William Yarbrough',
           'David Bingham', 'Sean Johnson', 'Tim Melia', 'Joe Willis', 'Jimmy Maurer', 'Steve Clark',
           'Bill Hamid', 'Chris Seitz', 'Brian Rowe']
assert len(_m2016b) == 15 and len(set(_m2016b)) == 15
_i2016 = [i for i, r in enumerate(men) if r['year'] == 2016]
assert _i2016 == list(range(_i2016[0], _i2016[-1] + 1)) and len(_i2016) == 15, _i2016
assert sorted(men[i]['name'] for i in _i2016) == sorted(
    [n for n in _m2016b if n not in ('Sean Johnson', 'Chris Seitz')]
    + ['Alex Horwath', 'Evan Bush']), [men[i] for i in _i2016]
by_year[2016] = [{'year': 2016, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2016b)]
men[_i2016[0]:_i2016[-1] + 1] = by_year[2016]

# Billy (Dec 23, 2026, t117u): 2024 Women "1 kingsbury 2 campbell 3 murphy 4 tullis-joyce 5 mcglynn 6 naeher
# 7 atkinson 8 rowland 9 murphy 10 miller 11 hogan 12 silkowitz 13 tompkins 14 mackiewicz 15 beall",
# "clear those 15". #3 = Casey Murphy, #9 = Samantha Murphy.
# #1-#15 = Aubrey Kingsbury, Jane Campbell, Casey Murphy, Phallon Tullis-Joyce, Mandy McGlynn, Alyssa Naeher,
# Katie Atkinson, Katelyn Rowland, Samantha Murphy, Cassie Miller, Shelby Hogan, Jordan Silkowitz,
# Jalen Tompkins, Halle Mackiewicz, Hillary Beall. Jordan Silkowitz (#12), Jalen Tompkins (#13) and
# Halle Mackiewicz (#14), all in the 2024 Women Consider note, come in; Jordyn Bloomer (was #11),
# Katelin Talbert (was #13) and Carly Nelson (was #15) leave the list.
# All 15 cleared; 2024 Women Consider note removed. Applied after every other 2024 women's step.
_w2024b = ['Aubrey Kingsbury', 'Jane Campbell', 'Casey Murphy', 'Phallon Tullis-Joyce', 'Mandy McGlynn',
           'Alyssa Naeher', 'Katie Atkinson', 'Katelyn Rowland', 'Samantha Murphy', 'Cassie Miller',
           'Shelby Hogan', 'Jordan Silkowitz', 'Jalen Tompkins', 'Halle Mackiewicz', 'Hillary Beall']
assert len(_w2024b) == 15 and len(set(_w2024b)) == 15
assert 2024 in won_recent, sorted(won_recent)
assert sorted(s_[2] for s_ in won_recent[2024]) == sorted(
    [n for n in _w2024b if n not in ('Jordan Silkowitz', 'Jalen Tompkins', 'Halle Mackiewicz')]
    + ['Jordyn Bloomer', 'Katelin Talbert', 'Carly Nelson']), won_recent[2024]
won_recent[2024] = [(None, None, n) for n in _w2024b]

# Billy (Dec 23, 2026, t120u-t122u): 2005 Women "keep top 9 / 10 henderson 11 burke 12 cori alexander 13 tyler
# griffin 14 ali mims 15 joanna haig", then confirmed Cori Alexander moves down to #12 and, finally, "drop winget to
# after burke and move the names up. add ashley gunter to the 15 slot", "clear those 15".
# #1-#15 = Hope Solo, Briana Scurry, Nicole Barnhart, Kristin Luckenbill, Jenni Branam, Kati Jo Spisak,
# Jillian Loyden, Valerie Henderson, Meghann Burke, Aly Winget, Cori Alexander, Tyler Griffin, Ali Mims,
# Joanna Haig, Ashley Gunter. Valerie Henderson (2005 Women Consider note), Tyler Griffin, Ali Mims, Joanna Haig
# and Ashley Gunter come in; Ashlyn Harris (was #11), Allison Whitworth (was #12), Alyssa Naeher (was #13),
# Robyn Jones (was #14) and Anna Rodenbough (was #15) leave the list.
# All 15 cleared; 2005 Women Consider note (Brittany Cameron, Valerie Henderson) removed.
# Applied after every other 2005 women's step.
_w2005b = ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam',
           'Kati Jo Spisak', 'Jillian Loyden', 'Valerie Henderson', 'Meghann Burke', 'Aly Winget',
           'Cori Alexander', 'Tyler Griffin', 'Ali Mims', 'Joanna Haig', 'Ashley Gunter']
assert len(_w2005b) == 15 and len(set(_w2005b)) == 15
assert 2005 in won_hist, sorted(won_hist)
assert sorted(won_hist[2005]) == sorted(
    [n for n in _w2005b if n not in ('Valerie Henderson', 'Tyler Griffin', 'Ali Mims', 'Joanna Haig', 'Ashley Gunter')]
    + ['Ashlyn Harris', 'Allison Whitworth', 'Alyssa Naeher', 'Robyn Jones', 'Anna Rodenbough']), won_hist[2005]
won_hist[2005] = list(_w2005b)

# Billy (Dec 23, 2026, t123u): 2014 Men "1 howard 2 guzan 3 friedel 4 rimando 5 clark 6 yarbrough 7 robles
# 8 s johnson 9 shuttleworth 10 kennedy 11 busch 12 bendik 13 perkins 14 hall 15 seitz", "clear those 15".
# #1-#15 = Tim Howard, Brad Guzan, Brad Friedel, Nick Rimando, Steve Clark, William Yarbrough, Luis Robles,
# Sean Johnson, Bobby Shuttleworth, Dan Kennedy, Jon Busch, Joe Bendik, Troy Perkins, Tally Hall, Chris Seitz.
# Sean Johnson (#8), Bobby Shuttleworth (#9) and Tally Hall (#14), all in the 2014 Men Consider note, come in;
# Brian Rowe (was #13), Clint Irwin (was #14) and Andy Gruenebaum (was #15) leave the list.
# All 15 cleared; 2014 Men Consider note removed.
# Placed after every other men's step.
_m2014b = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Steve Clark', 'William Yarbrough',
           'Luis Robles', 'Sean Johnson', 'Bobby Shuttleworth', 'Dan Kennedy', 'Jon Busch', 'Joe Bendik',
           'Troy Perkins', 'Tally Hall', 'Chris Seitz']
assert len(_m2014b) == 15 and len(set(_m2014b)) == 15
_i2014 = [i for i, r in enumerate(men) if r['year'] == 2014]
assert _i2014 == list(range(_i2014[0], _i2014[-1] + 1)) and len(_i2014) == 15, _i2014
assert sorted(men[i]['name'] for i in _i2014) == sorted(
    [n for n in _m2014b if n not in ('Sean Johnson', 'Bobby Shuttleworth', 'Tally Hall')]
    + ['Brian Rowe', 'Clint Irwin', 'Andy Gruenebaum']), [men[i] for i in _i2014]
by_year[2014] = [{'year': 2014, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2014b)]
men[_i2014[0]:_i2014[-1] + 1] = by_year[2014]

# Billy (Dec 23, 2026, t131u): 2019 Men "15 - quentin westberg", "Clear 2019 for the men."
# #1-#14 unchanged; #15 = Quentin Westberg (2019 Men Consider note), replacing Patrick McLain (was #15).
# All 15 cleared; 2019 Men Consider note removed.
# Placed after every other men's step.
_m2019b = ['Zack Steffen', 'Brad Guzan', 'Tim Melia', 'Ethan Horvath', 'Stefan Frei', 'Tyler Miller',
           'Bill Hamid', 'Jeff Attinella', 'Luis Robles', 'Jimmy Maurer', 'Steve Clark', 'Sean Johnson',
           'David Bingham', 'Tim Howard', 'Quentin Westberg']
assert len(_m2019b) == 15 and len(set(_m2019b)) == 15
_i2019 = [i for i, r in enumerate(men) if r['year'] == 2019]
assert _i2019 == list(range(_i2019[0], _i2019[-1] + 1)) and len(_i2019) == 15, _i2019
assert sorted(men[i]['name'] for i in _i2019) == sorted(
    [n for n in _m2019b if n != 'Quentin Westberg'] + ['Patrick McLain']), [men[i] for i in _i2019]
by_year[2019] = [{'year': 2019, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2019b)]
men[_i2019[0]:_i2019[-1] + 1] = by_year[2019]

# Billy (Dec 23, 2026, t127u): 2023 Women keep top 6, "7 abby smith 8 atkinson 9 franch
# 10 c miller 11 mcglynn 12 boyd 13 betos 14 rowland 15 topkins", "clear those 15".
# #1-#15 = Bella Bixby, Aubrey Kingsbury, Alyssa Naeher, Jane Campbell, Casey Murphy, Phallon Tullis-Joyce,
# Abby Smith, Katie Atkinson, Adrianna Franch, Cassie Miller, Mandy McGlynn, Emily Boyd, Michelle Betos,
# Katelyn Rowland, Jalen Tompkins. Abby Smith (#7) and Jalen Tompkins (#15), both in the 2023 Women Consider
# note, come in; Lainey Burdett (was #14) and Samantha Murphy (was #15) leave the list.
# All 15 cleared; 2023 Women Consider note removed. Applied after every other 2023 women's step.
_w2023b = ['Bella Bixby', 'Aubrey Kingsbury', 'Alyssa Naeher', 'Jane Campbell', 'Casey Murphy',
           'Phallon Tullis-Joyce', 'Abby Smith', 'Katie Atkinson', 'Adrianna Franch', 'Cassie Miller',
           'Mandy McGlynn', 'Emily Boyd', 'Michelle Betos', 'Katelyn Rowland', 'Jalen Tompkins']
assert len(_w2023b) == 15 and len(set(_w2023b)) == 15
assert 2023 in won_recent, sorted(won_recent)
assert sorted(s_[2] for s_ in won_recent[2023]) == sorted(
    [n for n in _w2023b if n not in ('Abby Smith', 'Jalen Tompkins')]
    + ['Lainey Burdett', 'Samantha Murphy']), won_recent[2023]
won_recent[2023] = [(None, None, n) for n in _w2023b]

# Billy (Dec 23, 2026, t130u): 2019 Women "9 boyd 10 kopmeyer 11 rowland 12 betos 13 l harris 14 wys
# 15 seabert", "clear those 15". #13 = Lindsey Harris.
# #1-#15 = Alyssa Naeher, Aubrey Kingsbury, Ashlyn Harris, Jane Campbell, Adrianna Franch, Nicole Barnhart,
# Bryane Heaberlin, Britt Eckerstrom, Emily Boyd, Haley Kopmeyer, Katelyn Rowland, Michelle Betos,
# Lindsey Harris, Kelsey Wys, Hannah Seabert. Emily Boyd (#9), Kelsey Wys (#14) and Hannah Seabert (#15),
# all in the 2019 Women Consider note, come in; Emily Armstrong (was #13), Emily Dolan (was #14) and
# Megan Dorsey (was #15) leave the list.
# All 15 cleared; 2019 Women Consider note removed. Applied after every other 2019 women's step.
_w2019c = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch',
           'Nicole Barnhart', 'Bryane Heaberlin', 'Britt Eckerstrom', 'Emily Boyd', 'Haley Kopmeyer',
           'Katelyn Rowland', 'Michelle Betos', 'Lindsey Harris', 'Kelsey Wys', 'Hannah Seabert']
assert len(_w2019c) == 15 and len(set(_w2019c)) == 15
assert 2019 in won_recent, sorted(won_recent)
assert sorted(s_[2] for s_ in won_recent[2019]) == sorted(
    [n for n in _w2019c if n not in ('Emily Boyd', 'Kelsey Wys', 'Hannah Seabert')]
    + ['Emily Armstrong', 'Emily Dolan', 'Megan Dorsey']), won_recent[2019]
won_recent[2019] = [(None, None, n) for n in _w2019c]

# Billy (Dec 23, 2026): 2003 Women top 15, all 15 cleared.
# #1-#15 = Briana Scurry, Siri Mullinix, LaKeysia Beene, Kristin Luckenbill, Jenni Branam,
# Jaime Pagliarulo, Melissa Moore, Hope Solo, Tracy Noonan, Melanie Wilson, Nicole Barnhart,
# Meghann Burke, Maite Zabala, Ruth Montgomery, Aly Winget. Jaime Pagliarulo, Melissa Moore,
# Tracy Noonan and Melanie Wilson, all in the 2003 Women Consider note, come in; Ashlyn Harris
# (was #11), Jillian Loyden (was #12), Kati Jo Spisak (was #13) and Cori Alexander (was #15)
# leave the list.
# All 15 cleared; 2003 Women Consider note removed. Applied after every other 2003 women's step.
_w2003b = ['Briana Scurry', 'Siri Mullinix', 'LaKeysia Beene', 'Kristin Luckenbill', 'Jenni Branam',
           'Jaime Pagliarulo', 'Melissa Moore', 'Hope Solo', 'Tracy Noonan', 'Melanie Wilson',
           'Nicole Barnhart', 'Meghann Burke', 'Maite Zabala', 'Ruth Montgomery', 'Aly Winget']
assert len(_w2003b) == 15 and len(set(_w2003b)) == 15
assert 2003 in won_hist, sorted(won_hist)
assert sorted(won_hist[2003]) == sorted(
    [n for n in _w2003b if n not in ('Jaime Pagliarulo', 'Melissa Moore', 'Tracy Noonan', 'Melanie Wilson')]
    + ['Ashlyn Harris', 'Jillian Loyden', 'Kati Jo Spisak', 'Cori Alexander']), won_hist[2003]
won_hist[2003] = list(_w2003b)

# Billy (Dec 23, 2026, t135u): 2021 Women "8 miller 9 a harris 10 mcglynn 11 rowland 12 smith
# 13 marckese 14 barnhart 15 l harris", "clear those 15". #9 = Ashlyn Harris, #15 = Lindsey Harris.
# #1-#15 = Aubrey Kingsbury, Bella Bixby, Alyssa Naeher, Jane Campbell, Michelle Betos, Adrianna Franch,
# Casey Murphy, Cassie Miller, Ashlyn Harris, Mandy McGlynn, Katelyn Rowland, Abby Smith, Kaylan Marckese,
# Nicole Barnhart, Lindsey Harris. Ashlyn Harris, Kaylan Marckese and Nicole Barnhart, all in the 2021 Women
# Consider note, come in; Katie Fraine (was #9), Bryane Heaberlin (was #10) and Audrey Baldwin (was #15)
# leave the list.
# All 15 cleared; 2021 Women Consider note removed. Applied after every other 2021 women's step.
_w2021b = ['Aubrey Kingsbury', 'Bella Bixby', 'Alyssa Naeher', 'Jane Campbell', 'Michelle Betos',
           'Adrianna Franch', 'Casey Murphy', 'Cassie Miller', 'Ashlyn Harris', 'Mandy McGlynn',
           'Katelyn Rowland', 'Abby Smith', 'Kaylan Marckese', 'Nicole Barnhart', 'Lindsey Harris']
assert len(_w2021b) == 15 and len(set(_w2021b)) == 15
assert 2021 in won_recent, sorted(won_recent)
assert sorted(s_[2] for s_ in won_recent[2021]) == sorted(
    [n for n in _w2021b if n not in ('Ashlyn Harris', 'Kaylan Marckese', 'Nicole Barnhart')]
    + ['Katie Fraine', 'Bryane Heaberlin', 'Audrey Baldwin']), won_recent[2021]
won_recent[2021] = [(None, None, n) for n in _w2021b]

# Billy (Dec 23, 2026, t136u): 2013 Women "9 fraine 10 maron 11 r jones 12 lipsher 13 dalton
# 14 stout 15 c jones", "clear those 15". #11 = Robyn Jones, #15 = Chantel Jones.
# #1-#15 = Hope Solo, Nicole Barnhart, Jillian Loyden, Ashlyn Harris, Adrianna Franch, Brittany Cameron,
# Alyssa Naeher, Michelle Betos, Katie Fraine, Brett Maron, Robyn Jones, Allison Lipsher, Michele Dalton,
# Libby Stout, Chantel Jones. Brett Maron (#10) and Michele Dalton (#13), both in the 2013 Women Consider
# note, come in; Haley Kopmeyer (was #14) and Aubrey Kingsbury (was #15) leave the list.
# All 15 cleared; 2013 Women Consider note removed. Applied after every other 2013 women's step.
_w2013b = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Ashlyn Harris', 'Adrianna Franch',
           'Brittany Cameron', 'Alyssa Naeher', 'Michelle Betos', 'Katie Fraine', 'Brett Maron',
           'Robyn Jones', 'Allison Lipsher', 'Michele Dalton', 'Libby Stout', 'Chantel Jones']
assert len(_w2013b) == 15 and len(set(_w2013b)) == 15
assert 2013 in won_hist, sorted(won_hist)
assert sorted(won_hist[2013]) == sorted(
    [n for n in _w2013b if n not in ('Brett Maron', 'Michele Dalton')]
    + ['Haley Kopmeyer', 'Aubrey Kingsbury']), won_hist[2013]
won_hist[2013] = list(_w2013b)


# Billy (Dec 23, 2026): 2013 Men full 1-15, "clear those 15".
# #1-#15 = Tim Howard, Brad Guzan, Brad Friedel, Nick Rimando, Steve Clark, Luis Robles, Dan Kennedy,
# Tally Hall, Troy Perkins, Jon Busch, Joe Bendik, Bobby Shuttleworth, Zac MacMath, Sean Johnson, Bill Hamid.
# Luis Robles (#6), Tally Hall (#8), Bobby Shuttleworth (#12), Zac MacMath (#13), Sean Johnson (#14) and
# Bill Hamid (#15), all in the 2013 Men Consider note, come in; Andy Gruenebaum (was #7), Matt Pickens (was #9),
# Clint Irwin (was #11), Matt Reis (was #12), Chris Seitz (was #14) and Brian Rowe (was #15) leave the list.
# All 15 cleared; 2013 Men Consider note removed.
# Placed after every other men's step.
_m2013b = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Steve Clark', 'Luis Robles',
           'Dan Kennedy', 'Tally Hall', 'Troy Perkins', 'Jon Busch', 'Joe Bendik', 'Bobby Shuttleworth',
           'Zac MacMath', 'Sean Johnson', 'Bill Hamid']
assert len(_m2013b) == 15 and len(set(_m2013b)) == 15
_i2013 = [i for i, r in enumerate(men) if r['year'] == 2013]
assert _i2013 == list(range(_i2013[0], _i2013[-1] + 1)) and len(_i2013) == 15, _i2013
assert sorted(men[i]['name'] for i in _i2013) == sorted(
    [n for n in _m2013b if n not in ('Luis Robles', 'Tally Hall', 'Bobby Shuttleworth', 'Zac MacMath',
                                    'Sean Johnson', 'Bill Hamid')]
    + ['Andy Gruenebaum', 'Matt Pickens', 'Clint Irwin', 'Matt Reis', 'Chris Seitz', 'Brian Rowe']), [men[i] for i in _i2013]
by_year[2013] = [{'year': 2013, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2013b)]
men[_i2013[0]:_i2013[-1] + 1] = by_year[2013]

# Billy (Dec 23, 2026, t140u): 2006 Men "10 hartman 11 thornton 12 meola 13 garlick 14 wells
# 15 conway", "clear those 15".
# #1-#15 = Tim Howard, Brad Friedel, Kasey Keller, Marcus Hahnemann, Brad Guzan, Troy Perkins, Matt Reis,
# Joe Cannon, Matt Pickens, Kevin Hartman, Zach Thornton, Tony Meola, Scott Garlick, Zach Wells, Jon Conway.
# Zach Thornton (#11), Scott Garlick (#13), Zach Wells (#14) and Jon Conway (#15), all in the 2006 Men
# Consider note, come in; Nick Rimando (was #12), Jon Busch (was #13), Andy Gruenebaum (was #14) and
# Dan Kennedy (was #15) leave the list.
# All 15 cleared; 2006 Men Consider note removed.
# Placed after every other men's step.
_m2006b = ['Tim Howard', 'Brad Friedel', 'Kasey Keller', 'Marcus Hahnemann', 'Brad Guzan', 'Troy Perkins',
           'Matt Reis', 'Joe Cannon', 'Matt Pickens', 'Kevin Hartman', 'Zach Thornton', 'Tony Meola',
           'Scott Garlick', 'Zach Wells', 'Jon Conway']
assert len(_m2006b) == 15 and len(set(_m2006b)) == 15
_i2006 = [i for i, r in enumerate(men) if r['year'] == 2006]
assert _i2006 == list(range(_i2006[0], _i2006[-1] + 1)) and len(_i2006) == 15, _i2006
assert sorted(men[i]['name'] for i in _i2006) == sorted(
    [n for n in _m2006b if n not in ('Zach Thornton', 'Scott Garlick', 'Zach Wells', 'Jon Conway')]
    + ['Nick Rimando', 'Jon Busch', 'Andy Gruenebaum', 'Dan Kennedy']), [men[i] for i in _i2006]
by_year[2006] = [{'year': 2006, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2006b)]
men[_i2006[0]:_i2006[-1] + 1] = by_year[2006]

# Billy (Dec 23, 2026, t145u): 2020 Women "9 a smith 10 rowland 11 boyd 12 mcglynn 13 fraine
# 14 harris 15 gay", "clear those 15". #9 = Abby Smith, #14 = Lindsey Harris.
# #1-#15 = Aubrey Kingsbury, Alyssa Naeher, Ashlyn Harris, Jane Campbell, Adrianna Franch, Britt Eckerstrom,
# Michelle Betos, Bryane Heaberlin, Abby Smith, Katelyn Rowland, Emily Boyd, Mandy McGlynn, Katie Fraine,
# Lindsey Harris, Adelaide Gay. Abby Smith, Emily Boyd, Mandy McGlynn and Adelaide Gay, all in the 2020 Women
# Consider note, come in; Audrey Baldwin (was #11), Emily Armstrong (was #13), Megan Dorsey (was #14) and
# Jennifer Pelley (was #15) leave the list.
# All 15 cleared; 2020 Women Consider note removed. Applied after every other 2020 women's step.
_w2020b = ['Aubrey Kingsbury', 'Alyssa Naeher', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch',
           'Britt Eckerstrom', 'Michelle Betos', 'Bryane Heaberlin', 'Abby Smith', 'Katelyn Rowland',
           'Emily Boyd', 'Mandy McGlynn', 'Katie Fraine', 'Lindsey Harris', 'Adelaide Gay']
assert len(_w2020b) == 15 and len(set(_w2020b)) == 15
assert 2020 in won_recent, sorted(won_recent)
assert sorted(s_[2] for s_ in won_recent[2020]) == sorted(
    [n for n in _w2020b if n not in ('Abby Smith', 'Emily Boyd', 'Mandy McGlynn', 'Adelaide Gay')]
    + ['Audrey Baldwin', 'Emily Armstrong', 'Megan Dorsey', 'Jennifer Pelley']), won_recent[2020]
won_recent[2020] = [(None, None, n) for n in _w2020b]

# Billy (Dec 23, 2026, t146u): 2005 Men "10 thornton 11 guzan 12 wells 13 walker 14 busch
# 15 pickens", "clear those 15".
# #1-#15 = Kasey Keller, Brad Friedel, Tim Howard, Marcus Hahnemann, Kevin Hartman, Matt Reis, Tony Meola,
# Joe Cannon, Nick Rimando, Zach Thornton, Brad Guzan, Zach Wells, Jonny Walker, Jon Busch, Matt Pickens.
# Zach Wells (#12) and Jonny Walker (#13), both in the 2005 Men Consider note, come in; Andy Gruenebaum
# (was #14) and Troy Perkins (was #15) leave the list.
# All 15 cleared; 2005 Men Consider note removed.
# Placed after every other men's step.
_m2005b = ['Kasey Keller', 'Brad Friedel', 'Tim Howard', 'Marcus Hahnemann', 'Kevin Hartman', 'Matt Reis',
           'Tony Meola', 'Joe Cannon', 'Nick Rimando', 'Zach Thornton', 'Brad Guzan', 'Zach Wells',
           'Jonny Walker', 'Jon Busch', 'Matt Pickens']
assert len(_m2005b) == 15 and len(set(_m2005b)) == 15
_i2005 = [i for i, r in enumerate(men) if r['year'] == 2005]
assert _i2005 == list(range(_i2005[0], _i2005[-1] + 1)) and len(_i2005) == 15, _i2005
assert sorted(men[i]['name'] for i in _i2005) == sorted(
    [n for n in _m2005b if n not in ('Zach Wells', 'Jonny Walker')]
    + ['Andy Gruenebaum', 'Troy Perkins']), [men[i] for i in _i2005]
by_year[2005] = [{'year': 2005, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2005b)]
men[_i2005[0]:_i2005[-1] + 1] = by_year[2005]

# Billy (Dec 23, 2026, t147u): 1996 Women "5 szpara 6 mead 7 finger 8 wyant 9 fahey 10 grissinger
# 11 mullinix 12 pagliarulo 13 hornbacher 14 moore 15 beene", "clear top 12".
# #1-#15 = Briana Scurry, Mary Harvey, Tracy Noonan, Saskia Webber, Janine Szpara, Jen Mead, Shelley Finger,
# Kim Wyant, Erin Fahey, Jen Grissinger, Siri Mullinix, Jaime Pagliarulo, Rebecca Hornbacher, Melissa Moore,
# LaKeysia Beene. Siri Mullinix moves from #15 to #11; LaKeysia Beene (1996 Women Consider note) comes in at #15;
# Karen Richter (was #8) leaves the list.
# #1-#12 cleared; #13 Rebecca Hornbacher, #14 Melissa Moore and #15 LaKeysia Beene left unchecked.
# 1996 Women Consider note reduced to Jennifer Renola. Applied after every other 1996 women's step.
_w1996b = ['Briana Scurry', 'Mary Harvey', 'Tracy Noonan', 'Saskia Webber', 'Janine Szpara',
           'Jen Mead', 'Shelley Finger', 'Kim Wyant', 'Erin Fahey', 'Jen Grissinger',
           'Siri Mullinix', 'Jaime Pagliarulo', 'Rebecca Hornbacher', 'Melissa Moore', 'LaKeysia Beene']
assert len(_w1996b) == 15 and len(set(_w1996b)) == 15
assert 1996 in won_hist, sorted(won_hist)
assert sorted(won_hist[1996]) == sorted(
    [n for n in _w1996b if n != 'LaKeysia Beene'] + ['Karen Richter']), won_hist[1996]
won_hist[1996] = list(_w1996b)

# Billy (Dec 23, 2026, t148u): 2020 Men "11 melia 12 maurer 13 willis 14 yarbrough
# 15 robles", "clear those 15".
# #1-#15 = Matt Turner, Zack Steffen, Ethan Horvath, Steve Clark, Josh Cohen, Tyler Miller, Brad Guzan,
# Sean Johnson, Bill Hamid, Stefan Frei, Tim Melia, Jimmy Maurer, Joe Willis, William Yarbrough, Luis Robles.
# Jimmy Maurer (#12), Joe Willis (#13), William Yarbrough (#14) and Luis Robles (#15), all in the 2020 Men
# Consider note, come in; David Bingham (was #12), Sean Lewis (was #13), Jeff Attinella (was #14) and
# Quentin Westberg (was #15) leave the list.
# All 15 cleared; 2020 Men Consider note removed.
# Placed after every other men's step.
_m2020b = ['Matt Turner', 'Zack Steffen', 'Ethan Horvath', 'Steve Clark', 'Josh Cohen', 'Tyler Miller',
           'Brad Guzan', 'Sean Johnson', 'Bill Hamid', 'Stefan Frei', 'Tim Melia', 'Jimmy Maurer',
           'Joe Willis', 'William Yarbrough', 'Luis Robles']
assert len(_m2020b) == 15 and len(set(_m2020b)) == 15
_i2020 = [i for i, r in enumerate(men) if r['year'] == 2020]
assert _i2020 == list(range(_i2020[0], _i2020[-1] + 1)) and len(_i2020) == 15, _i2020
assert sorted(men[i]['name'] for i in _i2020) == sorted(
    [n for n in _m2020b if n not in ('Jimmy Maurer', 'Joe Willis', 'William Yarbrough', 'Luis Robles')]
    + ['David Bingham', 'Sean Lewis', 'Jeff Attinella', 'Quentin Westberg']), [men[i] for i in _i2020]
by_year[2020] = [{'year': 2020, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2020b)]
men[_i2020[0]:_i2020[-1] + 1] = by_year[2020]

# 1973 Men: final top 15 confirmed by Billy (Dec 23, 2026), "clear those 15".
# #1-#15 = Bob Rigby, Mike Winter, Mike Ivanow, Norm Wingert, Shep Messing, Gary Allison, Dave Jokerst,
# Mickey Cohen, Bill Nuttall, Alan Mayer, Bruce Arena, Chuck Zorumski, Frank Tusinski, Jim May, Gene DuChateau.
# Gary Allison (#6), Frank Tusinski (#13) and Gene DuChateau (#15), all in the 1973 Men Consider note, come in;
# Arnie Mausser (was #12), Bill Mishalow (was #13) and Bob Stetler (was #14) leave the list.
# All 15 cleared; 1973 Men Consider note removed.
# Placed after every other men's step.
_m1973b = ['Bob Rigby', 'Mike Winter', 'Mike Ivanow', 'Norm Wingert', 'Shep Messing',
           'Gary Allison', 'Dave Jokerst', 'Mickey Cohen', 'Bill Nuttall', 'Alan Mayer',
           'Bruce Arena', 'Chuck Zorumski', 'Frank Tusinski', 'Jim May', 'Gene DuChateau']
assert len(_m1973b) == 15 and len(set(_m1973b)) == 15
_i1973b = [i for i, r in enumerate(men) if r['year'] == 1973]
assert _i1973b == list(range(_i1973b[0], _i1973b[-1] + 1)) and len(_i1973b) == 15, _i1973b
assert sorted(men[i]['name'] for i in _i1973b) == sorted(
    [n for n in _m1973b if n not in ('Gary Allison', 'Frank Tusinski', 'Gene DuChateau')]
    + ['Arnie Mausser', 'Bill Mishalow', 'Bob Stetler']), [men[i] for i in _i1973b]
by_year[1973] = [{'year': 1973, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1973b)]
men[_i1973b[0]:_i1973b[-1] + 1] = by_year[1973]

# Billy (Dec 23, 2026, t151u): 1985 Women "10 kats 11 LF taylor 12 schockow 13 kositc 14 holland
# 15 gegg", "clear those 15".
# #1-#15 = Kim Wyant, Ruth Harker, Janine Szpara, Gina Burrows, Tracee Whitley, Kim Maslin, Kathleen O’Dell,
# Barb Wickstrand, Mary Harvey, Lori Kats, Lori Farber Taylor, Joan Schockow, Kathy Kostic, Jan Holland,
# Gretchen Zigante. Jan Holland (1985 Women Consider note) comes in at #14; Lori Kats moves from #12 to #10;
# Noreen Paris (was #15) leaves the list.
# All 15 cleared; 1985 Women Consider note (Jan Holland) removed. Applied after every other 1985 women's step.
_w1985b = ['Kim Wyant', 'Ruth Harker', 'Janine Szpara', 'Gina Burrows', 'Tracee Whitley', 'Kim Maslin',
           'Kathleen O\u2019Dell', 'Barb Wickstrand', 'Mary Harvey', 'Lori Kats', 'Lori Farber Taylor',
           'Joan Schockow', 'Kathy Kostic', 'Jan Holland', 'Gretchen Zigante']
assert len(_w1985b) == 15 and len(set(_w1985b)) == 15
assert 1985 in won_hist, sorted(won_hist)
assert sorted(won_hist[1985]) == sorted(
    [n for n in _w1985b if n != 'Jan Holland'] + ['Noreen Paris']), won_hist[1985]
won_hist[1985] = list(_w1985b)

# Billy (Dec 23, 2026): 1950 Men, bump Frank Borghi from #3 to #1; Gene Olaff slides to #2, Bob Burkard to #3.
# #4-#15 unchanged. #1 Frank Borghi cleared. Placed after every other men's step.
_i1950 = [i for i, r in enumerate(men) if r['year'] == 1950]
assert _i1950 == list(range(_i1950[0], _i1950[-1] + 1)) and len(_i1950) == 15, _i1950
_cur1950 = [r['name'] for r in sorted((men[i] for i in _i1950), key=lambda r: r['rank'])]
_m1950 = ['Frank Borghi', 'Gene Olaff', 'Bob Burkard'] + _cur1950[3:]
assert _cur1950[:3] in (['Gene Olaff', 'Bob Burkard', 'Frank Borghi'], ['Frank Borghi', 'Gene Olaff', 'Bob Burkard']), _cur1950
assert len(set(_m1950)) == 15 and sorted(_m1950) == sorted(_cur1950), (_m1950, _cur1950)
by_year[1950] = [{'year': 1950, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1950)]
men[_i1950[0]:_i1950[-1] + 1] = by_year[1950]

# Billy (Dec 23, 2026, t154u): 1986 Women "8 whitley 9 griffin 10 o'dell 11 kostic 12 schockow
# 13 kats 14 starr 15 paris", "clear the top 12".
# #1-#15 = Janine Szpara, Kim Wyant, Gretchen Zigante, Mary Harvey, Kim Maslin, Barb Wickstrand, Carla DeSantis,
# Tracee Whitley, Amy Griffin, Kathleen O’Dell, Kathy Kostic, Joan Schockow, Lori Kats, Jen Starr, Noreen Paris.
# Noreen Paris (1986 Women Consider note) comes in at #15; Anne Sherow (was #15) leaves the list.
# Top 12 cleared; #13 Lori Kats, #14 Jen Starr, #15 Noreen Paris left unchecked; 1986 Women Consider note (Noreen Paris)
# removed. Applied after every other 1986 women's step.
_w1986b = ['Janine Szpara', 'Kim Wyant', 'Gretchen Zigante', 'Mary Harvey', 'Kim Maslin', 'Barb Wickstrand',
           'Carla DeSantis', 'Tracee Whitley', 'Amy Griffin', 'Kathleen O\u2019Dell', 'Kathy Kostic', 'Joan Schockow',
           'Lori Kats', 'Jen Starr', 'Noreen Paris']
assert len(_w1986b) == 15 and len(set(_w1986b)) == 15
assert 1986 in won_hist, sorted(won_hist)
assert sorted(won_hist[1986]) in (sorted(
    [n for n in _w1986b if n != 'Noreen Paris'] + ['Anne Sherow']), sorted(_w1986b)), won_hist[1986]
won_hist[1986] = list(_w1986b)

# Batch 2 of Billy's signed-off ranking updates (Dec 23, 2026). Placed after every other men's/women's step.

def _set_men_b2(y, new, prev):
    assert len(new) == 15 and len(set(new)) == 15
    idx = [i for i, r in enumerate(men) if r['year'] == y]
    assert idx == list(range(idx[0], idx[-1] + 1)) and len(idx) == 15, idx
    cur = [men[i]['name'] for i in sorted(idx, key=lambda i: men[i]['rank'])]
    assert cur in (prev, new), (y, cur)
    by_year[y] = [{'year': y, 'rank': i + 1, 'name': n} for i, n in enumerate(new)]
    men[idx[0]:idx[-1] + 1] = by_year[y]

# 2024 Men: #8 Tyler Miller removed; #9-#15 move up to #8-#14; Stefan Frei (2024 Men Consider note) in at #15.
# #1-#7 stay cleared; #8-#15 left unchecked. Stefan Frei removed from the 2024 Men Consider note.
_set_men_b2(2024,
    ['Matt Turner', 'Ethan Horvath', 'Brad Stuver', 'Joe Willis', 'Zack Steffen', 'Chris Brady', 'Roman Celentano',
     'Zac MacMath', 'Drake Callender', 'Matt Freese', 'Josh Cohen', 'John McCarthy', 'William Yarbrough',
     'Gabriel Slonina', 'Stefan Frei'],
    ['Matt Turner', 'Ethan Horvath', 'Brad Stuver', 'Joe Willis', 'Zack Steffen', 'Chris Brady', 'Roman Celentano',
     'Tyler Miller', 'Zac MacMath', 'Drake Callender', 'Matt Freese', 'Josh Cohen', 'John McCarthy',
     'William Yarbrough', 'Gabriel Slonina'])

# 2015 Men: #12 Chris Seitz dropped; #13-#15 move up to #12-#14; David Bingham (2015 Men Consider note) in at #15.
# #1-#11 stay cleared; #12-#15 left unchecked. David Bingham removed from the 2015 Men Consider note.
_set_men_b2(2015,
    ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Nick Rimando', 'William Yarbrough', 'Brad Friedel', 'Stefan Frei',
     'Steve Clark', 'Tim Melia', 'Tyler Deric', 'Bill Hamid', 'Evan Bush', 'Brian Rowe', 'Bobby Shuttleworth',
     'David Bingham'],
    ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Nick Rimando', 'William Yarbrough', 'Brad Friedel', 'Stefan Frei',
     'Steve Clark', 'Tim Melia', 'Tyler Deric', 'Bill Hamid', 'Chris Seitz', 'Evan Bush', 'Brian Rowe',
     'Bobby Shuttleworth'])

# 2017 Men: #12 Steve Clark replaced by Alex Bono (2017 Men Consider note); #12 Alex Bono cleared.
# Alex Bono removed from the 2017 Men Consider note.
_set_men_b2(2017,
    ['Brad Guzan', 'Tim Howard', 'Tim Melia', 'Joe Bendik', 'Luis Robles', 'Ethan Horvath', 'Stefan Frei',
     'Bill Hamid', 'Tyler Deric', 'Jimmy Maurer', 'Joe Willis', 'Alex Bono', 'Nick Rimando', 'Bobby Shuttleworth',
     'Sean Johnson'],
    ['Brad Guzan', 'Tim Howard', 'Tim Melia', 'Joe Bendik', 'Luis Robles', 'Ethan Horvath', 'Stefan Frei',
     'Bill Hamid', 'Tyler Deric', 'Jimmy Maurer', 'Joe Willis', 'Steve Clark', 'Nick Rimando', 'Bobby Shuttleworth',
     'Sean Johnson'])

# 2025 Men: #12 John McCarthy cleared. Gabriel Slonina (#13) and Bill Hamid (#15) dropped; Patrick Schulte takes
# #13 and Sean Johnson takes #15 (both from the 2025 Men Consider note); Josh Cohen stays #14.
# #13-#15 left unchecked. Patrick Schulte and Sean Johnson removed from the 2025 Men Consider note.
_set_men_b2(2025,
    ['Matt Turner', 'Matt Freese', 'Zack Steffen', 'Ethan Horvath', 'Joe Willis', 'Chris Brady', 'Brad Stuver',
     'Roman Celentano', 'Carlos dos Santos', 'Jonathan Klinsmann', 'Stefan Frei', 'John McCarthy',
     'Patrick Schulte', 'Josh Cohen', 'Sean Johnson'],
    ['Matt Turner', 'Matt Freese', 'Zack Steffen', 'Ethan Horvath', 'Joe Willis', 'Chris Brady', 'Brad Stuver',
     'Roman Celentano', 'Carlos dos Santos', 'Jonathan Klinsmann', 'Stefan Frei', 'John McCarthy',
     'Gabriel Slonina', 'Josh Cohen', 'Bill Hamid'])

# 2014 Women: Kelsey Wys (2014 Women Consider note) in at #12; Adrianna Franch (was #12) leaves the list;
# #13-#15 Robyn Jones, Allison Lipsher, Aubrey Kingsbury unchanged. #12 Kelsey Wys cleared.
# Kelsey Wys removed from the 2014 Women Consider note.
_w2014b2 = ['Hope Solo', 'Alyssa Naeher', 'Ashlyn Harris', 'Nicole Barnhart', 'Jillian Loyden', 'Libby Stout',
            'Katie Fraine', 'Brittany Cameron', 'Haley Kopmeyer', 'Michelle Betos', 'Chantel Jones', 'Kelsey Wys',
            'Robyn Jones', 'Allison Lipsher', 'Aubrey Kingsbury']
assert len(_w2014b2) == 15 and len(set(_w2014b2)) == 15
assert sorted(won_hist[2014]) in (sorted([n for n in _w2014b2 if n != 'Kelsey Wys'] + ['Adrianna Franch']),
                                  sorted(_w2014b2)), won_hist[2014]
won_hist[2014] = list(_w2014b2)

# 2022 Women: Katie Atkinson (nee Lund) in at #10; Ashlyn Harris and Katie Fraine slide to #11 and #12;
# Adelaide Gay (was #12) leaves the list; #13-#15 unchanged. #10 Katie Atkinson cleared;
# #11 Ashlyn Harris and #12 Katie Fraine stay unchecked.
_w2022b2 = ['Bella Bixby', 'Aubrey Kingsbury', 'Alyssa Naeher', 'Jane Campbell', 'Casey Murphy', 'Adrianna Franch',
            'Phallon Tullis-Joyce', 'Michelle Betos', 'Mandy McGlynn', 'Katie Atkinson', 'Ashlyn Harris',
            'Katie Fraine', 'Emily Boyd', 'Katelyn Rowland', 'Cassie Miller']
assert len(_w2022b2) == 15 and len(set(_w2022b2)) == 15
assert sorted(s[2] for s in won_recent[2022]) in (sorted([n for n in _w2022b2 if n != 'Katie Atkinson'] + ['Adelaide Gay']),
                                                 sorted(_w2022b2)), won_recent[2022]
won_recent[2022] = [(None, None, n) for n in _w2022b2]

# Batch 3 of Billy's signed-off ranking updates (Dec 23, 2026). Placed after every other men's/women's step.

# 2018 Men: Sean Johnson (2018 Men Consider note) takes #14 in place of Joe Bendik; #1-#13 and #15 Patrick McLain
# unchanged. #14 Sean Johnson left unchecked (#1-#13 stay cleared, #15 unchecked).
# Sean Johnson removed from the 2018 Men Consider note (Quentin Westberg and the other Consider names kept).
_set_men_b2(2018,
    ['Tim Melia', 'Ethan Horvath', 'Stefan Frei', 'Brad Guzan', 'Zack Steffen', 'Tim Howard', 'Luis Robles',
     'Jeff Attinella', 'Jimmy Maurer', 'Nick Rimando', 'Joe Willis', 'Bill Hamid', 'Steve Clark', 'Sean Johnson',
     'Patrick McLain'],
    ['Tim Melia', 'Ethan Horvath', 'Stefan Frei', 'Brad Guzan', 'Zack Steffen', 'Tim Howard', 'Luis Robles',
     'Jeff Attinella', 'Jimmy Maurer', 'Nick Rimando', 'Joe Willis', 'Bill Hamid', 'Steve Clark', 'Joe Bendik',
     'Patrick McLain'])

# 2001 Women: Melissa Moore bumped from #9 to #8; Hope Solo slides from #8 to #9; everyone else unchanged.
# #8 Melissa Moore cleared; #9 Hope Solo stays unchecked (top 7 stay cleared).
_w2001b3 = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Emily Shaw', 'Jaime Pagliarulo',
            'Saskia Webber', 'Melissa Moore', 'Hope Solo', 'Shelley Finger', 'Nicole Barnhart', 'Kristin Luckenbill',
            'Jenni Branam', 'Melanie Wilson', 'Dawn Greathouse']
assert len(_w2001b3) == 15 and len(set(_w2001b3)) == 15
assert 2001 in won_hist, sorted(won_hist)
assert sorted(won_hist[2001]) == sorted(_w2001b3), won_hist[2001]
won_hist[2001] = list(_w2001b3)

# Batch 4 of Billy's signed-off ranking updates (Dec 23, 2026). Placed after every other men's/women's step.

# 1954 Men: bump Don Malinowski from #9 to #1; #1-#8 Frank Borghi ... Cecil Moore slide down to #2-#9;
# #10-#15 unchanged (nobody leaves the list). #1 Don Malinowski cleared.
_i1954 = [i for i, r in enumerate(men) if r['year'] == 1954]
assert _i1954 == list(range(_i1954[0], _i1954[-1] + 1)) and len(_i1954) == 15, _i1954
_cur1954 = [r['name'] for r in sorted((men[i] for i in _i1954), key=lambda r: r['rank'])]
_prev1954 = ['Frank Borghi', 'Bob Burkard', 'Hank Noga', 'Gino Gardassanich', 'Vic Ottoboni', 'Svend Engedal',
             'Louis Scott', 'Cecil Moore', 'Don Malinowski', 'Ted Bondi', 'Juri Kulishenko', 'Mike McGrail',
             'Bob Yingling', 'Orlando ' + 'Jones', 'Helmut Michel']
_m1954 = ['Don Malinowski'] + _prev1954[:8] + _prev1954[9:]
assert _cur1954 in (_prev1954, _m1954), _cur1954
assert len(set(_m1954)) == 15
by_year[1954] = [{'year': 1954, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1954)]
men[_i1954[0]:_i1954[-1] + 1] = by_year[1954]

# 1957 Men: put Bob Burkard (was #6) at #1, slide Svend Engedal (not previously on the 1957 list or Consider note)
# in at #2; Frank Borghi ... Richard Williams slide down; George Rach (was #15) leaves the list and goes to the
# 1957 Men Consider note; Moe Morhardt moves up to #15. No 1957 check-offs.
_set_men_b2(1957,
    ['Bob Burkard', 'Svend Engedal', 'Frank Borghi', 'Hank Noga', 'Vic Ottoboni', 'Don Malinowski',
     'Juri Kulishenko', 'Gino Gardassanich', 'Helmut Michel', 'Frank Alameda', 'Paul Freitag', 'Uwe Schwart',
     'Leroy Franks', 'Richard Williams', 'Moe Morhardt'],
    ['Frank Borghi', 'Hank Noga', 'Vic Ottoboni', 'Don Malinowski', 'Juri Kulishenko', 'Bob Burkard',
     'Gino Gardassanich', 'Helmut Michel', 'Frank Alameda', 'Paul Freitag', 'Uwe Schwart', 'Leroy Franks',
     'Richard Williams', 'Moe Morhardt', 'George Rach'])

# 1993 Women: Skye Eddy (1993 Women Consider note) in at #9; Erin Fahey (was #9) and everyone below slide down
# one spot; Melissa Moore (was #15) leaves the list. #9 Skye Eddy cleared. Skye Eddy removed from Consider note.
_w1993b4 = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Briana Scurry',
            'Jen Mead', 'Shelley Finger', 'Skye Eddy', 'Erin Fahey', 'Tracy Noonan', 'Jen Grissinger',
            'Maja Hansen', 'Janine Szpara', 'Rebecca Hornbacher']
assert len(_w1993b4) == 15 and len(set(_w1993b4)) == 15
assert 1993 in won_hist, sorted(won_hist)
assert sorted(won_hist[1993]) in (sorted([n for n in _w1993b4 if n != 'Skye Eddy'] + ['Melissa Moore']),
                                 sorted(_w1993b4)), won_hist[1993]
won_hist[1993] = list(_w1993b4)

# 1990 Women: Gretchen Zigante (was #12) moves to #4 and is cleared, #4-#11 slide down; Karen Richter (1990 Women
# Consider note) goes in right under Kim Wyant at #8 and is cleared; Lindsay Brecher (was #15) leaves the list and
# goes to the 1990 Women Consider note (Karen Richter removed from it). #14 Briana Scurry, #15 Merridee Proost unchecked.
_w1990b4 = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Gretchen Zigante', 'Janine Szpara', 'Heather Taggart',
            'Kim Wyant', 'Karen Richter', 'Karen Romero', 'Wendy Logan', 'Saskia Webber', 'Andrea Rippe',
            'Kathy Carter', 'Briana Scurry', 'Merridee Proost']
assert len(_w1990b4) == 15 and len(set(_w1990b4)) == 15
assert 1990 in won_hist, sorted(won_hist)
assert sorted(won_hist[1990]) in (sorted([n for n in _w1990b4 if n != 'Karen Richter'] + ['Lindsay Brecher']),
                                 sorted(_w1990b4)), won_hist[1990]
won_hist[1990] = list(_w1990b4)

# 1971 Men (Billy, Dec 23, 2026): #1-#15 = Orest Banach, Mike Ivanow, Shep Messing, Joe Right, Ron Mella,
# Dave Jokerst, Cal Kern, Bob Rigby, Bill Nuttall, Alan Mayer, Mike Winter, Joe Baum, Steve Burnside,
# Norm Wingert, Mickey Cohen. Joe Right (1971 Men Consider note) in at #4 and Joe Baum (Consider note) in at #12;
# Bruce Arena (was #14) and Frank Tusinski (was #15) leave the list. All 15 cleared; 1971 Men Consider note removed.
_set_men_b2(1971,
    ['Orest Banach', 'Mike Ivanow', 'Shep Messing', 'Joe Right', 'Ron Mella', 'Dave Jokerst', 'Cal Kern',
     'Bob Rigby', 'Bill Nuttall', 'Alan Mayer', 'Mike Winter', 'Joe Baum', 'Steve Burnside', 'Norm Wingert',
     'Mickey Cohen'],
    ['Orest Banach', 'Mike Ivanow', 'Dave Jokerst', 'Shep Messing', 'Bob Rigby', 'Ron Mella', 'Cal Kern', 'Alan Mayer', 'Mike Winter', 'Bill Nuttall', 'Mickey Cohen', 'Norm Wingert', 'Steve Burnside', 'Bruce Arena', 'Frank Tusinski'])

# 1965-1968 Men (Billy, Dec 23, 2026): final top 15 for each year; all 15 cleared; Consider notes removed.
# 1965 Men: #1-#15 = Victor Gerley, Uwe Schwart, Paul Freitag, Gary DeLong, Joe Machnik, Don Brennan,
# Sandy Feher, John Cotton, Mike Spinello, Thomas Allen, Mike Ivanow, John Garrison, George Scipione,
# Ted Isaacson, Gerald Vredenburgh. Uwe Schwart, Don Brennan, John Cotton, John Garrison and George Scipione in;
# Dave Robben, Rob Black, Jim Conley, Dave Jokerst and Ford Brunner off.
_set_men_b2(1965,
    ['Victor Gerley', 'Uwe Schwart', 'Paul Freitag', 'Gary DeLong', 'Joe Machnik', 'Don Brennan', 'Sandy Feher',
     'John Cotton', 'Mike Spinello', 'Thomas Allen', 'Mike Ivanow', 'John Garrison', 'George Scipione',
     'Ted Isaacson', 'Gerald Vredenburgh'],
    ['Paul Freitag', 'Victor Gerley', 'Gary DeLong', 'Sandy Feher', 'Dave Robben', 'Joe Machnik', 'Thomas Allen',
     'Gerald Vredenburgh', 'Rob Black', 'Ted Isaacson', 'Mike Spinello', 'Jim Conley', 'Mike Ivanow', 'Dave Jokerst',
     'Ford Brunner'])

# 1966 Men: #1-#15 = Victor Gerley, Paul Freitag, Gary DeLong, Mike Ivanow, Sandy Feher, Joe Machnik,
# Orest Banach, John Garrison, Thomas Allen, Ford Brunner, Gerald Vredenburgh, Joe Baum, Mickey Cohen,
# Ted Isaacson, Jim Conley. John Garrison, Ford Brunner, Joe Baum and Mickey Cohen in;
# Dave Jokerst, Dave Robben, Rob Black and Ron Mella off.
_set_men_b2(1966,
    ['Victor Gerley', 'Paul Freitag', 'Gary DeLong', 'Mike Ivanow', 'Sandy Feher', 'Joe Machnik', 'Orest Banach',
     'John Garrison', 'Thomas Allen', 'Ford Brunner', 'Gerald Vredenburgh', 'Joe Baum', 'Mickey Cohen',
     'Ted Isaacson', 'Jim Conley'],
    ['Paul Freitag', 'Victor Gerley', 'Gary DeLong', 'Sandy Feher', 'Mike Ivanow', 'Dave Jokerst', 'Orest Banach',
     'Thomas Allen', 'Gerald Vredenburgh', 'Dave Robben', 'Joe Machnik', 'Rob Black', 'Ted Isaacson', 'Jim Conley',
     'Ron Mella'])

# 1967 Men: #1-#15 = Paul Freitag, Mike Ivanow, Gary DeLong, Victor Gerley, Orest Banach, Sandy Feher,
# Ford Brunner, Joe Baum, Mario Jelencovich, Joe Machnik, Mickey Cohen, Dan Bowler, Craig Hannas,
# Dave Jokerst, Tony DiCicco. Dan Bowler, Craig Hannas and Tony DiCicco in; Dave Robben, Ron Mella and
# Bill Nuttall off. (Billy wrote "Tony DiCicco Jr."; the canonical spelling used here is "Tony DiCicco".)
_set_men_b2(1967,
    ['Paul Freitag', 'Mike Ivanow', 'Gary DeLong', 'Victor Gerley', 'Orest Banach', 'Sandy Feher', 'Ford Brunner',
     'Joe Baum', 'Mario Jelencovich', 'Joe Machnik', 'Mickey Cohen', 'Dan Bowler', 'Craig Hannas', 'Dave Jokerst',
     'Tony DiCicco'],
    ['Paul Freitag', 'Victor Gerley', 'Sandy Feher', 'Gary DeLong', 'Orest Banach', 'Mike Ivanow', 'Dave Jokerst',
     'Dave Robben', 'Ron Mella', 'Joe Baum', 'Joe Machnik', 'Ford Brunner', 'Mario Jelencovich', 'Mickey Cohen',
     'Bill Nuttall'])

# 1968 Men: #1-#15 = Gary DeLong, Sandy Feher, Victor Gerley, Paul Freitag, Orest Banach, Mario Jelencovich,
# Mike Ivanow, Joe Baum, Dave Jokerst, Shep Messing, Bill Nuttall, Craig Hannas, Ron Mella, Bruce Parkhill,
# Mickey Cohen. Paul Freitag in; Dave Robben off.
_set_men_b2(1968,
    ['Gary DeLong', 'Sandy Feher', 'Victor Gerley', 'Paul Freitag', 'Orest Banach', 'Mario Jelencovich', 'Mike Ivanow',
     'Joe Baum', 'Dave Jokerst', 'Shep Messing', 'Bill Nuttall', 'Craig Hannas', 'Ron Mella', 'Bruce Parkhill',
     'Mickey Cohen'],
    ['Victor Gerley', 'Sandy Feher', 'Gary DeLong', 'Orest Banach', 'Mike Ivanow', 'Dave Jokerst', 'Ron Mella',
     'Joe Baum', 'Mario Jelencovich', 'Bruce Parkhill', 'Dave Robben', 'Shep Messing', 'Mickey Cohen', 'Bill Nuttall',
     'Craig Hannas'])

# Batch 5 of Billy's signed-off ranking updates (Dec 23, 2026). Placed after every other men's/women's step.

# 1953 Men: Bob Burkard (was #2) moves to #1; Frank Borghi slides to #2; #3-#15 unchanged.
# #1 not cleared (not requested); no 1953 check-offs. Cecil Moore is already #7, so not added to Consider.
_set_men_b2(1953,
    ['Bob Burkard', 'Frank Borghi', 'Gene Olaff', 'Hank Noga', 'Gino Gardassanich', 'Louis Scott', 'Cecil Moore',
     'Vic Ottoboni', 'Svend Engedal', 'Don Malinowski', 'Ted Bondi', 'Juri Kulishenko', 'Bob Yingling',
     'Mike McGrail', 'Will Ferguson'],
    ['Frank Borghi', 'Bob Burkard', 'Gene Olaff', 'Hank Noga', 'Gino Gardassanich', 'Louis Scott', 'Cecil Moore',
     'Vic Ottoboni', 'Svend Engedal', 'Don Malinowski', 'Ted Bondi', 'Juri Kulishenko', 'Bob Yingling',
     'Mike McGrail', 'Will Ferguson'])

# 1955 Men: bump Don Malinowski from #7 to #1; #1-#6 Frank Borghi ... Cecil Moore slide down to #2-#7;
# #8-#15 unchanged. #1 Don Malinowski cleared.
_set_men_b2(1955,
    ['Don Malinowski', 'Frank Borghi', 'Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Svend Engedal', 'Cecil Moore',
     'Gino Gardassanich', 'Ted Bondi', 'Juri Kulishenko', 'Orlando ' + 'Jones', 'Bob Yingling', 'Helmut Michel',
     'Frank Alameda', 'Michael Easterling'],
    ['Frank Borghi', 'Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Svend Engedal', 'Cecil Moore', 'Don Malinowski',
     'Gino Gardassanich', 'Ted Bondi', 'Juri Kulishenko', 'Orlando ' + 'Jones', 'Bob Yingling', 'Helmut Michel',
     'Frank Alameda', 'Michael Easterling'])

# 1937 Men: bump Ray Voltz from #5 to #1; #1-#4 Stanley Chesney ... Johnny Hamm slide down to #2-#5;
# #6-#15 unchanged. #1 Ray Voltz cleared.
_set_men_b2(1937,
    ['Ray Voltz', 'Stanley Chesney', 'Gil Schuerholz', 'Joe Silovsky', 'Johnny Hamm', 'Bob Denton', 'Charlie Bedogne',
     'George Davis', 'Walter Romanowicz', 'Frank Bartkus', 'Les Griffith', "Albert Di'Orio", 'Frank Benick',
     'Chuck Tengler', 'Steve Rozbora'],
    ['Stanley Chesney', 'Gil Schuerholz', 'Joe Silovsky', 'Johnny Hamm', 'Ray Voltz', 'Bob Denton', 'Charlie Bedogne',
     'George Davis', 'Walter Romanowicz', 'Frank Bartkus', 'Les Griffith', "Albert Di'Orio", 'Frank Benick',
     'Chuck Tengler', 'Steve Rozbora'])

# 2000 Women: Emily Oleksiuk (2000 Women Consider note; same person as Emily Shaw) in at #10 and cleared;
# Erin Fahey (was #10) and everyone below slide down one spot; Kristin Luckenbill (was #15) leaves the list and
# goes to the 2000 Women Consider note. Emily Oleksiuk and Emily Shaw removed from the Consider note.
_w2000b5 = ['Siri Mullinix', 'Briana Scurry', 'LaKeysia Beene', 'Hope Solo', 'Jenni Branam', 'Saskia Webber',
            'Tracy Noonan', 'Jaime Pagliarulo', 'Jen Mead', 'Emily Oleksiuk', 'Erin Fahey', 'Shelley Finger',
            'Melissa Moore', 'Rebecca Hornbacher', 'Janine Szpara']
assert len(_w2000b5) == 15 and len(set(_w2000b5)) == 15
assert 2000 in won_hist, sorted(won_hist)
assert sorted('Emily Oleksiuk' if n == 'Emily Shaw' else n for n in won_hist[2000]) in (
    sorted([n for n in _w2000b5 if n != 'Emily Oleksiuk'] + ['Kristin Luckenbill']), sorted(_w2000b5)), won_hist[2000]
won_hist[2000] = list(_w2000b5)

# 1992 Women: bump Janine Szpara from #12 to #5 (right above Karen Richter) and clear her; Karen Richter (was #5)
# ... Erin Fahey (was #11) slide down one spot; #13-#15 unchanged. Erin Fahey (now #12) also cleared.
_w1992b5 = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Janine Szpara', 'Karen Richter', 'Sue Wall',
            'Briana Scurry', 'Jen Mead', 'Shelley Finger', 'Tracy Noonan', 'Erin Fahey', 'Skye Eddy', 'Maja Hansen',
            'Rebecca Hornbacher']
assert len(_w1992b5) == 15 and len(set(_w1992b5)) == 15
assert 1992 in won_hist, sorted(won_hist)
assert sorted(won_hist[1992]) == sorted(_w1992b5), won_hist[1992]
won_hist[1992] = list(_w1992b5)

# 1997 Women: #15 Meredith Flaherty replaced by Kristin Luckenbill (1997 Women Consider note); #15 Kristin Luckenbill
# cleared, making 1997 Women 15/15 cleared; 1997 Women Consider note removed.
_w1997b5 = ['Briana Scurry', 'Tracy Noonan', 'Saskia Webber', 'Jen Mead', 'Jaime Pagliarulo', 'Janine Szpara',
            'Kim Wyant', 'Shelley Finger', 'Erin Fahey', 'Siri Mullinix', 'LaKeysia Beene', 'Danielle Dion',
            'Rebecca Hornbacher', 'Melissa Moore', 'Kristin Luckenbill']
assert len(_w1997b5) == 15 and len(set(_w1997b5)) == 15
assert 1997 in won_hist, sorted(won_hist)
assert sorted(won_hist[1997]) in (sorted(_w1997b5[:14] + ['Meredith Flaherty']), sorted(_w1997b5)), won_hist[1997]
won_hist[1997] = list(_w1997b5)

# 1996 Men (Billy, Dec 23, 2026, t158u): #1-#15 = Kasey Keller, Brad Friedel, Juergen Sommer, Mark Dodd,
# Tony Meola, Mark Dougherty, Mark Simpson, Zach Thornton, Jeff Causey, Bo Oshoniyi, Mike Ammann, Ian Feuer,
# Marcus Hahnemann, Jon Busch, Kevin Hartman. Mark Dougherty, Mark Simpson and Zach Thornton (1996 Men Consider
# note) come in; Joe Cannon (was #5), Matt Reis (was #8) and Tim Howard (was #9) leave the list. All 15 cleared;
# 1996 Men Consider note removed.
_set_men_b2(1996,
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mark Dougherty', 'Mark Simpson',
     'Zach Thornton', 'Jeff Causey', 'Bo Oshoniyi', 'Mike Ammann', 'Ian Feuer', 'Marcus Hahnemann', 'Jon Busch',
     'Kevin Hartman'],
    ['Kasey Keller', 'Brad Friedel', 'Tony Meola', 'Mark Dodd', 'Joe Cannon', 'Juergen Sommer', 'Kevin Hartman',
     'Matt Reis', 'Tim Howard', 'Ian Feuer', 'Jon Busch', 'Bo Oshoniyi', 'Mike Ammann', 'Jeff Causey',
     'Marcus Hahnemann'])

# 2008 Men (Billy, Dec 23, 2026, t159u): #1-#5 unchanged; #6-#15 = Kasey Keller, Matt Reis, Nick Rimando,
# Troy Perkins, Kevin Hartman, Joe Cannon, Will Hesmer, Zach Wells, Jon Conway, Matt Pickens. Kasey Keller
# (2008 Men Consider note) comes in at #6; Dan Kennedy (was #14) leaves the list. All 15 cleared; 2008 Men
# Consider note removed.
_set_men_b2(2008,
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Marcus Hahnemann', 'Jon Busch', 'Kasey Keller', 'Matt Reis',
     'Nick Rimando', 'Troy Perkins', 'Kevin Hartman', 'Joe Cannon', 'Will Hesmer', 'Zach Wells', 'Jon Conway',
     'Matt Pickens'],
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Marcus Hahnemann', 'Jon Busch', 'Matt Reis', 'Will Hesmer',
     'Jon Conway', 'Nick Rimando', 'Kevin Hartman', 'Troy Perkins', 'Joe Cannon', 'Zach Wells', 'Dan Kennedy',
     'Matt Pickens'])

# 2016 Women (Billy, Dec 23, 2026, t161u): keep #1-#4; #5-#15 = Michelle Betos, Nicole Barnhart, Libby Stout,
# Caroline Stanley, Alyssa Giannetti, Brittany Cameron, Katie Fraine, Madalyn Schiffel, Ashley Thompson,
# Haley Kopmeyer, Kelsey Wys. Caroline Stanley, Alyssa Giannetti, Madalyn Schiffel and Ashley Thompson
# (2016 Women Consider note) come in; Brett Maron (was #10), Adelaide Gay (was #13), Michele Dalton (was #14)
# and Aubrey Kingsbury (was #15) leave the list. All 15 cleared; 2016 Women Consider note removed.
_w2016b = ['Hope Solo', 'Ashlyn Harris', 'Alyssa Naeher', 'Adrianna Franch', 'Michelle Betos',
           'Nicole Barnhart', 'Libby Stout', 'Caroline Stanley', 'Alyssa Giannetti', 'Brittany Cameron',
           'Katie Fraine', 'Madalyn Schiffel', 'Ashley Thompson', 'Haley Kopmeyer', 'Kelsey Wys']
assert len(_w2016b) == 15 and len(set(_w2016b)) == 15
assert 2016 in won_recent, sorted(won_recent)
assert sorted(s[2] for s in won_recent[2016]) in (
    sorted([n for n in _w2016b if n not in ('Caroline Stanley', 'Alyssa Giannetti', 'Madalyn Schiffel',
                                            'Ashley Thompson')] +
           ['Brett Maron', 'Adelaide Gay', 'Michele Dalton', 'Aubrey Kingsbury']), sorted(_w2016b)), won_recent[2016]
won_recent[2016] = [(None, None, n) for n in _w2016b]

# 1964 Men (Billy, Dec 23, 2026, via yearly bot): #1-#15 = Uwe Schwart, Victor Gerley, Paul Freitag,
# Hank Noga, Gary DeLong, Sandy Feher, Joe Machnik, Timothy Tarpley, Bob Johnson, Frank Mangiola,
# Dave Robben, Mike Spinello, Charlie Toth, John Garrison, Robert Levering. Confirmed swap: #11 Dave Robben
# above #12 Mike Spinello. Bob Johnson, Charlie Toth, John Garrison and Robert Levering (1964 Men Consider
# note) come in; Thomas Allen (was #11), Gerald Vredenburgh (was #12), Rob Black (was #13) and Ted Isaacson
# (was #14) leave the list. All 15 cleared; 1964 Men Consider note removed.
_set_men_b2(1964,
    ['Uwe Schwart', 'Victor Gerley', 'Paul Freitag', 'Hank Noga', 'Gary DeLong', 'Sandy Feher', 'Joe Machnik',
     'Timothy Tarpley', 'Bob Johnson', 'Frank Mangiola', 'Dave Robben', 'Mike Spinello', 'Charlie Toth',
     'John Garrison', 'Robert Levering'],
    ['Paul Freitag', 'Uwe Schwart', 'Victor Gerley', 'Gary DeLong', 'Sandy Feher', 'Hank Noga', 'Timothy Tarpley',
     'Dave Robben', 'Frank Mangiola', 'Joe Machnik', 'Thomas Allen', 'Gerald Vredenburgh', 'Rob Black',
     'Ted Isaacson', 'Mike Spinello'])

# 2026 Men (Billy, Dec 23, 2026, Batch 6 via yearly bot): keep #1-#13 unchanged; #14 Sean Johnson
# (2026 Men Consider note) comes in and #14 Josh Cohen moves down to #15; John McCarthy (was #15) leaves
# the list. #14 and #15 cleared, making 2026 Men 15/15 cleared; 2026 Men Consider note removed.
_set_men_b2(2026,
    ['Diego Kochen', 'Ethan Horvath', 'Matt Turner', 'Brian Schwake', 'Roman Celentano', 'JT Marcinkowski',
     'Chris Brady', 'Matt Freese', 'Drake Callender', 'Andrew Thomas', 'Patrick Schulte', 'Brad Stuver',
     'John Pulskamp', 'Sean Johnson', 'Josh Cohen'],
    ['Diego Kochen', 'Ethan Horvath', 'Matt Turner', 'Brian Schwake', 'Roman Celentano', 'JT Marcinkowski',
     'Chris Brady', 'Matt Freese', 'Drake Callender', 'Andrew Thomas', 'Patrick Schulte', 'Brad Stuver',
     'John Pulskamp', 'Josh Cohen', 'John McCarthy'])

# 2021 Men (Billy, Dec 23, 2026, Batch 6 via yearly bot): #14 Sean Lewis replaced by JT Marcinkowski
# (2021 Men Consider note); #1-#13 and #15 Logan Ketterer unchanged. #14 JT Marcinkowski cleared
# (14/15 cleared; #15 Logan Ketterer stays unchecked). JT Marcinkowski removed from the 2021 Men Consider note.
_set_men_b2(2021,
    ['Matt Turner', 'Zack Steffen', 'Ethan Horvath', 'Josh Cohen', 'Tyler Miller', 'Sean Johnson',
     'Jimmy Maurer', 'Brad Guzan', 'Tim Melia', 'Bill Hamid', 'Brad Stuver', 'Steve Clark',
     'William Yarbrough', 'JT Marcinkowski', 'Logan Ketterer'],
    ['Matt Turner', 'Zack Steffen', 'Ethan Horvath', 'Josh Cohen', 'Tyler Miller', 'Sean Johnson',
     'Jimmy Maurer', 'Brad Guzan', 'Tim Melia', 'Bill Hamid', 'Brad Stuver', 'Steve Clark',
     'William Yarbrough', 'Sean Lewis', 'Logan Ketterer'])

# 1989 Men (Billy, Dec 23, 2026, Batch 7 via yearly bot): Mark White (was #5) removed; #6 Victor Nogueira slides up to #5
# and is cleared; Scott Manning (1989 Men Consider note) in at #6, left unchecked. #7-#15 unchanged.
# Scott Manning removed from the 1989 Men Consider note.
# Batch 8 (Billy, Dec 23, 2026, via yearly bot): #12 Brad Friedel replaced by Anton Nistl, left unchecked; rest unchanged.
_set_men_b2(1989,
    ["Tony Meola", "David Vanole", "Jeff Duback", "Winston DuBose", "Victor Nogueira", "Scott Manning", "Jamie Swanner",
     "P.J. Johns", "David Brcic", "Mark Dodd", "Kasey Keller", "Anton Nistl", "Juergen Sommer", "Pat Johnston",
     "Dragan Radovich"],
    ["Tony Meola", "David Vanole", "Jeff Duback", "Winston DuBose", "Mark White", "Victor Nogueira", "Jamie Swanner",
     "P.J. Johns", "David Brcic", "Mark Dodd", "Kasey Keller", "Brad Friedel", "Juergen Sommer", "Pat Johnston",
     "Dragan Radovich"])

# 1993 Men (Billy, Dec 23, 2026, Batch 7 via yearly bot): Tim Deck and Dusty Hudock added above Joe Cannon (#12 Tim Deck,
# #13 Dusty Hudock, both unchecked); Matt Reis (was #15) removed; Joe Cannon moves to #14 and Marcus Hahnemann to #15;
# Kevin Hartman (was #14) drops off the list. #1-#11 unchanged.
_set_men_b2(1993,
    ["Tony Meola", "Brad Friedel", "Mark Dodd", "Kasey Keller", "Juergen Sommer", "Ian Feuer", "Pat Johnston",
     "Victor Nogueira", "Jamie Swanner", "Mark Simpson", "Jeff Duback", "Tim Deck", "Dusty Hudock", "Joe Cannon",
     "Marcus Hahnemann"],
    ["Tony Meola", "Brad Friedel", "Mark Dodd", "Kasey Keller", "Juergen Sommer", "Ian Feuer", "Pat Johnston",
     "Victor Nogueira", "Jamie Swanner", "Mark Simpson", "Jeff Duback", "Joe Cannon", "Marcus Hahnemann", "Kevin Hartman",
     "Matt Reis"])

# 1994 Men (Billy, Dec 23, 2026, Batch 7 via yearly bot): David Kramer in at #9 and cleared; Matt Reis (was #12) removed;
# Joe Cannon (was #9) ... Kevin Hartman (was #11) slide down one, #13-#15 unchanged.
_set_men_b2(1994,
    ["Tony Meola", "Brad Friedel", "Juergen Sommer", "Kasey Keller", "Mike Ammann", "Mark Dodd", "Ian Feuer",
     "Marcus Hahnemann", "David Kramer", "Joe Cannon", "Jeff Duback", "Kevin Hartman", "Pat Johnston", "Mark Simpson",
     "Jamie Swanner"],
    ["Tony Meola", "Brad Friedel", "Juergen Sommer", "Kasey Keller", "Mike Ammann", "Mark Dodd", "Ian Feuer",
     "Marcus Hahnemann", "Joe Cannon", "Jeff Duback", "Kevin Hartman", "Matt Reis", "Pat Johnston", "Mark Simpson",
     "Jamie Swanner"])

# 1995 Men (Billy, Dec 23, 2026, Batch 7 via yearly bot): Justin Bryant (was #15) moves up to #7, left unchecked;
# Joe Cannon (was #7) and Jon Busch (was #10) removed; Kevin Hartman ... Bill Andracki close up; Chris Snitko in at #14
# and Paul Grafer in at #15, both unchecked.
# Billy (Dec 24, 2026, t190u): 1995 Men = 1 keller, friedel, sommer, meola, dodd, dougherty, hahnemann, feuer,
# simpson, ammann, duback, johnston; "clear those". #13-#15 = Justin Bryant, Bill Andracki, Chris Snitko, unchecked
# (12/15 cleared). Mark Dougherty (#6), Jeff Duback (#11) and Pat Johnston (#12) come in from the 1995 Men Consider
# note; Kevin Hartman (was #8) and Bo Oshoniyi (was #11) dropped completely per Billy's cut list; Paul Grafer (was
# #15) moves to the 1995 Men Consider note -> "Jeff Causey, Tom Liner, Paul Grafer" (Joe Cannon, Matt Reis, Jon Busch
# and Scott Garlick also removed from that note). Updated in place. Note: the no-Excel rebuild reads
# data-block-real.txt, which carries this list directly.
_set_men_b2(1995,
    ["Kasey Keller", "Brad Friedel", "Juergen Sommer", "Tony Meola", "Mark Dodd", "Mark Dougherty",
     "Marcus Hahnemann", "Ian Feuer", "Mark Simpson", "Mike Ammann", "Jeff Duback", "Pat Johnston",
     "Justin Bryant", "Bill Andracki", "Chris Snitko"],
    ["Kasey Keller", "Brad Friedel", "Juergen Sommer", "Tony Meola", "Mark Dodd", "Marcus Hahnemann", "Joe Cannon",
     "Kevin Hartman", "Ian Feuer", "Jon Busch", "Mark Simpson", "Bo Oshoniyi", "Mike Ammann", "Bill Andracki",
     "Justin Bryant"])

# 1990 Women (Billy, Dec 23, 2026, Batch 7 via yearly bot): Merridee Proost (was #15) moves up to #9 and is cleared;
# Karen Romero (was #9) ... Kathy Carter (was #13) slide down one; Briana Scurry (was #14) moves to #15, unchecked.
_w1990b7 = ["Mary Harvey", "Kim Maslin", "Amy Griffin", "Gretchen Zigante", "Janine Szpara", "Heather Taggart", "Kim Wyant",
     "Karen Richter", "Merridee Proost", "Karen Romero", "Wendy Logan", "Saskia Webber", "Andrea Rippe", "Kathy Carter",
     "Briana Scurry"]
assert len(_w1990b7) == 15 and len(set(_w1990b7)) == 15
assert 1990 in won_hist, sorted(won_hist)
assert sorted(won_hist[1990]) in (sorted(["Mary Harvey", "Kim Maslin", "Amy Griffin", "Gretchen Zigante", "Janine Szpara", "Heather Taggart", "Kim Wyant", "Karen Richter", "Karen Romero", "Wendy Logan", "Saskia Webber", "Andrea Rippe", "Kathy Carter", "Briana Scurry", "Merridee Proost"]), sorted(_w1990b7)), won_hist[1990]
won_hist[1990] = list(_w1990b7)

# 1992 Women (Billy, Dec 23, 2026, Batch 7 via yearly bot): Rebecca Hornbacher (was #15) removed; Karen Romero (1992 Women
# Consider note) in at #12 and cleared, above Erin Fahey; Erin Fahey (was #12, cleared) slides to #13 and stays cleared;
# Skye Eddy and Maja Hansen move to #14/#15. Karen Romero removed from the 1992 Women Consider note.
# Batch 8 (Billy, Dec 23, 2026, via yearly bot): #14 Skye Eddy replaced by Melissa Carr, left unchecked; rest unchanged.
# YBY (Billy, Dec 24, 2026, via yearly bot): Melissa Carr (was #14) moved up to #11, above Tracy Noonan, and cleared; Tracy Noonan,
# Karen Romero and Erin Fahey slide to #12/#13/#14; Maja Hansen stays #15.
_w1992b7 = ["Saskia Webber", "Mary Harvey", "Kim Wyant", "Amy Griffin", "Janine Szpara", "Karen Richter", "Sue Wall",
     "Briana Scurry", "Jen Mead", "Shelley Finger", "Melissa Carr", "Tracy Noonan", "Karen Romero", "Erin Fahey",
     "Maja Hansen"]
assert len(_w1992b7) == 15 and len(set(_w1992b7)) == 15
assert 1992 in won_hist, sorted(won_hist)
assert sorted(won_hist[1992]) in (sorted(["Saskia Webber", "Mary Harvey", "Kim Wyant", "Amy Griffin", "Janine Szpara", "Karen Richter", "Sue Wall", "Briana Scurry", "Jen Mead", "Shelley Finger", "Tracy Noonan", "Erin Fahey", "Skye Eddy", "Maja Hansen", "Rebecca Hornbacher"]), sorted(_w1992b7)), won_hist[1992]
won_hist[1992] = list(_w1992b7)

# 1996 Women (Billy, Dec 23, 2026, Batch 7 via yearly bot): Cheryl Loveless in at #14, left unchecked; Melissa Moore
# (was #14) moves to #15; LaKeysia Beene (was #15) drops off the list.
_w1996b7 = ["Briana Scurry", "Mary Harvey", "Tracy Noonan", "Saskia Webber", "Janine Szpara", "Jen Mead", "Shelley Finger",
     "Kim Wyant", "Erin Fahey", "Jen Grissinger", "Siri Mullinix", "Jaime Pagliarulo", "Rebecca Hornbacher", "Cheryl Loveless",
     "Melissa Moore"]
assert len(_w1996b7) == 15 and len(set(_w1996b7)) == 15
assert 1996 in won_hist, sorted(won_hist)
assert sorted(won_hist[1996]) in (sorted(["Briana Scurry", "Mary Harvey", "Tracy Noonan", "Saskia Webber", "Janine Szpara", "Jen Mead", "Shelley Finger", "Kim Wyant", "Erin Fahey", "Jen Grissinger", "Siri Mullinix", "Jaime Pagliarulo", "Rebecca Hornbacher", "Melissa Moore", "LaKeysia Beene"]), sorted(_w1996b7)), won_hist[1996]
won_hist[1996] = list(_w1996b7)

# 1987 Women (Billy, Dec 23, 2026, Batch 7 via yearly bot): Joan Schockow (was #14) and Lori Kats (was #15) dropped;
# Jen Starr in at #14 and Karen Richter in at #15 (both from the 1987 Women Consider note), both unchecked.
# 1987 Women Consider note removed.
_w1987b7 = ["Amy Griffin", "Janine Szpara", "Kim Wyant", "Mary Harvey", "Kim Maslin", "Gretchen Zigante", "Tracee Whitley",
     "Barb Wickstrand", "Anne Sherow", "Carla DeSantis", "Linn Gassaway", "Lindsay Brecher", "Noreen Paris", "Jen Starr",
     "Karen Richter"]
assert len(_w1987b7) == 15 and len(set(_w1987b7)) == 15
assert 1987 in won_hist, sorted(won_hist)
assert sorted(won_hist[1987]) in (sorted(["Amy Griffin", "Janine Szpara", "Kim Wyant", "Mary Harvey", "Kim Maslin", "Gretchen Zigante", "Tracee Whitley", "Barb Wickstrand", "Anne Sherow", "Carla DeSantis", "Linn Gassaway", "Lindsay Brecher", "Noreen Paris", "Joan Schockow", "Lori Kats"]), sorted(_w1987b7)), won_hist[1987]
won_hist[1987] = list(_w1987b7)

# 1994 Women (Billy, Dec 23, 2026, pt168u): "10 szpara 11 hornbacher 12 hansen 13 moore 14 romero 15 richter; clear szpara".
# #1-#9 unchanged; #10 Janine Szpara (cleared), #11 Rebecca Hornbacher, #12 Maja Hansen, #13 Melissa Moore,
# #14 Karen Romero (1994 Women Consider note) and #15 Karen Richter, all unchecked; Jaime Pagliarulo (was #15) drops
# off the list. Karen Romero removed from the 1994 Women Consider note.
# YBY (Billy, Dec 24, 2026, via yearly bot): #12 Maja Hansen bumped to #11, above Rebecca Hornbacher, and cleared;
# Rebecca Hornbacher slides to #12.
_w1994y49 = ["Briana Scurry", "Saskia Webber", "Mary Harvey", "Kim Wyant", "Tracy Noonan", "Jen Mead", "Shelley Finger",
     "Erin Fahey", "Jen Grissinger", "Janine Szpara", "Maja Hansen", "Rebecca Hornbacher", "Melissa Moore", "Karen Romero",
     "Karen Richter"]
assert len(_w1994y49) == 15 and len(set(_w1994y49)) == 15
assert 1994 in won_hist, sorted(won_hist)
_w1994prev = ["Briana Scurry", "Saskia Webber", "Mary Harvey", "Kim Wyant", "Tracy Noonan", "Jen Mead", "Shelley Finger", "Erin Fahey", "Jen Grissinger",
    "Rebecca Hornbacher", "Janine Szpara", "Karen Richter", "Maja Hansen", "Melissa Moore", "Jaime Pagliarulo"]
assert sorted(won_hist[1994]) in (sorted(_w1994prev), sorted(_w1994prev[:-1] + ["Karen Romero"]), sorted(_w1994y49)), won_hist[1994]
won_hist[1994] = list(_w1994y49)

# 2000 Women (Billy, Dec 23, 2026, pt169u): "10 oleksiuk 11 luckenbill 12 fahey 13 moore 14 hornbacher 15 szpara;
# clear those 15". #1-#9 unchanged; #10 Emily Oleksiuk, #11 Kristin Luckenbill (2000 Women Consider note), #12 Erin Fahey,
# #13 Melissa Moore, #14 Rebecca Hornbacher and #15 Janine Szpara; Shelley Finger (was #12) drops off the list.
# All 15 cleared; 2000 Women Consider note removed.
_w2000y50 = ["Siri Mullinix", "Briana Scurry", "LaKeysia Beene", "Hope Solo", "Jenni Branam", "Saskia Webber", "Tracy Noonan",
     "Jaime Pagliarulo", "Jen Mead", "Emily Oleksiuk", "Kristin Luckenbill", "Erin Fahey", "Melissa Moore", "Rebecca Hornbacher",
     "Janine Szpara"]
assert len(_w2000y50) == 15 and len(set(_w2000y50)) == 15
assert 2000 in won_hist, sorted(won_hist)
_w2000prev = ["Siri Mullinix", "Briana Scurry", "LaKeysia Beene", "Hope Solo", "Jenni Branam", "Saskia Webber", "Tracy Noonan",
    "Jaime Pagliarulo", "Jen Mead", "Emily Oleksiuk", "Erin Fahey", "Shelley Finger", "Melissa Moore", "Rebecca Hornbacher",
    "Janine Szpara"]
assert sorted(won_hist[2000]) in (sorted(_w2000prev), sorted(_w2000prev[:-6] + _w2000y50[9:]), sorted(_w2000y50)), won_hist[2000]
won_hist[2000] = list(_w2000y50)

# Batch 8 of Billy's signed-off ranking updates (Dec 23, 2026, via yearly bot). Placed after every other men's/women's step.
# 1987 Men: #14 Tony Meola replaced by Bob Willen, left unchecked; rest unchanged.
_set_men_b2(1987,
    ["David Vanole", "Jeff Duback", "David Brcic", "Victor Nogueira", "Jamie Swanner", "Winston DuBose", "Arnie Mausser",
     "Jim Gorsek", "P.J. Johns", "Ed Gettemeier", "Tim Harris", "Lou Cioffi", "Dragan Radovich", "Bob Willen",
     "Mark Dodd"],
    ["David Vanole", "Jeff Duback", "David Brcic", "Victor Nogueira", "Jamie Swanner", "Winston DuBose", "Arnie Mausser",
     "Jim Gorsek", "P.J. Johns", "Ed Gettemeier", "Tim Harris", "Lou Cioffi", "Dragan Radovich", "Tony Meola",
     "Mark Dodd"])

# 1988 Men: #10 Brad Friedel replaced by Charles Arndt, left unchecked; rest unchanged.
_set_men_b2(1988,
    ["David Vanole", "Tony Meola", "Jeff Duback", "Winston DuBose", "Jim Gorsek", "Victor Nogueira", "P.J. Johns",
     "David Brcic", "Kasey Keller", "Charles Arndt", "Mark Dodd", "Tim Harris", "Jamie Swanner", "Arnie Mausser",
     "Dragan Radovich"],
    ["David Vanole", "Tony Meola", "Jeff Duback", "Winston DuBose", "Jim Gorsek", "Victor Nogueira", "P.J. Johns",
     "David Brcic", "Kasey Keller", "Brad Friedel", "Mark Dodd", "Tim Harris", "Jamie Swanner", "Arnie Mausser",
     "Dragan Radovich"])

# 1992 Men: #15 Joe Cannon replaced by Dusty Hudock, left unchecked; #1-#14 unchanged.
_set_men_b2(1992,
    ["Tony Meola", "Mark Dodd", "Kasey Keller", "Brad Friedel", "Ian Feuer", "Nicky Broujos", "Juergen Sommer",
     "Victor Nogueira", "Marcus Hahnemann", "Jeff Duback", "Jamie Swanner", "Pat Johnston", "Mark Simpson", "Kevin Hartman",
     "Dusty Hudock"],
    ["Tony Meola", "Mark Dodd", "Kasey Keller", "Brad Friedel", "Ian Feuer", "Nicky Broujos", "Juergen Sommer",
     "Victor Nogueira", "Marcus Hahnemann", "Jeff Duback", "Jamie Swanner", "Pat Johnston", "Mark Simpson", "Kevin Hartman",
     "Joe Cannon"])

# 1993 Women: #15 Rebecca Hornbacher replaced by Karen Romero (1993 Women Consider note), left unchecked; #1-#14 unchanged.
# Karen Romero removed from the 1993 Women Consider note.
_w1993b8 = ["Saskia Webber", "Mary Harvey", "Kim Wyant", "Amy Griffin", "Karen Richter", "Briana Scurry", "Jen Mead",
     "Shelley Finger", "Skye Eddy", "Erin Fahey", "Tracy Noonan", "Jen Grissinger", "Maja Hansen", "Janine Szpara",
     "Karen Romero"]
assert len(_w1993b8) == 15 and len(set(_w1993b8)) == 15
assert 1993 in won_hist, sorted(won_hist)
assert sorted(won_hist[1993]) in (sorted(_w1993b8[:-1] + ["Rebecca Hornbacher"]), sorted(_w1993b8)), won_hist[1993]
won_hist[1993] = list(_w1993b8)

# 2024 Men (Billy, Dec 23, 2026, t171u): "8 callender 9 freese 10 macmath 11 mccarthy 12 clark 13 frei
# 14 johnson 15 yarbrough ... clear all 15". Keep #1-#7 unchanged; #8 Drake Callender, #9 Matt Freese,
# #10 Zac MacMath, #11 John McCarthy, #12 Steve Clark, #13 Stefan Frei, #14 Sean Johnson, #15 William Yarbrough.
# Steve Clark and Sean Johnson (2024 Men Consider note) come in; Josh Cohen (was #11) and Gabriel Slonina
# (was #14) leave the list. All 15 cleared (15/15); 2024 Men Consider note removed. Supersedes the Batch 2
# 2024 Men override above.
_set_men_b2(2024,
    ['Matt Turner', 'Ethan Horvath', 'Brad Stuver', 'Joe Willis', 'Zack Steffen', 'Chris Brady', 'Roman Celentano',
     'Drake Callender', 'Matt Freese', 'Zac MacMath', 'John McCarthy', 'Steve Clark', 'Stefan Frei',
     'Sean Johnson', 'William Yarbrough'],
    ['Matt Turner', 'Ethan Horvath', 'Brad Stuver', 'Joe Willis', 'Zack Steffen', 'Chris Brady', 'Roman Celentano',
     'Zac MacMath', 'Drake Callender', 'Matt Freese', 'Josh Cohen', 'John McCarthy', 'William Yarbrough',
     'Gabriel Slonina', 'Stefan Frei'])

# 2010 Women (Billy, Dec 23, 2026, pt174u): "7 henderson 8 whitworth 9 luckenbill 10 cameron 11 betos 12 phillips
# 13 maron 14 r jones 15 spisak ... clear those 15". #1-#6 unchanged; #7 Valerie Henderson, #8 Allison Whitworth,
# #9 Kristin Luckenbill, #10 Brittany Cameron, #11 Michelle Betos (2010 Women Consider note), #12 Ashley Phillips,
# #13 Brett Maron, #14 Robyn Jones and #15 Kati Jo Spisak; Katie Fraine (was #15) drops off the list.
# All 15 cleared (15/15); 2010 Women Consider note removed. Supersedes the earlier 2010 Women steps above.
_w2010y53 = ["Hope Solo", "Nicole Barnhart", "Jillian Loyden", "Jenni Branam", "Alyssa Naeher", "Ashlyn Harris",
     "Valerie Henderson", "Allison Whitworth", "Kristin Luckenbill", "Brittany Cameron", "Michelle Betos",
     "Ashley Phillips", "Brett Maron", "Robyn Jones", "Kati Jo Spisak"]
assert len(_w2010y53) == 15 and len(set(_w2010y53)) == 15
assert 2010 in won_hist, sorted(won_hist)
_w2010prev = ["Hope Solo", "Nicole Barnhart", "Jillian Loyden", "Jenni Branam", "Alyssa Naeher", "Ashlyn Harris",
    "Allison Whitworth", "Brittany Cameron", "Valerie Henderson", "Ashley Phillips", "Kati Jo Spisak",
    "Kristin Luckenbill", "Brett Maron", "Robyn Jones", "Katie Fraine"]
assert sorted(won_hist[2010]) in (sorted(_w2010prev), sorted(_w2010y53)), won_hist[2010]
won_hist[2010] = list(_w2010y53)

# 1963 Men (Billy, Dec 23, 2026, via yearly bot): confirmed final Top 15. #1-#15 = Uwe Schwart, Helmut Michel,
# Hank Noga, Leroy Franks, Heinz Grett, Roger Curylo, Paul Freitag, Gary DeLong, Roger Rupp, Dan Bell,
# Victor Gerley, Sandy Feher, Joe Machnik, Walter Kopczuk, Ken Eklund. Roger Curylo, Roger Rupp, Dan Bell and
# Ken Eklund come in; Dave Robben (was #10), Timothy Tarpley (was #11), Frank Mangiola (was #14) and
# Kevin O'Connell (was #15) leave the list. All 15 cleared (15/15); 1963 Men Consider note
# ("Stephen Daar, Roger Curylo") removed.
# Revised by Billy (Dec 24, 2026): #1-#15 = Uwe Schwart, Helmut Michel, Hank Noga, Dave Robben, Leroy Franks,
# Don Malinowski, Heinz Grett, Roger Curylo, Paul Freitag, Gary DeLong, Roger Rupp, Dan Bell, Victor Gerley,
# Sandy Feher, Joe Machnik. Dave Robben (St. Louis Kutis) in at #4 and Don Malinowski (Harmarville Hurricanes)
# in at #6; Walter Kopczuk (was #14) and Ken Eklund (was #15) leave the list. All 15 stay cleared (15/15);
# no 1963 Men Consider note. Updated in place; also accepts the previous confirmed list as input.
_m1963_orig = ['Paul Freitag', 'Helmut Michel', 'Uwe Schwart', 'Hank Noga', 'Gary DeLong', 'Leroy Franks',
     'Victor Gerley', 'Heinz Grett', 'Sandy Feher', 'Dave Robben', 'Timothy Tarpley', 'Joe Machnik',
     'Walter Kopczuk', 'Frank Mangiola', "Kevin O'Connell"]
_m1963_v1 = ['Uwe Schwart', 'Helmut Michel', 'Hank Noga', 'Leroy Franks', 'Heinz Grett', 'Roger Curylo',
     'Paul Freitag', 'Gary DeLong', 'Roger Rupp', 'Dan Bell', 'Victor Gerley', 'Sandy Feher', 'Joe Machnik',
     'Walter Kopczuk', 'Ken Eklund']
_m1963_v2 = ['Uwe Schwart', 'Helmut Michel', 'Hank Noga', 'Dave Robben', 'Leroy Franks', 'Don Malinowski',
     'Heinz Grett', 'Roger Curylo', 'Paul Freitag', 'Gary DeLong', 'Roger Rupp', 'Dan Bell', 'Victor Gerley',
     'Sandy Feher', 'Joe Machnik']
assert len(_m1963_v2) == 15 and len(set(_m1963_v2)) == 15
_idx1963 = [i for i, r in enumerate(men) if r['year'] == 1963]
assert len(_idx1963) == 15 and _idx1963 == list(range(_idx1963[0], _idx1963[-1] + 1)), _idx1963
_cur1963 = [men[i]['name'] for i in sorted(_idx1963, key=lambda i: men[i]['rank'])]
assert _cur1963 in (_m1963_orig, _m1963_v1, _m1963_v2), _cur1963
by_year[1963] = [{'year': 1963, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1963_v2)]
men[_idx1963[0]:_idx1963[-1] + 1] = by_year[1963]

# Batch 9 of Billy's signed-off ranking updates (Dec 24, 2026, via yearly bot). Placed after every other men's/women's step.
# 1974 Men: #15 Winston DuBose replaced by Pete Mannos, left unchecked; #1-#14 unchanged. 5/15 stay cleared.
_set_men_b2(1974,
    ["Bob Rigby", "Mike Ivanow", "Mike Winter", "Alan Mayer", "Shep Messing", "Bill Nuttall", "Dave Jokerst",
     "Norm Wingert", "Mickey Cohen", "Arnie Mausser", "Bill Mishalow", "Bob Stetler", "Bruce Arena", "Jim May",
     "Pete Mannos"],
    ["Bob Rigby", "Mike Ivanow", "Mike Winter", "Alan Mayer", "Shep Messing", "Bill Nuttall", "Dave Jokerst",
     "Norm Wingert", "Mickey Cohen", "Arnie Mausser", "Bill Mishalow", "Bob Stetler", "Bruce Arena", "Jim May",
     "Winston DuBose"])

# 1990 Women: #15 Briana Scurry replaced by Sue Wall, left unchecked; #1-#14 unchanged. 14/15 stay cleared.
# Briana Scurry added to the 1990 Women Consider note (-> Lindsay Brecher, Jen Mead, Briana Scurry).
_w1990b9 = ["Mary Harvey", "Kim Maslin", "Amy Griffin", "Gretchen Zigante", "Janine Szpara", "Heather Taggart",
     "Kim Wyant", "Karen Richter", "Merridee Proost", "Karen Romero", "Wendy Logan", "Saskia Webber",
     "Andrea Rippe", "Kathy Carter", "Sue Wall"]
assert len(_w1990b9) == 15 and len(set(_w1990b9)) == 15
assert 1990 in won_hist, sorted(won_hist)
assert sorted(won_hist[1990]) in (sorted(_w1990b9[:-1] + ["Briana Scurry"]), sorted(_w1990b9)), won_hist[1990]
won_hist[1990] = list(_w1990b9)

# 1981 Women: Amy Ford (UCF) in at #5, right above Kelly O'Dell; #5-#14 slide down one; Janet Judge (was #15)
# drops off. Amy Ford cleared (10/15 cleared: the existing 9 plus Amy Ford).
_w1981b9 = ["Mary Lou Breen", "Marianne Johnson", "Joan Schockow", "Robyn Waltz", "Amy Ford", "Kelly O'Dell",
     "Cindy Hickel", "Barb Mahon", "Patti Cox", "Roxann Donatini", "Alex Smith", "Terry Perrault",
     "Estey Ticknor", "Melanie Moreau", "Grace Cucchissi"]
assert len(_w1981b9) == 15 and len(set(_w1981b9)) == 15
assert 1981 in won_hist, sorted(won_hist)
_w1981prev = ["Mary Lou Breen", "Marianne Johnson", "Joan Schockow", "Robyn Waltz", "Kelly O'Dell", "Cindy Hickel",
    "Barb Mahon", "Patti Cox", "Roxann Donatini", "Alex Smith", "Terry Perrault", "Estey Ticknor",
    "Melanie Moreau", "Grace Cucchissi", "Janet Judge"]
assert sorted(won_hist[1981]) in (sorted(_w1981prev), sorted(_w1981b9)), won_hist[1981]
won_hist[1981] = list(_w1981b9)

# 1980 Women: Julie Dunkel (Mary Washington) in at #2, right above Joan Schockow; Lori Farber Taylor (UCLA) in at #6,
# right above Molly Current; Janet Judge (was #14) and Nancy Choate (was #15) drop off. Both newcomers cleared
# (10/15 cleared: the existing 8 plus Julie Dunkel and Lori Farber Taylor). 1980 Women Consider note unchanged.
_w1980b9 = ["Lori Kats", "Julie Dunkel", "Joan Schockow", "Kelly O'Dell", "Mary Lou Breen", "Lori Farber Taylor",
     "Molly Current", "Kelly Tuller", "Robyn Waltz", "Sue Abkowitz", "Patti Cox", "Ann Diamond", "Alex Smith",
     "Roxann Donatini", "Priscilla Duffy"]
assert len(_w1980b9) == 15 and len(set(_w1980b9)) == 15
assert 1980 in won_hist, sorted(won_hist)
_w1980prev = ["Lori Kats", "Joan Schockow", "Kelly O'Dell", "Mary Lou Breen", "Molly Current", "Kelly Tuller",
    "Robyn Waltz", "Sue Abkowitz", "Patti Cox", "Ann Diamond", "Alex Smith", "Roxann Donatini", "Priscilla Duffy",
    "Janet Judge", "Nancy Choate"]
assert sorted(won_hist[1980]) in (sorted(_w1980prev), sorted(_w1980b9)), won_hist[1980]
won_hist[1980] = list(_w1980b9)

# 2026 Women (Billy, Dec 24, 2026, t178u): "2026 7 abby smith atkinson murphy bloomer morche tompkins wilhelm ivory
# miller". #1-#6 unchanged; #7 Abby Smith, #8 Katie Atkinson, #9 Casey Murphy, #10 Jordyn Bloomer, #11 Cosette Morche,
# #12 Jalen Tompkins, #13 Monica Wilhelm, #14 Laurel Ivory and #15 Cassie Miller; Shelby Hogan (was #13),
# Bridgette Skiba (was #14) and Samantha Murphy (was #15) drop off the list. Not cleared: the existing 11 stay cleared
# (11/15). Cosette Morche, Jalen Tompkins and Monica Wilhelm removed from the 2026 Women Consider note (-> Marisa Jordan).
# Note: the no-Excel rebuild reads data-block-real.txt, where 2026 comes from apply-2026-latest.py (latest monthly
# column); that file carries this list directly.
_w2026t178 = ["Mandy McGlynn", "Jane Campbell", "Claudia Dickey", "Angelina Anderson", "Phallon Tullis-Joyce",
     "Jordan Silkowitz", "Abby Smith", "Katie Atkinson", "Casey Murphy", "Jordyn Bloomer", "Cosette Morche",
     "Jalen Tompkins", "Monica Wilhelm", "Laurel Ivory", "Cassie Miller"]
_w2026prev = ["Mandy McGlynn", "Jane Campbell", "Claudia Dickey", "Angelina Anderson", "Phallon Tullis-Joyce",
     "Jordan Silkowitz", "Jordyn Bloomer", "Casey Murphy", "Katie Atkinson", "Abby Smith", "Laurel Ivory",
     "Cassie Miller", "Shelby Hogan", "Bridgette Skiba", "Samantha Murphy"]
assert len(_w2026t178) == 15 and len(set(_w2026t178)) == 15
assert 2026 in won_recent, sorted(won_recent)
won_recent[2026] = [(None, None, n) for n in _w2026t178]

# 1962 Men (Billy, Dec 24, 2026, confirmed via yearly bot): final Top 15. #1-#15 = Helmut Michel, Hank Noga,
# Uwe Schwart, Leroy Franks, Don Malinowski, Stephen Daar, Frank Borghi, Heinz Grett, Dan Bell, David Smoyer,
# Roger Rupp, Ted Breuer, Casey TerHaar, Frank Alameda, Roger Curylo. Don Malinowski, Stephen Daar, David Smoyer,
# Roger Rupp, Ted Breuer, Casey TerHaar and Frank Alameda come in (from the 1962 Men Consider note); Paul Freitag
# (was #1), Gary DeLong (was #7), Victor Gerley (was #9), Sandy Feher (was #10), Dave Robben (was #13),
# David Meyers (was #14) and Ken Eklund (was #15) leave the list. All 15 cleared (15/15); 1962 Men Consider note
# ("David Smoyer, Stephen Daar, Don Malinowski, Frank Alameda, Jerry Van Shyndel, Casey TerHaar, Ted Breuer") removed.
_m1962_prev = ['Paul Freitag', 'Helmut Michel', 'Hank Noga', 'Uwe Schwart', 'Leroy Franks', 'Frank Borghi',
     'Gary DeLong', 'Heinz Grett', 'Victor Gerley', 'Sandy Feher', 'Dan Bell', 'Roger Curylo', 'Dave Robben',
     'David Meyers', 'Ken Eklund']
_m1962_v1 = ['Helmut Michel', 'Hank Noga', 'Uwe Schwart', 'Leroy Franks', 'Don Malinowski', 'Stephen Daar',
     'Frank Borghi', 'Heinz Grett', 'Dan Bell', 'David Smoyer', 'Roger Rupp', 'Ted Breuer', 'Casey TerHaar',
     'Frank Alameda', 'Roger Curylo']
# Revised order by Billy (Dec 24, 2026, via yearly bot): #3 Don Malinowski, #4 Leroy Franks, #5 Uwe Schwart;
# #11 Ted Breuer, #12 Casey TerHaar, #13 Roger Rupp; #14 Roger Curylo, #15 Frank Alameda. Same 15 names,
# all 15 cleared (15/15), no 1962 Men Consider note. Updated in place; also accepts the first confirmed order.
_m1962_new = ['Helmut Michel', 'Hank Noga', 'Don Malinowski', 'Leroy Franks', 'Uwe Schwart', 'Stephen Daar',
     'Frank Borghi', 'Heinz Grett', 'Dan Bell', 'David Smoyer', 'Ted Breuer', 'Casey TerHaar', 'Roger Rupp',
     'Roger Curylo', 'Frank Alameda']
assert len(_m1962_new) == 15 and len(set(_m1962_new)) == 15
_idx1962 = [i for i, r in enumerate(men) if r['year'] == 1962]
assert len(_idx1962) == 15 and _idx1962 == list(range(_idx1962[0], _idx1962[-1] + 1)), _idx1962
_cur1962 = [men[i]['name'] for i in sorted(_idx1962, key=lambda i: men[i]['rank'])]
assert _cur1962 in (_m1962_prev, _m1962_v1, _m1962_new), _cur1962
by_year[1962] = [{'year': 1962, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1962_new)]
men[_idx1962[0]:_idx1962[-1] + 1] = by_year[1962]

# 1992 Men (Billy, Dec 24, 2026, t198u): "1 meola / keller / dodd / friedel / sommer / dougherty / feuer /
# nogueira; clear them". #1-#8 = Tony Meola, Kasey Keller, Mark Dodd, Brad Friedel, Juergen Sommer,
# Mark Dougherty, Ian Feuer, Victor Nogueira. Mark Dougherty (1992 Men Consider note) comes in at #6; the other
# keepers (Nicky Broujos, Marcus Hahnemann, Jeff Duback, Jamie Swanner, Pat Johnston, Mark Simpson, Kevin Hartman)
# fill #9-#15 in their existing relative order; Dusty Hudock (was #15) leaves the list. #1-#8 cleared (8/15);
# Mark Dougherty removed from the 1992 Men Consider note. Placed last for the men's lists (after the Dec 21
# 1992 Men override and the Batch 8 #15 Dusty Hudock swap); written to both by_year and the output list `men`.
_m1992t198 = ['Tony Meola', 'Kasey Keller', 'Mark Dodd', 'Brad Friedel', 'Juergen Sommer', 'Mark Dougherty',
     'Ian Feuer', 'Victor Nogueira', 'Nicky Broujos', 'Marcus Hahnemann', 'Jeff Duback', 'Jamie Swanner',
     'Pat Johnston', 'Mark Simpson', 'Kevin Hartman']
_m1992t198_prev = ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Ian Feuer', 'Nicky Broujos',
     'Juergen Sommer', 'Victor Nogueira', 'Marcus Hahnemann', 'Jeff Duback', 'Jamie Swanner', 'Pat Johnston',
     'Mark Simpson', 'Kevin Hartman', 'Dusty Hudock']
assert len(_m1992t198) == 15 and len(set(_m1992t198)) == 15
_idx1992t = [i for i, r in enumerate(men) if r['year'] == 1992]
assert len(_idx1992t) == 15 and _idx1992t == list(range(_idx1992t[0], _idx1992t[-1] + 1)), _idx1992t
_cur1992t = [men[i]['name'] for i in sorted(_idx1992t, key=lambda i: men[i]['rank'])]
assert _cur1992t in (_m1992t198_prev, _m1992t198), _cur1992t
by_year[1992] = [{'year': 1992, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1992t198)]
men[_idx1992t[0]:_idx1992t[-1] + 1] = by_year[1992]

# 1961 Men (Billy, Dec 24, 2026, confirmed via yearly bot): final Top 15. #1-#15 = Helmut Michel, Hank Noga,
# Don Malinowski, Leroy Franks, Juri Kulishenko, Bob Burkard, Frank Borghi, Uwe Schwart, Stephen Daar,
# Frank Alameda, Heinz Grett, Andre Houtkruyer, Norman Knoerlein, John Juenger, Coles Hough.
# Juri Kulishenko, Bob Burkard, Andre Houtkruyer, Norman Knoerlein, John Juenger and Coles Hough come in (from the
# 1961 Men Consider note); Paul Freitag (was #2), Gary DeLong (was #10), Jerry Van Shyndel (was #12),
# Victor Gerley (was #13), Dan Bell (was #14), Casey TerHaar (was #15) and Consider-listed Bill Mueller leave the
# list. All 15 cleared (15/15); 1961 Men Consider note ("Juri Kulishenko, John Juenger, Bill Mueller, Coles Hough,
# Bob Burkard, Andre Houtkruyer, Norman Knoerlein") removed. Written to both by_year and the output list men.
_m1961_prev = ['Hank Noga', 'Paul Freitag', 'Don Malinowski', 'Helmut Michel', 'Frank Borghi', 'Uwe Schwart',
     'Frank Alameda', 'Leroy Franks', 'Heinz Grett', 'Gary DeLong', 'Stephen Daar', 'Jerry Van Shyndel',
     'Victor Gerley', 'Dan Bell', 'Casey TerHaar']
_m1961_new = ['Helmut Michel', 'Hank Noga', 'Don Malinowski', 'Leroy Franks', 'Juri Kulishenko', 'Bob Burkard',
     'Frank Borghi', 'Uwe Schwart', 'Stephen Daar', 'Frank Alameda', 'Heinz Grett', 'Andre Houtkruyer',
     'Norman Knoerlein', 'John Juenger', 'Coles Hough']
assert len(_m1961_new) == 15 and len(set(_m1961_new)) == 15
_idx1961 = [i for i, r in enumerate(men) if r['year'] == 1961]
assert len(_idx1961) == 15 and _idx1961 == list(range(_idx1961[0], _idx1961[-1] + 1)), _idx1961
_cur1961 = [men[i]['name'] for i in sorted(_idx1961, key=lambda i: men[i]['rank'])]
assert _cur1961 in (_m1961_prev, _m1961_new), _cur1961
by_year[1961] = [{'year': 1961, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1961_new)]
men[_idx1961[0]:_idx1961[-1] + 1] = by_year[1961]

# Billy (Dec 24, 2026, t204u): 1993 Men "keller 3 / sommer / dodd", "clear them".
# #3-#5 = Kasey Keller, Juergen Sommer, Mark Dodd; #1-#2 Tony Meola, Brad Friedel unchanged; #6-#15 the remaining
# keepers in their existing relative order. Same 15 goalkeepers, reordered. #1-#5 cleared (5/15).
_m1993c_prev = ['Tony Meola', 'Brad Friedel', 'Mark Dodd', 'Kasey Keller', 'Juergen Sommer', 'Ian Feuer', 'Pat Johnston',
     'Victor Nogueira', 'Jamie Swanner', 'Mark Simpson', 'Jeff Duback', 'Tim Deck', 'Dusty Hudock', 'Joe Cannon',
     'Marcus Hahnemann']
_m1993c_new = ['Tony Meola', 'Brad Friedel', 'Kasey Keller', 'Juergen Sommer', 'Mark Dodd', 'Ian Feuer', 'Pat Johnston',
     'Victor Nogueira', 'Jamie Swanner', 'Mark Simpson', 'Jeff Duback', 'Tim Deck', 'Dusty Hudock', 'Joe Cannon',
     'Marcus Hahnemann']
assert len(_m1993c_new) == 15 and len(set(_m1993c_new)) == 15
_idx1993c = [i for i, r in enumerate(men) if r['year'] == 1993]
assert len(_idx1993c) == 15 and _idx1993c == list(range(_idx1993c[0], _idx1993c[-1] + 1)), _idx1993c
_cur1993c = [men[i]['name'] for i in sorted(_idx1993c, key=lambda i: men[i]['rank'])]
assert _cur1993c in (_m1993c_prev, _m1993c_new), _cur1993c
by_year[1993] = [{'year': 1993, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1993c_new)]
men[_idx1993c[0]:_idx1993c[-1] + 1] = by_year[1993]

# Billy (Dec 24, 2026, t205u): 1972 Men "1 winter / banach / ivanow / messing / jokerst / kern / mella /
# burnside / diccio / cohen / nuttall", "clear them".
# #1-#11 = Mike Winter, Orest Banach, Mike Ivanow, Shep Messing, Dave Jokerst, Cal Kern, Ron Mella, Steve Burnside,
# Tony DiCicco, Mickey Cohen, Bill Nuttall. Orest Banach, Cal Kern, Ron Mella, Steve Burnside and Tony DiCicco
# (1972 Men Consider note) come in; #12-#15 = the remaining keepers in their existing relative order: Bob Rigby,
# Alan Mayer, Arnie Mausser, Norm Wingert. Frank Tusinski (was #11), Bill Mishalow (was #12), Bruce Arena (was #13),
# Bob Stetler (was #14) and Chuck Zorumski (was #15) leave the list. #1-#11 cleared (11/15); the 1972 Men Consider
# note is removed (all five now on the list). Placed after the Dec 21 1972 Men override; written to both by_year
# and the output list `men`.
_m1972b_prev = ['Mike Winter', 'Mike Ivanow', 'Shep Messing', 'Dave Jokerst', 'Bob Rigby', 'Alan Mayer',
     'Bill Nuttall', 'Mickey Cohen', 'Arnie Mausser', 'Norm Wingert', 'Frank Tusinski', 'Bill Mishalow',
     'Bruce Arena', 'Bob Stetler', 'Chuck Zorumski']
_m1972b_new = ['Mike Winter', 'Orest Banach', 'Mike Ivanow', 'Shep Messing', 'Dave Jokerst', 'Cal Kern',
     'Ron Mella', 'Steve Burnside', 'Tony DiCicco', 'Mickey Cohen', 'Bill Nuttall', 'Bob Rigby',
     'Alan Mayer', 'Arnie Mausser', 'Norm Wingert']
# Billy (Dec 24, 2026, confirmed via yearly bot ask-uli32z): 1972 Men follow-up. Arnie Mausser (was #14) dropped,
# Norm Wingert (was #15) slides to #14, George Taratsides (Maryland) in at #15, not cleared. #1-#13 unchanged;
# #1-#12 cleared (12/15). 1972 Men Consider note: "Frank Tusinski, Jim May". Updated in place in this override.
_m1972b_t205 = list(_m1972b_new)
_m1972b_new = ['Mike Winter', 'Orest Banach', 'Mike Ivanow', 'Shep Messing', 'Dave Jokerst', 'Cal Kern',
     'Ron Mella', 'Steve Burnside', 'Tony DiCicco', 'Mickey Cohen', 'Bill Nuttall', 'Bob Rigby',
     'Alan Mayer', 'Norm Wingert', 'George Taratsides']
assert len(_m1972b_new) == 15 and len(set(_m1972b_new)) == 15
_idx1972b = [i for i, r in enumerate(men) if r['year'] == 1972]
assert len(_idx1972b) == 15 and _idx1972b == list(range(_idx1972b[0], _idx1972b[-1] + 1)), _idx1972b
_cur1972b = [men[i]['name'] for i in sorted(_idx1972b, key=lambda i: men[i]['rank'])]
assert _cur1972b in (_m1972b_prev, _m1972b_t205, _m1972b_new), _cur1972b
by_year[1972] = [{'year': 1972, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1972b_new)]
men[_idx1972b[0]:_idx1972b[-1] + 1] = by_year[1972]

# Billy (Dec 24, 2026, t212u): 1993 Women "put Karen Romero above erin fahey and below eddy ... and clear her".
# Karen Romero (was #15) moves up to #10, directly below Skye Eddy (#9) and directly above Erin Fahey; Erin Fahey
# (was #10) and everyone below slide down one: #11 Erin Fahey, #12 Tracy Noonan, #13 Jen Grissinger, #14 Maja Hansen,
# #15 Janine Szpara. Same 15 goalkeepers, reordered; nobody leaves the list. Karen Romero cleared (13/15 cleared;
# 1993 Women was 12/15). 1993 Women Consider note unchanged (Jennifer Renola). Supersedes the Batch 8 1993 Women
# override above; written to won_hist[1993], which builds the output list `women` below.
_w1993d_prev = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Briana Scurry',
     'Jen Mead', 'Shelley Finger', 'Skye Eddy', 'Erin Fahey', 'Tracy Noonan', 'Jen Grissinger', 'Maja Hansen',
     'Janine Szpara', 'Karen Romero']
_w1993d_new = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Briana Scurry',
     'Jen Mead', 'Shelley Finger', 'Skye Eddy', 'Karen Romero', 'Erin Fahey', 'Tracy Noonan', 'Jen Grissinger',
     'Maja Hansen', 'Janine Szpara']
# Updated in place (Dec 24, 2026, yearly bot ask-6bz4vp, signed off by Billy V via year.ast bot): 1993 Women
# "Put Janine Szpara above Maja Hansen and clear both": #14 Janine Szpara, #15 Maja Hansen; #1-#13 unchanged
# through Jen Grissinger. Same 15 goalkeepers, reordered. Both cleared (15/15 cleared; 1993 Women was 13/15).
# Duplicate "Jennifer Renola" removed from the 1993 Women Consider note (note removed).
_w1993d_romero = list(_w1993d_new)
_w1993d_new = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Briana Scurry',
     'Jen Mead', 'Shelley Finger', 'Skye Eddy', 'Karen Romero', 'Erin Fahey', 'Tracy Noonan', 'Jen Grissinger',
     'Janine Szpara', 'Maja Hansen']
assert len(_w1993d_new) == 15 and len(set(_w1993d_new)) == 15
assert 1993 in won_hist, sorted(won_hist)
assert won_hist[1993] in (_w1993d_prev, _w1993d_romero, _w1993d_new), won_hist[1993]
won_hist[1993] = list(_w1993d_new)

# Billy (Dec 24, 2026, t213u / t213s726): 1996 Women "drop mullinix, put Danielle Dion at the end. drop loveless,
# add Meredith Flaherty at the end. clear both of the newbies" (Billy confirmed this applies to 1996 Women).
# Siri Mullinix (was #11) and Cheryl Loveless (was #14) drop off; Jaime Pagliarulo (was #12) -> #11, Rebecca
# Hornbacher (was #13) -> #12, Melissa Moore (was #15) -> #13; Danielle Dion in at #14 and Meredith Flaherty in at
# #15, both cleared (15/15 cleared). 1996 Women Consider note remains absent. Supersedes the Batch 7 1996 Women
# override above; written to won_hist[1996], which builds the output list `women` below.
_w1996e_prev = ['Briana Scurry', 'Mary Harvey', 'Tracy Noonan', 'Saskia Webber', 'Janine Szpara', 'Jen Mead',
     'Shelley Finger', 'Kim Wyant', 'Erin Fahey', 'Jen Grissinger', 'Siri Mullinix', 'Jaime Pagliarulo',
     'Rebecca Hornbacher', 'Cheryl Loveless', 'Melissa Moore']
_w1996e_new = ['Briana Scurry', 'Mary Harvey', 'Tracy Noonan', 'Saskia Webber', 'Janine Szpara', 'Jen Mead',
     'Shelley Finger', 'Kim Wyant', 'Erin Fahey', 'Jen Grissinger', 'Jaime Pagliarulo', 'Rebecca Hornbacher',
     'Melissa Moore', 'Danielle Dion', 'Meredith Flaherty']
assert len(_w1996e_new) == 15 and len(set(_w1996e_new)) == 15
assert 1996 in won_hist, sorted(won_hist)
assert won_hist[1996] in (_w1996e_prev, _w1996e_new), won_hist[1996]
won_hist[1996] = list(_w1996e_new)

# Billy (Dec 24, 2026, t216u/t217u): 1988 Men "dubose, swanner, brcic, then nogueira then gorsek for 1988.
# clear them" and "mausser before brcic for 1988".
# #4-#9 = Winston DuBose, Jamie Swanner, Arnie Mausser, David Brcic, Victor Nogueira, Jim Gorsek; #1-#3 David Vanole,
# Tony Meola, Jeff Duback unchanged; #10-#15 = the remaining keepers in their existing relative order: P.J. Johns,
# Kasey Keller, Charles Arndt, Mark Dodd, Tim Harris, Dragan Radovich. Same 15 goalkeepers, reordered; none of the six
# came from the 1988 Men Consider note, which is unchanged. #1-#9 cleared (9/15). Placed after the Batch 8 1988 Men
# override; written to both by_year and the output list `men`.
_m1988c_prev = ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Jim Gorsek', 'Victor Nogueira',
     'P.J. Johns', 'David Brcic', 'Kasey Keller', 'Charles Arndt', 'Mark Dodd', 'Tim Harris',
     'Jamie Swanner', 'Arnie Mausser', 'Dragan Radovich']
_m1988c_new = ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Jamie Swanner', 'Arnie Mausser',
     'David Brcic', 'Victor Nogueira', 'Jim Gorsek', 'P.J. Johns', 'Kasey Keller', 'Charles Arndt',
     'Mark Dodd', 'Tim Harris', 'Dragan Radovich']
assert len(_m1988c_new) == 15 and len(set(_m1988c_new)) == 15
_idx1988c = [i for i, r in enumerate(men) if r['year'] == 1988]
assert len(_idx1988c) == 15 and _idx1988c == list(range(_idx1988c[0], _idx1988c[-1] + 1)), _idx1988c
_cur1988c = [men[i]['name'] for i in sorted(_idx1988c, key=lambda i: men[i]['rank'])]
assert _cur1988c in (_m1988c_prev, _m1988c_new), _cur1988c
by_year[1988] = [{'year': 1988, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1988c_new)]
men[_idx1988c[0]:_idx1988c[-1] + 1] = by_year[1988]

# yearly bot ask-6bz4vp (Dec 24, 2026, signed off by Billy V via year.ast bot): 1987 Women "Drop #15 Karen Richter
# and replace her at #15 with Melissa Gambrell (do not clear yet)". #1-#14 unchanged. Melissa Gambrell not cleared
# (14/15 cleared). 1987 Women Consider note remains absent. Written to won_hist[1987], which builds `women` below.
_w1987f_prev = ['Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Mary Harvey', 'Kim Maslin', 'Gretchen Zigante',
     'Tracee Whitley', 'Barb Wickstrand', 'Anne Sherow', 'Carla DeSantis', 'Linn Gassaway', 'Lindsay Brecher',
     'Noreen Paris', 'Jen Starr', 'Karen Richter']
_w1987f_new = ['Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Mary Harvey', 'Kim Maslin', 'Gretchen Zigante',
     'Tracee Whitley', 'Barb Wickstrand', 'Anne Sherow', 'Carla DeSantis', 'Linn Gassaway', 'Lindsay Brecher',
     'Noreen Paris', 'Jen Starr', 'Melissa Gambrell']
assert len(_w1987f_new) == 15 and len(set(_w1987f_new)) == 15
assert 1987 in won_hist, sorted(won_hist)
assert won_hist[1987] in (_w1987f_prev, _w1987f_new), won_hist[1987]
won_hist[1987] = list(_w1987f_new)

# yearly bot ask-6bz4vp (Dec 24, 2026, signed off by Billy V via year.ast bot): 1994 Women order from #8 down:
# #8 Karen Romero (cleared), #9 Erin Fahey (cleared), #10 Janine Szpara (cleared), #11 Maja Hansen (cleared),
# #12 Jill Gelfenbien (added, cleared), #13 Rebecca Hornbacher (cleared), #14 Jen Grissinger (cleared), #15 Melissa
# Carr (added, not cleared yet). #1-#7 unchanged. Melissa Moore (was #13) and Karen Richter (was #15) drop off.
# 14/15 cleared. 1994 Women Consider note remains absent. Written to won_hist[1994], which builds `women` below.
_w1994f_prev = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Tracy Noonan', 'Jen Mead',
     'Shelley Finger', 'Erin Fahey', 'Jen Grissinger', 'Janine Szpara', 'Maja Hansen', 'Rebecca Hornbacher',
     'Melissa Moore', 'Karen Romero', 'Karen Richter']
_w1994f_new = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Tracy Noonan', 'Jen Mead',
     'Shelley Finger', 'Karen Romero', 'Erin Fahey', 'Janine Szpara', 'Maja Hansen', 'Jill Gelfenbien',
     'Rebecca Hornbacher', 'Jen Grissinger', 'Melissa Carr']
assert len(_w1994f_new) == 15 and len(set(_w1994f_new)) == 15
assert 1994 in won_hist, sorted(won_hist)
assert won_hist[1994] in (_w1994f_prev, _w1994f_new), won_hist[1994]
won_hist[1994] = list(_w1994f_new)

# yearly bot ask-6bz4vp (Dec 24, 2026, signed off by Billy V via year.ast bot): 1986 Women "Put Noreen Paris at #13
# and Linn Gassaway at #14 and clear both". #1-#12 unchanged; Lori Kats (was #13) slides to #15, unchecked; Jen Starr
# (was #14) drops off. Linn Gassaway added. 14/15 cleared. 1986 Women Consider note remains absent. Written to
# won_hist[1986], which builds `women` below.
_w1986f_prev = ['Janine Szpara', 'Kim Wyant', 'Gretchen Zigante', 'Mary Harvey', 'Kim Maslin', 'Barb Wickstrand',
     'Carla DeSantis', 'Tracee Whitley', 'Amy Griffin', 'Kathleen O’Dell', 'Kathy Kostic', 'Joan Schockow',
     'Lori Kats', 'Jen Starr', 'Noreen Paris']
_w1986f_new = ['Janine Szpara', 'Kim Wyant', 'Gretchen Zigante', 'Mary Harvey', 'Kim Maslin', 'Barb Wickstrand',
     'Carla DeSantis', 'Tracee Whitley', 'Amy Griffin', 'Kathleen O’Dell', 'Kathy Kostic', 'Joan Schockow',
     'Noreen Paris', 'Linn Gassaway', 'Lori Kats']
assert len(_w1986f_new) == 15 and len(set(_w1986f_new)) == 15
assert 1986 in won_hist, sorted(won_hist)
assert won_hist[1986] in (_w1986f_prev, _w1986f_new), won_hist[1986]
won_hist[1986] = list(_w1986f_new)


# 1960 Men (Billy, Dec 24, 2026, confirmed via yearly bot): final Top 15. #1-#15 = Hank Noga, Vic Ottoboni,
# Don Malinowski, Juri Kulishenko, Helmut Michel, Bob Burkard, Frank Borghi, Leroy Franks, Stephen Daar,
# Frank Alameda, Heinz Grett, George Politz, Claude Finney, Bill Mueller, John Juenger.
# Vic Ottoboni, George Politz and Claude Finney come in (from the 1960 Men Consider note); Paul Freitag (was #5),
# Uwe Schwart (was #7), Gary DeLong (was #13) and Consider-listed Jerry Van Shyndel and Nick Wirth leave the list.
# All 15 cleared (15/15); 1960 Men Consider note ("George Politz, Claude Finney, Vic Ottoboni, Jerry Van Shyndel,
# Nick Wirth") removed. Written to both by_year and the output list men.
_m1960_prev = ['Hank Noga', 'Don Malinowski', 'Juri Kulishenko', 'Frank Borghi', 'Paul Freitag', 'Helmut Michel',
     'Uwe Schwart', 'Frank Alameda', 'Leroy Franks', 'Bob Burkard', 'Heinz Grett', 'Stephen Daar', 'Gary DeLong',
     'John Juenger', 'Bill Mueller']
_m1960_new = ['Hank Noga', 'Vic Ottoboni', 'Don Malinowski', 'Juri Kulishenko', 'Helmut Michel', 'Bob Burkard',
     'Frank Borghi', 'Leroy Franks', 'Stephen Daar', 'Frank Alameda', 'Heinz Grett', 'George Politz',
     'Claude Finney', 'Bill Mueller', 'John Juenger']
assert len(_m1960_new) == 15 and len(set(_m1960_new)) == 15
_idx1960 = [i for i, r in enumerate(men) if r['year'] == 1960]
assert len(_idx1960) == 15 and _idx1960 == list(range(_idx1960[0], _idx1960[-1] + 1)), _idx1960
_cur1960 = [men[i]['name'] for i in sorted(_idx1960, key=lambda i: men[i]['rank'])]
assert _cur1960 in (_m1960_prev, _m1960_new), _cur1960
by_year[1960] = [{'year': 1960, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1960_new)]
men[_idx1960[0]:_idx1960[-1] + 1] = by_year[1960]

# Billy (Dec 24, 2026, t218u): 1987 Men "nogueira 4 / mayer / gorsek / swanner / gettemeier / papaleo, clear them".
# #4-#9 = Victor Nogueira, Alan Mayer, Jim Gorsek, Jamie Swanner, Ed Gettemeier, Joe Papaleo; #1-#3 David Vanole,
# Jeff Duback, David Brcic unchanged. Alan Mayer and Joe Papaleo come in from the 1987 Men Consider note; the remaining
# keepers keep their existing relative order (#10-#15 Winston DuBose, Arnie Mausser, P.J. Johns, Tim Harris, Lou Cioffi,
# Dragan Radovich); Bob Willen (was #14) and Mark Dodd (was #15) drop off. #1-#9 cleared (9/15). Written to both
# by_year and the output list men.
_m1987t_prev = ['David Vanole', 'Jeff Duback', 'David Brcic', 'Victor Nogueira', 'Jamie Swanner', 'Winston DuBose',
     'Arnie Mausser', 'Jim Gorsek', 'P.J. Johns', 'Ed Gettemeier', 'Tim Harris', 'Lou Cioffi', 'Dragan Radovich',
     'Bob Willen', 'Mark Dodd']
_m1987t_new = ['David Vanole', 'Jeff Duback', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jim Gorsek',
     'Jamie Swanner', 'Ed Gettemeier', 'Joe Papaleo', 'Winston DuBose', 'Arnie Mausser', 'P.J. Johns', 'Tim Harris',
     'Lou Cioffi', 'Dragan Radovich']
assert len(_m1987t_new) == 15 and len(set(_m1987t_new)) == 15
_idx1987t = [i for i, r in enumerate(men) if r['year'] == 1987]
assert len(_idx1987t) == 15 and _idx1987t == list(range(_idx1987t[0], _idx1987t[-1] + 1)), _idx1987t
_cur1987t = [men[i]['name'] for i in sorted(_idx1987t, key=lambda i: men[i]['rank'])]
assert _cur1987t in (_m1987t_prev, _m1987t_new), _cur1987t
by_year[1987] = [{'year': 1987, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1987t_new)]
men[_idx1987t[0]:_idx1987t[-1] + 1] = by_year[1987]

# Billy (Dec 24, 2026, t219u): 1994 Men "dodd 5 / feuer / hahnemann, clear them".
# #5-#7 = Mark Dodd, Ian Feuer, Marcus Hahnemann; #1-#4 Tony Meola, Brad Friedel, Juergen Sommer, Kasey Keller unchanged.
# The remaining keepers keep their existing relative order (#8-#15 Mike Ammann (was #5), David Kramer, Joe Cannon,
# Jeff Duback, Kevin Hartman, Pat Johnston, Mark Simpson, Jamie Swanner); nobody drops off. #1-#7 cleared (7/15).
# 1994 Men Consider note unchanged. Written to both by_year and the output list men.
_m1994u_prev = ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mike Ammann', 'Mark Dodd', 'Ian Feuer',
     'Marcus Hahnemann', 'David Kramer', 'Joe Cannon', 'Jeff Duback', 'Kevin Hartman', 'Pat Johnston', 'Mark Simpson',
     'Jamie Swanner']
_m1994u_new = ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mark Dodd', 'Ian Feuer',
     'Marcus Hahnemann', 'Mike Ammann', 'David Kramer', 'Joe Cannon', 'Jeff Duback', 'Kevin Hartman', 'Pat Johnston',
     'Mark Simpson', 'Jamie Swanner']
assert len(_m1994u_new) == 15 and len(set(_m1994u_new)) == 15
_idx1994u = [i for i, r in enumerate(men) if r['year'] == 1994]
assert len(_idx1994u) == 15 and _idx1994u == list(range(_idx1994u[0], _idx1994u[-1] + 1)), _idx1994u
_cur1994u = [men[i]['name'] for i in sorted(_idx1994u, key=lambda i: men[i]['rank'])]
assert _cur1994u in (_m1994u_prev, _m1994u_new), _cur1994u
by_year[1994] = [{'year': 1994, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1994u_new)]
men[_idx1994u[0]:_idx1994u[-1] + 1] = by_year[1994]

# yearly bot ask-b2bdv7 (Dec 24, 2026, signed off by Billy V via year.ast bot): 1995 Men "Bump Jeff Causey from
# Consider to #14 and clear". Jeff Causey (1995 Men Consider note) in at #14; Bill Andracki (was #14) slides to #15;
# Chris Snitko (was #15) drops off. #1-#13 unchanged. Jeff Causey cleared (14/15 cleared; 1995 Men was 13/15).
# 1995 Men Consider note "Jeff Causey, Tom Liner, Paul Grafer" -> "Tom Liner, Paul Grafer". Placed after the t190u
# 1995 Men override; written to both by_year and the output list men.
_m1995y_prev = ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd', 'Mark Dougherty',
     'Marcus Hahnemann', 'Ian Feuer', 'Mark Simpson', 'Mike Ammann', 'Jeff Duback', 'Pat Johnston',
     'Justin Bryant', 'Bill Andracki', 'Chris Snitko']
_m1995y_new = ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd', 'Mark Dougherty',
     'Marcus Hahnemann', 'Ian Feuer', 'Mark Simpson', 'Mike Ammann', 'Jeff Duback', 'Pat Johnston',
     'Justin Bryant', 'Jeff Causey', 'Bill Andracki']
assert len(_m1995y_new) == 15 and len(set(_m1995y_new)) == 15
_idx1995y = [i for i, r in enumerate(men) if r['year'] == 1995]
assert len(_idx1995y) == 15 and _idx1995y == list(range(_idx1995y[0], _idx1995y[-1] + 1)), _idx1995y
_cur1995y = [men[i]['name'] for i in sorted(_idx1995y, key=lambda i: men[i]['rank'])]
assert _cur1995y in (_m1995y_prev, _m1995y_new), _cur1995y
by_year[1995] = [{'year': 1995, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1995y_new)]
men[_idx1995y[0]:_idx1995y[-1] + 1] = by_year[1995]

# yearly bot ask-b2bdv7 (Dec 24, 2026, signed off by Billy V via year.ast bot): 1984 Women "Bump #7 Mary Harvey to
# #6 (above Kathleen O'Dell) and clear". #6 Mary Harvey, #7 Kathleen O’Dell (was #6); #1-#5 and #8-#15 unchanged.
# Same 15 goalkeepers, reordered. Mary Harvey cleared (6/15 cleared; 1984 Women was 5/15). 1984 Women Consider note
# unchanged (Lori Kats, Lori Farber Taylor, Estey Ticknor). Written to won_hist[1984], which builds `women` below.
_w1984y_prev = ['Kim Wyant', 'Ruth Harker', 'Monica Hall', 'Gina Burrows', 'Tracee Whitley', 'Kathleen O’Dell',
     'Mary Harvey', 'Jeanne Paul', 'Robyn Waltz', 'Beth Huber', "Sue O'Hare", 'Gretchen Zigante',
     'Linda Hilberath', 'Lisa Frumhoff', 'Joan Schockow']
_w1984y_new = ['Kim Wyant', 'Ruth Harker', 'Monica Hall', 'Gina Burrows', 'Tracee Whitley', 'Mary Harvey',
     'Kathleen O’Dell', 'Jeanne Paul', 'Robyn Waltz', 'Beth Huber', "Sue O'Hare", 'Gretchen Zigante',
     'Linda Hilberath', 'Lisa Frumhoff', 'Joan Schockow']
assert len(_w1984y_new) == 15 and len(set(_w1984y_new)) == 15
assert 1984 in won_hist, sorted(won_hist)
assert won_hist[1984] in (_w1984y_prev, _w1984y_new), won_hist[1984]
won_hist[1984] = list(_w1984y_new)

# Billy (Dec 24, 2026, t221u): 1982 Men "4 mayer / rigby / gorsek / nogueira / radovich, clear them".
# #4-#8 = Alan Mayer, Bob Rigby, Jim Gorsek, Victor Nogueira, Dragan Radovich; #1-#3 Winston DuBose, David Brcic,
# Arnie Mausser unchanged. The remaining keepers keep their existing relative order (#9-#15 Shep Messing (was #7),
# Tad DeLorm, Lou Cioffi, Jim May, Paul Coffee, Bill Mishalow, P.J. Johns); all five were already listed, so nobody
# drops off. #1-#8 cleared (8/15; 1982 Men was 3/15). 1982 Men Consider note unchanged. Placed after the Dec 19
# t218u 1982 Men override; written to both by_year and the output list men.
_m1982v_prev = ['Winston DuBose', 'David Brcic', 'Arnie Mausser', 'Victor Nogueira', 'Bob Rigby', 'Alan Mayer',
     'Shep Messing', 'Jim Gorsek', 'Tad DeLorm', 'Dragan Radovich', 'Lou Cioffi', 'Jim May', 'Paul Coffee',
     'Bill Mishalow', 'P.J. Johns']
_m1982v_new = ['Winston DuBose', 'David Brcic', 'Arnie Mausser', 'Alan Mayer', 'Bob Rigby', 'Jim Gorsek',
     'Victor Nogueira', 'Dragan Radovich', 'Shep Messing', 'Tad DeLorm', 'Lou Cioffi', 'Jim May', 'Paul Coffee',
     'Bill Mishalow', 'P.J. Johns']
assert len(_m1982v_new) == 15 and len(set(_m1982v_new)) == 15
_idx1982v = [i for i, r in enumerate(men) if r['year'] == 1982]
assert len(_idx1982v) == 15 and _idx1982v == list(range(_idx1982v[0], _idx1982v[-1] + 1)), _idx1982v
_cur1982v = [men[i]['name'] for i in sorted(_idx1982v, key=lambda i: men[i]['rank'])]
assert _cur1982v in (_m1982v_prev, _m1982v_new), _cur1982v
by_year[1982] = [{'year': 1982, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1982v_new)]
men[_idx1982v[0]:_idx1982v[-1] + 1] = by_year[1982]

# Billy (Dec 24, 2026, t223u): 1985 Men "5 harris / swanner / mayer / noguiera / johns, clear them".
# #5-#9 = Tim Harris, Jamie Swanner, Alan Mayer, Victor Nogueira, P.J. Johns; #1-#4 Arnie Mausser, Winston DuBose,
# David Brcic, Jim Gorsek unchanged. The remaining keepers keep their existing relative order (#10-#15 Ed Gettemeier
# (was #8), Lou Cioffi, David Vanole, Jeff Duback, Dragan Radovich, Mark Dodd); all five were already listed, so nobody
# drops off. #1-#9 cleared (9/15; 1985 Men was 4/15). 1985 Men Consider note unchanged. Placed after the Dec 18 t80u
# 1985 Men REORDER; written to both by_year and the output list men.
_m1985w_prev = ['Arnie Mausser', 'Winston DuBose', 'David Brcic', 'Jim Gorsek', 'Tim Harris', 'Victor Nogueira',
     'Alan Mayer', 'Ed Gettemeier', 'P.J. Johns', 'Lou Cioffi', 'David Vanole', 'Jamie Swanner',
     'Jeff Duback', 'Dragan Radovich', 'Mark Dodd']
_m1985w_new = ['Arnie Mausser', 'Winston DuBose', 'David Brcic', 'Jim Gorsek', 'Tim Harris', 'Jamie Swanner',
     'Alan Mayer', 'Victor Nogueira', 'P.J. Johns', 'Ed Gettemeier', 'Lou Cioffi', 'David Vanole',
     'Jeff Duback', 'Dragan Radovich', 'Mark Dodd']
assert len(_m1985w_new) == 15 and len(set(_m1985w_new)) == 15
_idx1985w = [i for i, r in enumerate(men) if r['year'] == 1985]
assert len(_idx1985w) == 15 and _idx1985w == list(range(_idx1985w[0], _idx1985w[-1] + 1)), _idx1985w
_cur1985w = [men[i]['name'] for i in sorted(_idx1985w, key=lambda i: men[i]['rank'])]
assert _cur1985w in (_m1985w_prev, _m1985w_new), _cur1985w
by_year[1985] = [{'year': 1985, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1985w_new)]
men[_idx1985w[0]:_idx1985w[-1] + 1] = by_year[1985]

# Billy (Dec 24, 2026, confirmed via yearly bot ask-ee5rcr, revised via yearly bot ask-hdcgxx): final 1959 Men Top 15,
# all 15 cleared (15/15). #1-#15 = Vic Ottoboni, Hank Noga, Juri Kulishenko, Don Malinowski, Bob Burkard, Frank Borghi,
# Leroy Franks, Helmut Michel, Gino Gardassanich, John Santos, Agostino DiMaggio, Frank Alameda, Lawrence Forman,
# George Zanic, Tom Bagnoli. Revision (ask-hdcgxx): Stephen Daar dropped, Tom Bagnoli (Harvard) at #15.
# Cuts dropped: Heinz Grett, George Politz, Claude Finney, Fred Becker, Paul Freitag, Uwe Schwart, Stephen Daar.
# 1959 Men Consider note removed (closed at 15/15). Written to both by_year and the output list men.
_m1959f_prev = ['Hank Noga', 'Vic Ottoboni', 'Frank Borghi', 'Don Malinowski', 'Juri Kulishenko', 'Paul Freitag',
     'Helmut Michel', 'Bob Burkard', 'Uwe Schwart', 'Frank Alameda', 'Leroy Franks', 'Heinz Grett',
     'Stephen Daar', 'George Politz', 'Claude Finney']
_m1959f_new = ['Vic Ottoboni', 'Hank Noga', 'Juri Kulishenko', 'Don Malinowski', 'Bob Burkard', 'Frank Borghi',
     'Leroy Franks', 'Helmut Michel', 'Gino Gardassanich', 'John Santos', 'Agostino DiMaggio', 'Frank Alameda',
     'Lawrence Forman', 'George Zanic', 'Tom Bagnoli']
assert len(_m1959f_new) == 15 and len(set(_m1959f_new)) == 15
_idx1959f = [i for i, r in enumerate(men) if r['year'] == 1959]
assert len(_idx1959f) == 15 and _idx1959f == list(range(_idx1959f[0], _idx1959f[-1] + 1)), _idx1959f
_cur1959f = [men[i]['name'] for i in sorted(_idx1959f, key=lambda i: men[i]['rank'])]
assert _cur1959f in (_m1959f_prev, _m1959f_new), _cur1959f
by_year[1959] = [{'year': 1959, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1959f_new)]
men[_idx1959f[0]:_idx1959f[-1] + 1] = by_year[1959]

# Billy (Dec 24, 2026, confirmed via yearly bot): final 1958 Men Top 15, all 15 cleared (15/15).
# #1-#15 = Hank Noga, Bob Burkard, Vic Ottoboni, Juri Kulishenko, Frank Borghi, Don Malinowski, Helmut Michel,
# Svend Engedal, Gino Gardassanich, Leroy Franks, Richard Williams, Moe Morhardt, Fred Becker, William Dittman,
# George Rach. Dropped: Paul Freitag, Uwe Schwart, Heinz Grett, John Santos, Agostino DiMaggio, Frank Alameda.
# 1958 Men Consider note removed (closed at 15/15). Written to both by_year and the output list men.
_m1958f_prev = ['Hank Noga', 'Frank Borghi', 'Vic Ottoboni', 'Don Malinowski', 'Juri Kulishenko', 'Bob Burkard',
     'Helmut Michel', 'Paul Freitag', 'Gino Gardassanich', 'Frank Alameda', 'Uwe Schwart', 'Leroy Franks',
     'John Santos', 'Agostino DiMaggio', 'Heinz Grett']
_m1958f_new = ['Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Juri Kulishenko', 'Frank Borghi', 'Don Malinowski',
     'Helmut Michel', 'Svend Engedal', 'Gino Gardassanich', 'Leroy Franks', 'Richard Williams', 'Moe Morhardt',
     'Fred Becker', 'William Dittman', 'George Rach']
assert len(_m1958f_new) == 15 and len(set(_m1958f_new)) == 15
_idx1958f = [i for i, r in enumerate(men) if r['year'] == 1958]
assert len(_idx1958f) == 15 and _idx1958f == list(range(_idx1958f[0], _idx1958f[-1] + 1)), _idx1958f
_cur1958f = [men[i]['name'] for i in sorted(_idx1958f, key=lambda i: men[i]['rank'])]
# Billy (Dec 25, 2026, t388u/t391u/t393u): 1958 Men follow-up. "franks > jorge > williams > morhardt";
# "franks > engedal > michel > gard"; "that's good" (Franks and Engedal ahead of Borghi/Malinowski not taken).
# #1-#6 unchanged; #7 Leroy Franks (was #10), #8 Svend Engedal (was #8), #9 Helmut Michel (was #7),
# #10 Gino Gardassanich (was #9), #11 Orlando Jorge (added), #12 Richard Williams (was #11), #13 Moe Morhardt (was #12),
# #14 Fred Becker (was #13), #15 William Dittman (was #14). George Rach (was #15) moved to the 1958 Men Consider note.
# All 15 cleared (15/15). Updated in place in this override.
_m1958f_dec24 = list(_m1958f_new)
_m1958f_new = ['Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Juri Kulishenko', 'Frank Borghi', 'Don Malinowski',
     'Leroy Franks', 'Svend Engedal', 'Helmut Michel', 'Gino Gardassanich', 'Orlando Jorge', 'Richard Williams',
     'Moe Morhardt', 'Fred Becker', 'William Dittman']
assert len(_m1958f_new) == 15 and len(set(_m1958f_new)) == 15
assert _cur1958f in (_m1958f_prev, _m1958f_dec24, _m1958f_new), _cur1958f
by_year[1958] = [{'year': 1958, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1958f_new)]
men[_idx1958f[0]:_idx1958f[-1] + 1] = by_year[1958]

# Billy (Dec 24, 2026, t331u/t332u): 1993 Men "6 dougherty / feuer / broujos / andracki", "clear them";
# "put hudock/cannon/hahnemann in consider".
# #1-#5 Tony Meola, Brad Friedel, Kasey Keller, Juergen Sommer, Mark Dodd unchanged; #6-#9 = Mark Dougherty,
# Ian Feuer, Nicky Broujos, Bill Andracki (Dougherty, Broujos and Andracki from the 1993 Men Consider note);
# #10-#15 = the remaining keepers in their existing relative order: Pat Johnston, Victor Nogueira, Jamie Swanner,
# Mark Simpson, Jeff Duback, Tim Deck. Dropped from the Top 15: Dusty Hudock, Joe Cannon, Marcus Hahnemann
# (moved to the 1993 Men Consider note). #1-#9 cleared (9/15; 1993 Men was 5/15).
# Written to both by_year and the output list men.
_m1993e_prev = ['Tony Meola', 'Brad Friedel', 'Kasey Keller', 'Juergen Sommer', 'Mark Dodd', 'Ian Feuer', 'Pat Johnston',
     'Victor Nogueira', 'Jamie Swanner', 'Mark Simpson', 'Jeff Duback', 'Tim Deck', 'Dusty Hudock', 'Joe Cannon',
     'Marcus Hahnemann']
_m1993e_new = ['Tony Meola', 'Brad Friedel', 'Kasey Keller', 'Juergen Sommer', 'Mark Dodd', 'Mark Dougherty', 'Ian Feuer',
     'Nicky Broujos', 'Bill Andracki', 'Pat Johnston', 'Victor Nogueira', 'Jamie Swanner', 'Mark Simpson', 'Jeff Duback',
     'Tim Deck']
assert len(_m1993e_new) == 15 and len(set(_m1993e_new)) == 15
_idx1993e = [i for i, r in enumerate(men) if r['year'] == 1993]
assert len(_idx1993e) == 15 and _idx1993e == list(range(_idx1993e[0], _idx1993e[-1] + 1)), _idx1993e
_cur1993e = [men[i]['name'] for i in sorted(_idx1993e, key=lambda i: men[i]['rank'])]
assert _cur1993e in (_m1993e_prev, _m1993e_new), _cur1993e
by_year[1993] = [{'year': 1993, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1993e_new)]
men[_idx1993e[0]:_idx1993e[-1] + 1] = by_year[1993]

# Billy (Dec 25, 2026, t347u): final 1957 Men Top 15, all 15 cleared (15/15).
# #1-#15 = Bob Burkard, Svend Engedal, Leroy Franks, Hank Noga, Frank Borghi, Don Malinowski, Juri Kulishenko,
# Vic Ottoboni, Gino Gardassanich, Helmut Michel, Michael Easterling, Robert Roznowski, Richard Williams,
# Gordon Lang, Abel Leger. Dropped: Paul Freitag, Uwe Schwart, Moe Morhardt, Frank Alameda.
# 1957 Men Consider note removed (closed at 15/15). Written to both by_year and the output list men.
_m1957f_prev = ['Bob Burkard', 'Svend Engedal', 'Frank Borghi', 'Hank Noga', 'Vic Ottoboni', 'Don Malinowski',
     'Juri Kulishenko', 'Gino Gardassanich', 'Helmut Michel', 'Frank Alameda', 'Paul Freitag', 'Uwe Schwart',
     'Leroy Franks', 'Richard Williams', 'Moe Morhardt']
_m1957f_new = ['Bob Burkard', 'Svend Engedal', 'Leroy Franks', 'Hank Noga', 'Frank Borghi', 'Don Malinowski',
     'Juri Kulishenko', 'Vic Ottoboni', 'Gino Gardassanich', 'Helmut Michel', 'Michael Easterling', 'Robert Roznowski',
     'Richard Williams', 'Gordon Lang', 'Abel Leger']
assert len(_m1957f_new) == 15 and len(set(_m1957f_new)) == 15
_idx1957f = [i for i, r in enumerate(men) if r['year'] == 1957]
assert len(_idx1957f) == 15 and _idx1957f == list(range(_idx1957f[0], _idx1957f[-1] + 1)), _idx1957f
_cur1957f = [men[i]['name'] for i in sorted(_idx1957f, key=lambda i: men[i]['rank'])]
# Billy (Dec 25, 2026, t383u/t385u/t390u/t392u): 1957 Men follow-up. Orlando Jorge confirmed active through 1958 and
# placed ahead of Kulishenko, Ottoboni, Gardassanich ("jorge over them all ya", "correct order") and right behind
# Noga, Borghi, Malinowski ("that's good").
# #1-#6 unchanged; #7 Orlando Jorge (added), #8 Juri Kulishenko (was #7), #9 Vic Ottoboni (was #8),
# #10 Gino Gardassanich (was #9), #11 Helmut Michel (was #10), #12 Michael Easterling (was #11),
# #13 Robert Roznowski (was #12), #14 Richard Williams (was #13), #15 Gordon Lang (was #14).
# Abel Leger (was #15) moved to the 1957 Men Consider note. All 15 cleared (15/15). Updated in place in this override.
_m1957f_dec25a = list(_m1957f_new)
_m1957f_new = ['Bob Burkard', 'Svend Engedal', 'Leroy Franks', 'Hank Noga', 'Frank Borghi', 'Don Malinowski',
     'Orlando Jorge', 'Juri Kulishenko', 'Vic Ottoboni', 'Gino Gardassanich', 'Helmut Michel', 'Michael Easterling',
     'Robert Roznowski', 'Richard Williams', 'Gordon Lang']
assert len(_m1957f_new) == 15 and len(set(_m1957f_new)) == 15
assert _cur1957f in (_m1957f_prev, _m1957f_dec25a, _m1957f_new), _cur1957f
by_year[1957] = [{'year': 1957, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1957f_new)]
men[_idx1957f[0]:_idx1957f[-1] + 1] = by_year[1957]

# Billy (Dec 25, 2026, t369u/t371u): final 1956 Men Top 15, all 15 cleared (15/15).
# #1-#15 = Frank Borghi, Hank Noga, Bob Burkard, Svend Engedal, Don Malinowski, Orlando Jorge, Bob Yingling,
# Juri Kulishenko, Helmut Michel, Gino Gardassanich, Vic Ottoboni, Ronald Coder, Michael Easterling, Leroy Franks,
# Dave Whitney. Dropped: Cecil Moore, Frank Alameda, Uwe Schwart. Consider keepers Ted Bondi, Robert Roznowski and
# Richard Williams not added. 1956 Men Consider note removed (closed at 15/15).
# Note: the no-Excel rebuild reads data-block-real.txt, which carries this list directly.
_m1956f_prev = ['Frank Borghi', 'Hank Noga', 'Vic Ottoboni', 'Bob Burkard', 'Svend Engedal', 'Don Malinowski',
     'Cecil Moore', 'Juri Kulishenko', 'Gino Gardassanich', 'Orlando ' + 'Jones', 'Helmut Michel', 'Bob Yingling',
     'Frank Alameda', 'Michael Easterling', 'Uwe Schwart']
_m1956f_new = ['Frank Borghi', 'Hank Noga', 'Bob Burkard', 'Svend Engedal', 'Don Malinowski', 'Orlando Jorge',
     'Bob Yingling', 'Juri Kulishenko', 'Helmut Michel', 'Gino Gardassanich', 'Vic Ottoboni', 'Ronald Coder',
     'Michael Easterling', 'Leroy Franks', 'Dave Whitney']
assert len(_m1956f_new) == 15 and len(set(_m1956f_new)) == 15
_idx1956f = [i for i, r in enumerate(men) if r['year'] == 1956]
assert len(_idx1956f) == 15 and _idx1956f == list(range(_idx1956f[0], _idx1956f[-1] + 1)), _idx1956f
_cur1956f = [men[i]['name'] for i in sorted(_idx1956f, key=lambda i: men[i]['rank'])]
assert _cur1956f in (_m1956f_prev, _m1956f_new), _cur1956f
by_year[1956] = [{'year': 1956, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1956f_new)]
men[_idx1956f[0]:_idx1956f[-1] + 1] = by_year[1956]

# Billy (Dec 25, 2026, t376u/t380u/t381u): 1989 Men "6 mausser / dougherty / harris / johnston / cioffi / keller / nistl",
# "clear through harris"; displaced keepers go into the 1989 Men Consider note, not dropped outright.
# #1-#5 Tony Meola, David Vanole, Jeff Duback, Winston DuBose, Victor Nogueira unchanged; #6-#8 = Arnie Mausser,
# Mark Dougherty, Tim Harris (all three from the 1989 Men Consider note); #9-#12 = Pat Johnston, Lou Cioffi,
# Kasey Keller, Anton Nistl (Lou Cioffi from the 1989 Men Consider note); #13-#15 = Scott Manning, Jamie Swanner,
# P.J. Johns (remaining keepers in their existing relative order). Displaced from the Top 15: David Brcic, Mark Dodd,
# Juergen Sommer, Dragan Radovich (moved to the 1989 Men Consider note). #1-#8 cleared (8/15; 1989 Men was 5/15).
# Note: the no-Excel rebuild reads data-block-real.txt, which carries this list directly.
# Written to both by_year and the output list men.
_m1989g_prev = ['Tony Meola', 'David Vanole', 'Jeff Duback', 'Winston DuBose', 'Victor Nogueira', 'Scott Manning',
     'Jamie Swanner', 'P.J. Johns', 'David Brcic', 'Mark Dodd', 'Kasey Keller', 'Anton Nistl', 'Juergen Sommer',
     'Pat Johnston', 'Dragan Radovich']
_m1989g_new = ['Tony Meola', 'David Vanole', 'Jeff Duback', 'Winston DuBose', 'Victor Nogueira', 'Arnie Mausser',
     'Mark Dougherty', 'Tim Harris', 'Pat Johnston', 'Lou Cioffi', 'Kasey Keller', 'Anton Nistl', 'Scott Manning',
     'Jamie Swanner', 'P.J. Johns']
assert len(_m1989g_new) == 15 and len(set(_m1989g_new)) == 15
_idx1989g = [i for i, r in enumerate(men) if r['year'] == 1989]
assert len(_idx1989g) == 15 and _idx1989g == list(range(_idx1989g[0], _idx1989g[-1] + 1)), _idx1989g
_cur1989g = [men[i]['name'] for i in sorted(_idx1989g, key=lambda i: men[i]['rank'])]
assert _cur1989g in (_m1989g_prev, _m1989g_new), _cur1989g
by_year[1989] = [{'year': 1989, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1989g_new)]
men[_idx1989g[0]:_idx1989g[-1] + 1] = by_year[1989]

# Billy (Dec 25, 2026, t397u): 2004 Men "5 cannon / walker / busch / hartman / reis / rimando / meola / oshoniyi /
# perkins / garlick / conway", "clear those 15". #1-#4 Brad Friedel, Kasey Keller, Tim Howard, Marcus Hahnemann unchanged;
# #5 Joe Cannon, #6 Jonny Walker (was #15), #7 Jon Busch (was #6), #8 Kevin Hartman (was #9), #9 Matt Reis (was #7),
# #10 Nick Rimando (was #8), #11 Tony Meola, #12 Bo Oshoniyi (was #14), #13 Troy Perkins (added), #14 Scott Garlick (was #13),
# #15 Jon Conway (added). Displaced from the Top 15: Brad Guzan (was #10), Zach Thornton (was #12) (moved to the 2004 Men
# Consider note). All 15 cleared (15/15). Written to both by_year and the output list men.
_m2004h_prev = ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Marcus Hahnemann', 'Joe Cannon', 'Jon Busch',
     'Matt Reis', 'Nick Rimando', 'Kevin Hartman', 'Brad Guzan', 'Tony Meola', 'Zach Thornton', 'Scott Garlick',
     'Bo Oshoniyi', 'Jonny Walker']
_m2004h_new = ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Marcus Hahnemann', 'Joe Cannon', 'Jonny Walker',
     'Jon Busch', 'Kevin Hartman', 'Matt Reis', 'Nick Rimando', 'Tony Meola', 'Bo Oshoniyi', 'Troy Perkins',
     'Scott Garlick', 'Jon Conway']
assert len(_m2004h_new) == 15 and len(set(_m2004h_new)) == 15
_idx2004h = [i for i, r in enumerate(men) if r['year'] == 2004]
assert len(_idx2004h) == 15 and _idx2004h == list(range(_idx2004h[0], _idx2004h[-1] + 1)), _idx2004h
_cur2004h = [men[i]['name'] for i in sorted(_idx2004h, key=lambda i: men[i]['rank'])]
assert _cur2004h in (_m2004h_prev, _m2004h_new), _cur2004h
by_year[2004] = [{'year': 2004, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2004h_new)]
men[_idx2004h[0]:_idx2004h[-1] + 1] = by_year[2004]

# Billy (Dec 25, 2026, t400u): 1976 Men "5 duchateau / jokerst / mishalow / nuttall / ivanow / wingert / allison /
# stetler / cohen / kuykendall / jim may", "clear them". #1-#4 Arnie Mausser, Alan Mayer, Shep Messing, Bob Rigby unchanged;
# #5 Gene DuChateau (was #12), #6 Dave Jokerst (was #5), #7 Bill Mishalow (was #9), #8 Bill Nuttall (added),
# #9 Mike Ivanow (was #6), #10 Norm Wingert (added), #11 Gary Allison (was #14), #12 Bob Stetler (was #7),
# #13 Mickey Cohen (was #10), #14 Kurt Kuykendall (was #13), #15 Jim May (was #8).
# Displaced from the Top 15: Winston DuBose (was #11), Peter Arnautoff (was #15) (moved to the 1976 Men Consider note).
# All 15 cleared (15/15). Written to both by_year and the output list men.
_m1976j_prev = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst', 'Mike Ivanow',
     'Bob Stetler', 'Jim May', 'Bill Mishalow', 'Mickey Cohen', 'Winston DuBose', 'Gene DuChateau',
     'Kurt Kuykendall', 'Gary Allison', 'Peter Arnautoff']
_m1976j_new = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Gene DuChateau', 'Dave Jokerst',
     'Bill Mishalow', 'Bill Nuttall', 'Mike Ivanow', 'Norm Wingert', 'Gary Allison', 'Bob Stetler',
     'Mickey Cohen', 'Kurt Kuykendall', 'Jim May']
assert len(_m1976j_new) == 15 and len(set(_m1976j_new)) == 15
_idx1976j = [i for i, r in enumerate(men) if r['year'] == 1976]
assert len(_idx1976j) == 15 and _idx1976j == list(range(_idx1976j[0], _idx1976j[-1] + 1)), _idx1976j
_cur1976j = [men[i]['name'] for i in sorted(_idx1976j, key=lambda i: men[i]['rank'])]
assert _cur1976j in (_m1976j_prev, _m1976j_new), _cur1976j
by_year[1976] = [{'year': 1976, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1976j_new)]
men[_idx1976j[0]:_idx1976j[-1] + 1] = by_year[1976]

# Billy (Dec 25, 2026, t384u/t387u/t395u/t396u/t398u/t399u/t408u/t409u/t410u): final 1955 Men Top 15, all 15 cleared (15/15).
# #1 Don Malinowski, #2 Frank Borghi, #3 Svend Engedal (was #6), #4 Bob Burkard, #5 Bob Yingling (was #12), #6 Hank Noga (was #3),
# #7 Orlando Jorge (was #11), #8 Gino Gardassanich, #9 Helmut Michel (was #13), #10 Louis Scott (added; t414u "scott > bondi"),
# #11 Ted Bondi (was #9), #12 James Davins (added), #13 David Burger (added), #14 Joseph Szymanski (added),
# #15 James Montgomery (added).
# Vic Ottoboni (was #5), Michael Easterling (was #15) and Frank Alameda (was #14) moved to the 1955 Men Consider note;
# Cecil Moore (was #7) and Juri Kulishenko (was #10) left the Top 15; Reece Livingston (added, then moved out) is in Consider.
# Consider = Vic Ottoboni, Reece Livingston, Michael Easterling, Dave Whitney, Frank Alameda.
# Written to both by_year and the output list men.
_m1955k_prev = ['Don Malinowski', 'Frank Borghi', 'Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Svend Engedal',
     'Cecil Moore', 'Gino Gardassanich', 'Ted Bondi', 'Juri Kulishenko', 'Orlando Jorge', 'Bob Yingling',
     'Helmut Michel', 'Frank Alameda', 'Michael Easterling']
_m1955k_new = ['Don Malinowski', 'Frank Borghi', 'Svend Engedal', 'Bob Burkard', 'Bob Yingling', 'Hank Noga',
     'Orlando Jorge', 'Gino Gardassanich', 'Helmut Michel', 'Louis Scott', 'Ted Bondi', 'James Davins',
     'David Burger', 'Joseph Szymanski', 'James Montgomery']
assert len(_m1955k_new) == 15 and len(set(_m1955k_new)) == 15
_idx1955k = [i for i, r in enumerate(men) if r['year'] == 1955]
assert len(_idx1955k) == 15 and _idx1955k == list(range(_idx1955k[0], _idx1955k[-1] + 1)), _idx1955k
_cur1955k = [men[i]['name'] for i in sorted(_idx1955k, key=lambda i: men[i]['rank'])]
assert _cur1955k in (_m1955k_prev, _m1955k_new), _cur1955k
by_year[1955] = [{'year': 1955, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1955k_new)]
men[_idx1955k[0]:_idx1955k[-1] + 1] = by_year[1955]

# Billy (Dec 25, 2026, t415u-t429u): final 1954 Men Top 15, all 15 cleared (15/15).
# #1 Don Malinowski, #2 Frank Borghi, #3 Bob Burkard, #4 Mike McGrail (was #12), #5 Gino Gardassanich,
# #6 Bob Yingling (was #13), #7 Louis Scott (was #8), #8 Orlando Jorge (was #14), #9 Hank Noga (was #4),
# #10 Bruce Newell (added), #11 Juri Kulishenko, #12 Cecil Moore (was #9), #13 Will Ferguson (added),
# #14 Joseph Szymanski (added), #15 Kenneth Woods (added).
# Dropped: Vic Ottoboni (was #6), Svend Engedal (was #7), Ted Bondi (was #10), Helmut Michel (was #15; not yet
# US-eligible). 1954 Men Consider note = Richard Stuebben, Vic Ottoboni. Written to both by_year and the output list men.
_m1954k_prev = ['Don Malinowski', 'Frank Borghi', 'Bob Burkard', 'Hank Noga', 'Gino Gardassanich', 'Vic Ottoboni',
     'Svend Engedal', 'Louis Scott', 'Cecil Moore', 'Ted Bondi', 'Juri Kulishenko', 'Mike McGrail',
     'Bob Yingling', 'Orlando Jorge', 'Helmut Michel']
_m1954k_new = ['Don Malinowski', 'Frank Borghi', 'Bob Burkard', 'Mike McGrail', 'Gino Gardassanich', 'Bob Yingling',
     'Louis Scott', 'Orlando Jorge', 'Hank Noga', 'Bruce Newell', 'Juri Kulishenko', 'Cecil Moore',
     'Will Ferguson', 'Joseph Szymanski', 'Kenneth Woods']
assert len(_m1954k_new) == 15 and len(set(_m1954k_new)) == 15
_idx1954k = [i for i, r in enumerate(men) if r['year'] == 1954]
assert len(_idx1954k) == 15 and _idx1954k == list(range(_idx1954k[0], _idx1954k[-1] + 1)), _idx1954k
_cur1954k = [men[i]['name'] for i in sorted(_idx1954k, key=lambda i: men[i]['rank'])]
assert _cur1954k in (_m1954k_prev, _m1954k_new), _cur1954k
by_year[1954] = [{'year': 1954, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1954k_new)]
men[_idx1954k[0]:_idx1954k[-1] + 1] = by_year[1954]

# Billy (Dec 25, 2026, t420u/t430u): 1955 Men follow-up. Helmut Michel (was #9) removed from 1955 Men (not yet
# US-eligible; moved to Chicago in 1954). #10-#15 Louis Scott, Ted Bondi, James Davins, David Burger,
# Joseph Szymanski, James Montgomery slide up to #9-#14; Reece Livingston (1955 Men Consider note; Towson,
# 1955 NSCAA HM) comes in at #15. t430u: "let's drop ottoboni from 1955." / "livingston > easterling > whitney".
# Vic Ottoboni dropped from the 1955 Men Consider note; Consider = Michael Easterling, Dave Whitney, Frank Alameda.
# All 15 cleared (15/15). Written to both by_year and the output list men.
_m1955l_prev = ['Don Malinowski', 'Frank Borghi', 'Svend Engedal', 'Bob Burkard', 'Bob Yingling', 'Hank Noga',
     'Orlando Jorge', 'Gino Gardassanich', 'Helmut Michel', 'Louis Scott', 'Ted Bondi', 'James Davins',
     'David Burger', 'Joseph Szymanski', 'James Montgomery']
_m1955l_new = ['Don Malinowski', 'Frank Borghi', 'Svend Engedal', 'Bob Burkard', 'Bob Yingling', 'Hank Noga',
     'Orlando Jorge', 'Gino Gardassanich', 'Louis Scott', 'Ted Bondi', 'James Davins', 'David Burger',
     'Joseph Szymanski', 'James Montgomery', 'Reece Livingston']
assert len(_m1955l_new) == 15 and len(set(_m1955l_new)) == 15
_idx1955l = [i for i, r in enumerate(men) if r['year'] == 1955]
assert len(_idx1955l) == 15 and _idx1955l == list(range(_idx1955l[0], _idx1955l[-1] + 1)), _idx1955l
_cur1955l = [men[i]['name'] for i in sorted(_idx1955l, key=lambda i: men[i]['rank'])]
assert _cur1955l in (_m1955l_prev, _m1955l_new), _cur1955l
by_year[1955] = [{'year': 1955, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1955l_new)]
men[_idx1955l[0]:_idx1955l[-1] + 1] = by_year[1955]

# Billy (Dec 25, 2026, t420u/t431u): 1956 Men follow-up. Helmut Michel (was #9) removed from 1956 Men (not yet
# US-eligible; moved to Chicago in 1954). #10-#15 Gino Gardassanich, Vic Ottoboni, Ronald Coder,
# Michael Easterling, Leroy Franks, Dave Whitney slide up to #9-#14; Tom D'Armi (East Stroudsburg,
# 1956 NSCAA HM) comes in at #15. t431u: "ya correct order". 1956 Men Consider note = Ed Adams, Ed Long,
# Reece Livingston (was empty). All 15 cleared (15/15). Written to both by_year and the output list men.
_m1956l_prev = ['Frank Borghi', 'Hank Noga', 'Bob Burkard', 'Svend Engedal', 'Don Malinowski', 'Orlando Jorge',
     'Bob Yingling', 'Juri Kulishenko', 'Helmut Michel', 'Gino Gardassanich', 'Vic Ottoboni', 'Ronald Coder',
     'Michael Easterling', 'Leroy Franks', 'Dave Whitney']
_m1956l_new = ['Frank Borghi', 'Hank Noga', 'Bob Burkard', 'Svend Engedal', 'Don Malinowski', 'Orlando Jorge',
     'Bob Yingling', 'Juri Kulishenko', 'Gino Gardassanich', 'Vic Ottoboni', 'Ronald Coder', 'Michael Easterling',
     'Leroy Franks', 'Dave Whitney', "Tom D'Armi"]
assert len(_m1956l_new) == 15 and len(set(_m1956l_new)) == 15
_idx1956l = [i for i, r in enumerate(men) if r['year'] == 1956]
assert len(_idx1956l) == 15 and _idx1956l == list(range(_idx1956l[0], _idx1956l[-1] + 1)), _idx1956l
_cur1956l = [men[i]['name'] for i in sorted(_idx1956l, key=lambda i: men[i]['rank'])]
assert _cur1956l in (_m1956l_prev, _m1956l_new), _cur1956l
by_year[1956] = [{'year': 1956, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1956l_new)]
men[_idx1956l[0]:_idx1956l[-1] + 1] = by_year[1956]

# Billy (Dec 25, 2026, t420u/t432u): 1957 Men follow-up. Helmut Michel (was #11) removed from 1957 Men (not yet
# US-eligible; moved to Chicago in 1954). #12-#15 Michael Easterling, Robert Roznowski, Richard Williams,
# Gordon Lang slide up to #11-#14; Abel Leger (1957 Men Consider note; Rensselaer, 1957 NSCAA HM) comes in
# at #15. t432u: "leger is fine". 1957 Men Consider note cleared (was Abel Leger). All 15 cleared (15/15).
# Written to both by_year and the output list men.
_m1957l_prev = ['Bob Burkard', 'Svend Engedal', 'Leroy Franks', 'Hank Noga', 'Frank Borghi', 'Don Malinowski',
     'Orlando Jorge', 'Juri Kulishenko', 'Vic Ottoboni', 'Gino Gardassanich', 'Helmut Michel', 'Michael Easterling',
     'Robert Roznowski', 'Richard Williams', 'Gordon Lang']
_m1957l_new = ['Bob Burkard', 'Svend Engedal', 'Leroy Franks', 'Hank Noga', 'Frank Borghi', 'Don Malinowski',
     'Orlando Jorge', 'Juri Kulishenko', 'Vic Ottoboni', 'Gino Gardassanich', 'Michael Easterling', 'Robert Roznowski',
     'Richard Williams', 'Gordon Lang', 'Abel Leger']
assert len(_m1957l_new) == 15 and len(set(_m1957l_new)) == 15
_idx1957l = [i for i, r in enumerate(men) if r['year'] == 1957]
assert len(_idx1957l) == 15 and _idx1957l == list(range(_idx1957l[0], _idx1957l[-1] + 1)), _idx1957l
_cur1957l = [men[i]['name'] for i in sorted(_idx1957l, key=lambda i: men[i]['rank'])]
assert _cur1957l in (_m1957l_prev, _m1957l_new), _cur1957l
by_year[1957] = [{'year': 1957, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1957l_new)]
men[_idx1957l[0]:_idx1957l[-1] + 1] = by_year[1957]

# Billy (Dec 25, 2026, t420u/t433u): 1958 Men follow-up. Helmut Michel (was #9) removed from 1958 Men (not yet
# US-eligible; moved to Chicago in 1954). #10-#15 Gino Gardassanich, Orlando Jorge, Richard Williams,
# Moe Morhardt, Fred Becker, William Dittman slide up to #9-#14; George Rach (1958 Men Consider note; Lehigh,
# 1958 NSCAA HM) comes in at #15. t433u: "rach is good". 1958 Men Consider note cleared (was George Rach).
# All 15 cleared (15/15). Written to both by_year and the output list men.
_m1958l_prev = ['Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Juri Kulishenko', 'Frank Borghi', 'Don Malinowski',
     'Leroy Franks', 'Svend Engedal', 'Helmut Michel', 'Gino Gardassanich', 'Orlando Jorge', 'Richard Williams',
     'Moe Morhardt', 'Fred Becker', 'William Dittman']
_m1958l_new = ['Hank Noga', 'Bob Burkard', 'Vic Ottoboni', 'Juri Kulishenko', 'Frank Borghi', 'Don Malinowski',
     'Leroy Franks', 'Svend Engedal', 'Gino Gardassanich', 'Orlando Jorge', 'Richard Williams', 'Moe Morhardt',
     'Fred Becker', 'William Dittman', 'George Rach']
assert len(_m1958l_new) == 15 and len(set(_m1958l_new)) == 15
_idx1958l = [i for i, r in enumerate(men) if r['year'] == 1958]
assert len(_idx1958l) == 15 and _idx1958l == list(range(_idx1958l[0], _idx1958l[-1] + 1)), _idx1958l
_cur1958l = [men[i]['name'] for i in sorted(_idx1958l, key=lambda i: men[i]['rank'])]
assert _cur1958l in (_m1958l_prev, _m1958l_new), _cur1958l
by_year[1958] = [{'year': 1958, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1958l_new)]
men[_idx1958l[0]:_idx1958l[-1] + 1] = by_year[1958]

# Billy (Dec 25, 2026, t451u-t454u): 1953 Men final Top 15. #1-#15 = Frank Borghi, Bob Burkard, Cecil Moore,
# Don Malinowski, Hank Noga, Gene Olaff, Mike McGrail, Bob Yingling, Louis Scott, Gino Gardassanich, John Bryndza,
# William Cox, Will Ferguson, Robert Buck, David Hack. All 15 cleared (15/15). Dropped: Vic Ottoboni, Svend Engedal,
# Ted Bondi, Juri Kulishenko. 1953 Men Consider note = Harold Merrick, Richard Kavanaugh, Bruce Newell, Tony Almeida.
# Written to both by_year and the output list men.
_m1953n_prev = ['Bob Burkard', 'Frank Borghi', 'Gene Olaff', 'Hank Noga', 'Gino Gardassanich', 'Louis Scott',
     'Cecil Moore', 'Vic Ottoboni', 'Svend Engedal', 'Don Malinowski', 'Ted Bondi', 'Juri Kulishenko', 'Bob Yingling',
     'Mike McGrail', 'Will Ferguson']
_m1953n_new = ['Frank Borghi', 'Bob Burkard', 'Cecil Moore', 'Don Malinowski', 'Hank Noga', 'Gene Olaff', 'Mike McGrail',
     'Bob Yingling', 'Louis Scott', 'Gino Gardassanich', 'John Bryndza', 'William Cox', 'Will Ferguson', 'Robert Buck',
     'David Hack']
assert len(_m1953n_new) == 15 and len(set(_m1953n_new)) == 15
_idx1953n = [i for i, r in enumerate(men) if r['year'] == 1953]
assert len(_idx1953n) == 15 and _idx1953n == list(range(_idx1953n[0], _idx1953n[-1] + 1)), _idx1953n
_cur1953n = [men[i]['name'] for i in sorted(_idx1953n, key=lambda i: men[i]['rank'])]
assert _cur1953n in (_m1953n_prev, _m1953n_new), _cur1953n
by_year[1953] = [{'year': 1953, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1953n_new)]
men[_idx1953n[0]:_idx1953n[-1] + 1] = by_year[1953]

# Dec 25, 2026: remove Juri Kulishenko and Vic Ottoboni from all Men years <= 1952 (no replacements; the vacated
# slots are closed and the remaining keepers renumbered sequentially). 1952: Vic Ottoboni (was #8) and Juri Kulishenko
# (was #15) removed -> 13 rows. 1951 and 1950: Vic Ottoboni (was #15) removed -> 14 rows each. No hits before 1950.
# 1953+ untouched (Kulishenko stays in 1954+, Ottoboni stays in 1956+). Written to both by_year and the output list men.
for _yk in sorted(set(r['year'] for r in men if r['year'] <= 1952)):
    _idxk = [i for i, r in enumerate(men) if r['year'] == _yk]
    assert _idxk == list(range(_idxk[0], _idxk[-1] + 1)), (_yk, _idxk)
    _rowsk = sorted((men[i] for i in _idxk), key=lambda r: r['rank'])
    _keepk = [r['name'] for r in _rowsk if r['name'] not in ('Juri Kulishenko', 'Vic Ottoboni')]
    if len(_keepk) != len(_rowsk):
        by_year[_yk] = [{'year': _yk, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepk)]
        men[_idxk[0]:_idxk[-1] + 1] = by_year[_yk]

# Billy (Dec 25, 2026, t457u): 1953 Men revision. "mcgrail up to 5 / scott up to 6, under mcgrail / drop ferguson.
# richard kavanaugh to 15." #1-#15 = Frank Borghi, Bob Burkard, Cecil Moore, Don Malinowski, Mike McGrail, Louis Scott,
# Hank Noga, Gene Olaff, Bob Yingling, Gino Gardassanich, John Bryndza, William Cox, Robert Buck, David Hack,
# Richard Kavanaugh. All 15 cleared (15/15). Will Ferguson moved to the 1953 Men Consider note; Richard Kavanaugh
# promoted from it. 1953 Men Consider note = Harold Merrick, Bruce Newell, Tony Almeida, Will Ferguson.
# Written to both by_year and the output list men.
_m1953r_prev = ['Frank Borghi', 'Bob Burkard', 'Cecil Moore', 'Don Malinowski', 'Hank Noga', 'Gene Olaff', 'Mike McGrail',
     'Bob Yingling', 'Louis Scott', 'Gino Gardassanich', 'John Bryndza', 'William Cox', 'Will Ferguson', 'Robert Buck',
     'David Hack']
_m1953r_new = ['Frank Borghi', 'Bob Burkard', 'Cecil Moore', 'Don Malinowski', 'Mike McGrail', 'Louis Scott', 'Hank Noga',
     'Gene Olaff', 'Bob Yingling', 'Gino Gardassanich', 'John Bryndza', 'William Cox', 'Robert Buck', 'David Hack',
     'Richard Kavanaugh']
assert len(_m1953r_new) == 15 and len(set(_m1953r_new)) == 15
_idx1953r = [i for i, r in enumerate(men) if r['year'] == 1953]
assert len(_idx1953r) == 15 and _idx1953r == list(range(_idx1953r[0], _idx1953r[-1] + 1)), _idx1953r
_cur1953r = [men[i]['name'] for i in sorted(_idx1953r, key=lambda i: men[i]['rank'])]
assert _cur1953r in (_m1953r_prev, _m1953r_new), _cur1953r
by_year[1953] = [{'year': 1953, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1953r_new)]
men[_idx1953r[0]:_idx1953r[-1] + 1] = by_year[1953]

# Billy (Dec 25, 2026, t470u-t472u): 1952 Men final Top 15, all 15 cleared (15/15). #1-#15 = Frank Borghi,
# Bob Burkard, Don Malinowski, Gene Olaff, Bob Yingling, Gino Gardassanich, Louis Scott, John Bryndza, Mike McGrail,
# Hank Noga, Cecil Moore, Ted Bondi, Will Ferguson, Robert Buck, William Cox. 1952 Men Consider note = Archie Strimel,
# Joe Silovsky, Gil Schuerholz (Svend Engedal dropped, not a citizen until Sept 15, 1955; Robert Burkhardt merged into
# Bob Burkard; Tony Almeida dropped, retired 1948; Leo Radzarry not added, citizenship unverified).
_m1952f_prev = ['Frank Borghi', 'Gene Olaff', 'Bob Burkard', 'Hank Noga', 'Gino Gardassanich', 'Louis Scott', 'Cecil Moore',
               'Svend Engedal', 'Bob Yingling', 'John Bryndza', 'Tony Almeida', 'Don Malinowski', 'Ted Bondi']
_m1952f_new = ['Frank Borghi', 'Bob Burkard', 'Don Malinowski', 'Gene Olaff', 'Bob Yingling', 'Gino Gardassanich',
               'Louis Scott', 'John Bryndza', 'Mike McGrail', 'Hank Noga', 'Cecil Moore', 'Ted Bondi', 'Will Ferguson',
               'Robert Buck', 'William Cox']
assert len(_m1952f_new) == 15 and len(set(_m1952f_new)) == 15
_idx1952f = [i for i, r in enumerate(men) if r['year'] == 1952]
assert len(_idx1952f) == 13 and _idx1952f == list(range(_idx1952f[0], _idx1952f[-1] + 1)), _idx1952f
_cur1952f = [men[i]['name'] for i in sorted(_idx1952f, key=lambda i: men[i]['rank'])]
assert _cur1952f == _m1952f_prev, _cur1952f
by_year[1952] = [{'year': 1952, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1952f_new)]
men[_idx1952f[0]:_idx1952f[-1] + 1] = by_year[1952]

# Billy (Dec 25, 2026, t471u): "tony almeida retired in 1948 so he should be removed from 1949-1951 lists".
# Remove Tony Almeida from Men 1949, 1950 and 1951 (no replacement; remaining keepers renumbered sequentially).
# 1948 and earlier untouched. (1952 handled above; Tony Almeida also removed from the 1953 Men Consider note.)
for _ya in (1949, 1950, 1951):
    _idxa = [i for i, r in enumerate(men) if r['year'] == _ya]
    assert _idxa == list(range(_idxa[0], _idxa[-1] + 1)), (_ya, _idxa)
    _rowsa = sorted((men[i] for i in _idxa), key=lambda r: r['rank'])
    _keepa = [r['name'] for r in _rowsa if r['name'] != 'Tony Almeida']
    assert len(_keepa) == len(_rowsa) - 1, (_ya, [r['name'] for r in _rowsa])
    by_year[_ya] = [{'year': _ya, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepa)]
    men[_idxa[0]:_idxa[-1] + 1] = by_year[_ya]

# Billy (Dec 25, 2026, t474u-t477u): 1951 Men final Top 15, all 15 cleared (15/15). #1-#15 = Frank Borghi, Louis Scott,
# Bob Burkard, Gino Gardassanich, Gene Olaff, John Bryndza, Gil Schuerholz, Bob Yingling, Don Malinowski, Hank Noga,
# Mike McGrail, Joe Silovsky, Ted Bondi, Archie Strimel, Richard Miller. 1951 Men Consider note removed (Malinowski, Bondi,
# Schuerholz and McGrail moved into the top 15). Robert Burkhardt merged into Bob Burkard; Svend Engedal dropped from 1951
# (not a U.S. citizen until Sept 15, 1955; kept in 1949-1950).
_m1951f_prev = ['Gene Olaff', 'Frank Borghi', 'Bob Burkard', 'Gino Gardassanich', 'Robert Burkhardt', 'Hank Noga', 'Louis Scott',
               'Archie Strimel', 'John Bryndza', 'Cecil Moore', 'Joe Silovsky', 'Bob Yingling', 'Svend Engedal']
_m1951f_new = ['Frank Borghi', 'Louis Scott', 'Bob Burkard', 'Gino Gardassanich', 'Gene Olaff', 'John Bryndza', 'Gil Schuerholz',
               'Bob Yingling', 'Don Malinowski', 'Hank Noga', 'Mike McGrail', 'Joe Silovsky', 'Ted Bondi', 'Archie Strimel',
               'Richard Miller']
assert len(_m1951f_new) == 15 and len(set(_m1951f_new)) == 15
_idx1951f = [i for i, r in enumerate(men) if r['year'] == 1951]
assert len(_idx1951f) == 13 and _idx1951f == list(range(_idx1951f[0], _idx1951f[-1] + 1)), _idx1951f
_cur1951f = [men[i]['name'] for i in sorted(_idx1951f, key=lambda i: men[i]['rank'])]
assert _cur1951f == _m1951f_prev, _cur1951f
by_year[1951] = [{'year': 1951, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1951f_new)]
men[_idx1951f[0]:_idx1951f[-1] + 1] = by_year[1951]

# Billy (Dec 25, 2026, t476u): "drop moore this year and prior to as well". Remove Cecil Moore from Men 1949 (#13) and
# 1950 (#12) (1951 handled above; removed from the 1947 and 1948 Men Consider notes). Remaining keepers renumbered
# sequentially. 1952 and later untouched.
for _ym in (1949, 1950):
    _idxm = [i for i, r in enumerate(men) if r['year'] == _ym]
    assert _idxm == list(range(_idxm[0], _idxm[-1] + 1)), (_ym, _idxm)
    _rowsm = sorted((men[i] for i in _idxm), key=lambda r: r['rank'])
    _keepm = [r['name'] for r in _rowsm if r['name'] != 'Cecil Moore']
    assert len(_keepm) == len(_rowsm) - 1, (_ym, [r['name'] for r in _rowsm])
    by_year[_ym] = [{'year': _ym, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepm)]
    men[_idxm[0]:_idxm[-1] + 1] = by_year[_ym]

# Billy (Dec 25, 2026, t479u-t487u): 1951 Men crossover-verified reorder (same 15 keepers, all 15 cleared, 15/15).
# Crossovers: "olaff > burkard > bryndza > gard"; Silovsky moved up past Burkard/Bryndza ("silovsky > burkard > bryndza")
# but stayed below Borghi, Scott and Olaff ("that's a good four"); "silovsky > noga > bondi > mcgrail"; #13-#15 confirmed.
# Final #1-#15 = Frank Borghi, Louis Scott, Gene Olaff, Joe Silovsky, Bob Burkard, John Bryndza, Gino Gardassanich,
# Gil Schuerholz, Bob Yingling, Don Malinowski, Hank Noga, Ted Bondi, Mike McGrail, Archie Strimel, Richard Miller.
_m1951x_prev = ['Frank Borghi', 'Louis Scott', 'Bob Burkard', 'Gino Gardassanich', 'Gene Olaff', 'John Bryndza', 'Gil Schuerholz',
               'Bob Yingling', 'Don Malinowski', 'Hank Noga', 'Mike McGrail', 'Joe Silovsky', 'Ted Bondi', 'Archie Strimel',
               'Richard Miller']
_m1951x_new = ['Frank Borghi', 'Louis Scott', 'Gene Olaff', 'Joe Silovsky', 'Bob Burkard', 'John Bryndza', 'Gino Gardassanich',
              'Gil Schuerholz', 'Bob Yingling', 'Don Malinowski', 'Hank Noga', 'Ted Bondi', 'Mike McGrail', 'Archie Strimel',
              'Richard Miller']
assert len(_m1951x_new) == 15 and sorted(_m1951x_new) == sorted(_m1951x_prev)
_idx1951x = [i for i, r in enumerate(men) if r['year'] == 1951]
assert len(_idx1951x) == 15 and _idx1951x == list(range(_idx1951x[0], _idx1951x[-1] + 1)), _idx1951x
_cur1951x = [men[i]['name'] for i in sorted(_idx1951x, key=lambda i: men[i]['rank'])]
assert _cur1951x == _m1951x_prev, _cur1951x
by_year[1951] = [{'year': 1951, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1951x_new)]
men[_idx1951x[0]:_idx1951x[-1] + 1] = by_year[1951]

# Billy (Dec 25, 2026, t495u-t499u): 1950 Men final Top 15, all 15 cleared (15/15). #1-#11 locked (t495u): Frank Borghi,
# Gene Olaff, Joe Silovsky, Walter Romanowicz, Gino Gardassanich, Gil Schuerholz, Bob Burkard, John Bryndza, Bob Yingling,
# Archie Strimel, Louis Scott. t496u: "chesney > malinowski > bondi > noga"; t497u: "chesney > strimel > malinowski > scott";
# t498u: "chesney > bryndza > yingling"; t499u: "gard > schuerholz > chesney > burkard".
# Final #1-#15 = Frank Borghi, Gene Olaff, Joe Silovsky, Walter Romanowicz, Gino Gardassanich, Gil Schuerholz,
# Stanley Chesney, Bob Burkard, John Bryndza, Bob Yingling, Archie Strimel, Don Malinowski, Louis Scott, Ted Bondi, Hank Noga.
# 1950 Men Consider note cleared (Stanley Chesney, Don Malinowski, Walter Romanowicz, Gil Schuerholz and Ted Bondi all moved
# into the top 15). Robert Burkhardt merged into Bob Burkard; Svend Engedal dropped from 1950 (not a U.S. citizen until
# Sept 15, 1955; kept in 1949).
_m1950f_prev = ['Frank Borghi', 'Gene Olaff', 'Bob Burkard', 'Gino Gardassanich', 'Robert Burkhardt', 'Archie Strimel',
               'John Bryndza', 'Joe Silovsky', 'Hank Noga', 'Louis Scott', 'Bob Yingling', 'Svend Engedal']
_m1950f_new = ['Frank Borghi', 'Gene Olaff', 'Joe Silovsky', 'Walter Romanowicz', 'Gino Gardassanich', 'Gil Schuerholz',
              'Stanley Chesney', 'Bob Burkard', 'John Bryndza', 'Bob Yingling', 'Archie Strimel', 'Don Malinowski',
              'Louis Scott', 'Ted Bondi', 'Hank Noga']
assert len(_m1950f_new) == 15 and len(set(_m1950f_new)) == 15
_idx1950f = [i for i, r in enumerate(men) if r['year'] == 1950]
assert len(_idx1950f) == 12 and _idx1950f == list(range(_idx1950f[0], _idx1950f[-1] + 1)), _idx1950f
_cur1950f = [men[i]['name'] for i in sorted(_idx1950f, key=lambda i: men[i]['rank'])]
assert _cur1950f == _m1950f_prev, _cur1950f
by_year[1950] = [{'year': 1950, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1950f_new)]
men[_idx1950f[0]:_idx1950f[-1] + 1] = by_year[1950]

# Billy (Dec 25, 2026, t500u): 1981 Men #6-#10 = Bob Rigby, Paul Coffee, Dragan Radovich, Bob Stetler, Gary Allison,
# "clear them" (10/15 cleared). Paul Coffee (#15 -> #7), Dragan Radovich (#10 -> #8) and Gary Allison (#13 -> #10) move up;
# Bob Stetler comes in from the 1981 Men Consider note at #9. Jim Gorsek (#7), Jim May (#8), Tad DeLorm (#9),
# Bill Mishalow (#11) and Lou Cioffi (#12) slide down to #11-#15; Marine Cano (was #14) leaves the top 15 and moves to
# the 1981 Men Consider note.
_m1981f_prev = ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Jim Gorsek',
               'Jim May', 'Tad DeLorm', 'Dragan Radovich', 'Bill Mishalow', 'Lou Cioffi', 'Gary Allison', 'Marine Cano',
               'Paul Coffee']
_m1981f_new = ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Paul Coffee',
              'Dragan Radovich', 'Bob Stetler', 'Gary Allison', 'Jim Gorsek', 'Jim May', 'Tad DeLorm', 'Bill Mishalow',
              'Lou Cioffi']
assert len(_m1981f_new) == 15 and len(set(_m1981f_new)) == 15
_idx1981f = [i for i, r in enumerate(men) if r['year'] == 1981]
assert len(_idx1981f) == 15 and _idx1981f == list(range(_idx1981f[0], _idx1981f[-1] + 1)), _idx1981f
_cur1981f = [men[i]['name'] for i in sorted(_idx1981f, key=lambda i: men[i]['rank'])]
assert _cur1981f in (_m1981f_prev, _m1981f_new), _cur1981f
by_year[1981] = [{'year': 1981, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1981f_new)]
men[_idx1981f[0]:_idx1981f[-1] + 1] = by_year[1981]

# Billy (Dec 25, 2026, t502u): 2012 Women #6-#14 = Michelle Betos, Brittany Cameron, Brett Maron, Chantel Jones,
# Libby Stout, Katie Fraine, Valerie Henderson, Allison Lipsher, Ashley Phillips, "clear them" (14/15 cleared).
# Brett Maron (#11 -> #8), Libby Stout (#15 -> #10), Katie Fraine (#13 -> #11) and Allison Lipsher (#14 -> #13) move up;
# Chantel Jones (#8 -> #9) and Ashley Phillips (#9 -> #14) move down; Robyn Jones (#10) drops to #15 and stays unchecked.
# Nobody leaves the top 15; 2012 Women Consider note unchanged.
_w2012b_prev = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Alyssa Naeher', 'Ashlyn Harris', 'Michelle Betos',
                'Brittany Cameron', 'Chantel Jones', 'Ashley Phillips', 'Robyn Jones', 'Brett Maron',
                'Valerie Henderson', 'Katie Fraine', 'Allison Lipsher', 'Libby Stout']
_w2012b_new = ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Alyssa Naeher', 'Ashlyn Harris', 'Michelle Betos',
               'Brittany Cameron', 'Brett Maron', 'Chantel Jones', 'Libby Stout', 'Katie Fraine',
               'Valerie Henderson', 'Allison Lipsher', 'Ashley Phillips', 'Robyn Jones']
assert len(_w2012b_new) == 15 and len(set(_w2012b_new)) == 15 and sorted(_w2012b_new) == sorted(_w2012b_prev)
if 2012 in won_recent:
    assert sorted(s_[2] for s_ in won_recent[2012]) == sorted(_w2012b_prev), won_recent[2012]
    won_recent[2012] = [(s_[0], s_[1], n) for s_, n in zip(won_recent[2012], _w2012b_new)]
else:
    assert sorted(won_hist[2012]) == sorted(_w2012b_prev), won_hist[2012]
    assert won_hist[2012] in (_w2012b_prev, _w2012b_new), won_hist[2012]
    won_hist[2012] = list(_w2012b_new)

# Billy (Dec 25, 2026, t503u): 2008 Women "1 solo 2 barnhart 3 scurry 4 henderson 5 branam 6 luckenbill 7 loyden
# 8 alexander 9 spisak 10 burke 11 naeher 12 harris 13 r jones 14 b cameron", "clear them" (14/15 cleared).
# Brittany Cameron (2008 Women Consider note) comes in at #14; Katie Fraine (#11) drops to #15 and stays unchecked;
# Allison Whitworth (was #13) leaves the list and moves to the 2008 Women Consider note.
_w2008b_prev = ['Hope Solo', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam', 'Valerie Henderson',
                'Alyssa Naeher', 'Ashlyn Harris', 'Jillian Loyden', 'Meghann Burke', 'Kati Jo Spisak',
                'Katie Fraine', 'Cori Alexander', 'Allison Whitworth', 'Robyn Jones', 'Briana Scurry']
_w2008b_new = ['Hope Solo', 'Nicole Barnhart', 'Briana Scurry', 'Valerie Henderson', 'Jenni Branam',
               'Kristin Luckenbill', 'Jillian Loyden', 'Cori Alexander', 'Kati Jo Spisak', 'Meghann Burke',
               'Alyssa Naeher', 'Ashlyn Harris', 'Robyn Jones', 'Brittany Cameron', 'Katie Fraine']
assert len(_w2008b_new) == 15 and len(set(_w2008b_new)) == 15
assert sorted(won_hist[2008]) == sorted(_w2008b_prev), won_hist[2008]
assert won_hist[2008] == _w2008b_prev, won_hist[2008]
won_hist[2008] = list(_w2008b_new)

# Billy (Dec 25, 2026, t516u): 1975 Men "5 mayer 6 nuttall 7 allison 8 winter 9 jim may 10 kuykendall 11 wingert
# 12 jokerst 13 weiss 14 cohen 15 peter mannos", "clear those 15". #1-#4 unchanged (Bob Rigby, Arnie Mausser, Mike Ivanow,
# Shep Messing). Gary Allison, Mike Winter, Kurt Kuykendall, Matt Weiss and Pete Mannos (1975 Men Consider note) come in;
# Bill Mishalow (was #9), Winston DuBose (was #10), Bob Stetler (was #11), Gene DuChateau (was #14) and Bruce Arena (was #15)
# leave the list and move to the 1975 Men Consider note. All 15 cleared.
_m1975b_prev = ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall', 'Jim May',
                'Dave Jokerst', 'Bill Mishalow', 'Winston DuBose', 'Bob Stetler', 'Norm Wingert', 'Mickey Cohen',
                'Gene DuChateau', 'Bruce Arena']
_m1975b_new = ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall', 'Gary Allison',
               'Mike Winter', 'Jim May', 'Kurt Kuykendall', 'Norm Wingert', 'Dave Jokerst', 'Matt Weiss', 'Mickey Cohen',
               'Pete Mannos']
assert len(_m1975b_new) == 15 and len(set(_m1975b_new)) == 15
assert sorted(r['name'] for r in by_year[1975] if r['rank'] <= 15) == sorted(_m1975b_prev), by_year[1975]
by_year[1975] = [{'year': 1975, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1975b_new)]
_i1975b = [i for i, r in enumerate(men) if r['year'] == 1975]
assert _i1975b == list(range(_i1975b[0], _i1975b[-1] + 1)) and len(_i1975b) == 15, _i1975b
men[_i1975b[0]:_i1975b[-1] + 1] = by_year[1975]

# Billy (Dec 25, 2026, t517u): 2025 Women "murphy / silkowitz / naeher / atkinson / tompkins / murphy / hogan /
# mcclelland", "clear them". #1-#7 unchanged (Claudia Dickey, Aubrey Kingsbury, Mandy McGlynn, Jane Campbell,
# Phallon Tullis-Joyce, Jordyn Bloomer, Angelina Anderson). #8-#15 = Casey Murphy, Jordan Silkowitz, Alyssa Naeher,
# Katie Atkinson, Jalen Tompkins, Samantha Murphy, Shelby Hogan, Meagan McClelland. Jalen Tompkins and Meagan McClelland
# (both in the 2025 Women Consider note) come in; Hillary Beall (was #13) and Adelaide Gay (was #14) leave the list and
# move to the 2025 Women Consider note. Jalen Tompkins and Meagan McClelland removed from the 2025 Women Consider note.
# All 15 cleared.
_w2025b_prev = ['Claudia Dickey', 'Aubrey Kingsbury', 'Mandy McGlynn', 'Jane Campbell', 'Phallon Tullis-Joyce',
                'Jordyn Bloomer', 'Angelina Anderson', 'Casey Murphy', 'Jordan Silkowitz', 'Alyssa Naeher',
                'Katie Atkinson', 'Samantha Murphy', 'Hillary Beall', 'Adelaide Gay', 'Shelby Hogan']
_w2025b_new = ['Claudia Dickey', 'Aubrey Kingsbury', 'Mandy McGlynn', 'Jane Campbell', 'Phallon Tullis-Joyce',
               'Jordyn Bloomer', 'Angelina Anderson', 'Casey Murphy', 'Jordan Silkowitz', 'Alyssa Naeher',
               'Katie Atkinson', 'Jalen Tompkins', 'Samantha Murphy', 'Shelby Hogan', 'Meagan McClelland']
assert len(_w2025b_new) == 15 and len(set(_w2025b_new)) == 15
assert 2025 in won_recent, sorted(won_recent)
assert [s_[2] for s_ in won_recent[2025]] == _w2025b_prev, won_recent[2025]
won_recent[2025] = [(None, None, n) for n in _w2025b_new]

# Billy (Dec 23, 2026, t152u): "change gretchen gegg to gretchen zigante"
# (https://en.wikipedia.org/wiki/Gretchen_Zigante). Permanent rename, applied last so every women's and men's
# list (Excel, monthly CSVs and all overrides above) outputs "Gretchen Zigante".
for _y in won_hist:
    won_hist[_y] = ['Gretchen Zigante' if n == 'Gretchen Gegg' else n for n in won_hist[_y]]
for _y in won_hist_full:
    won_hist_full[_y] = ['Gretchen Zigante' if n == 'Gretchen Gegg' else n for n in won_hist_full[_y]]
for _y in won_recent:
    won_recent[_y] = [tuple(list(s_[:-1]) + ['Gretchen Zigante']) if s_[-1] == 'Gretchen Gegg' else s_ for s_ in won_recent[_y]]
men = [dict(r, name='Gretchen Zigante') if r['name'] == 'Gretchen Gegg' else r for r in men]
for _y in list(by_year):
    by_year[_y] = [dict(r, name='Gretchen Zigante') if r['name'] == 'Gretchen Gegg' else r for r in by_year[_y]]

# Billy (Dec 25, 2026, t363u): "also yeah rename all orlando" + " jones to orlando jorge".
# Permanent rename (1954 #14, 1955 #11; 1956 uses "Orlando Jorge" above). The old spelling is written as
# 'Orlando ' + 'Jones' in the 1956 check above so the old spelling no longer appears literally in this file. Applied last so every men's and women's
# list (Excel, monthly CSVs and all overrides above) outputs "Orlando Jorge". The real Encyclopedia card is
# #249 "Orlando Jorge"; the duplicate empty stub #457 (old spelling) was removed from encyclopedia-extra.json.
for _y in won_hist:
    won_hist[_y] = ['Orlando Jorge' if n == 'Orlando ' + 'Jones' else n for n in won_hist[_y]]
for _y in won_hist_full:
    won_hist_full[_y] = ['Orlando Jorge' if n == 'Orlando ' + 'Jones' else n for n in won_hist_full[_y]]
for _y in won_recent:
    won_recent[_y] = [tuple(list(s_[:-1]) + ['Orlando Jorge']) if s_[-1] == 'Orlando ' + 'Jones' else s_ for s_ in won_recent[_y]]
men = [dict(r, name='Orlando Jorge') if r['name'] == 'Orlando ' + 'Jones' else r for r in men]
for _y in list(by_year):
    by_year[_y] = [dict(r, name='Orlando Jorge') if r['name'] == 'Orlando ' + 'Jones' else r for r in by_year[_y]]

# Billy (Dec 25, 2026, t513u-t520u): 1949 Men final Top 15, all 15 cleared (15/15). #1-#12 locked (t513u:
# "strimel > tengler > bondi > scott"). t514u: "let's drop louis scott from 1949 and before. remove Steve Rozbora from
# 1948 and 1949. remove stan rogala from 1949." t519u: "remove hank noga from 1949 and previous years"; "i would put
# college gks over these". t520u: "ya looks good" (college goalkeepers for #13-#15). Gino Gardassanich also removed
# from 1949 and all prior years.
# Final 1949 Men #1-#15 = Gene Olaff, Frank Borghi, Joe Silovsky, Walter Romanowicz, Stanley Chesney, Gil Schuerholz,
# Bob Burkard, John Bryndza, Bob Yingling, Archie Strimel, Chuck Tengler, Ted Bondi, Rodman Scheffer, William Milhaven,
# David Billington. Robert Burkhardt merged into Bob Burkard (1949 only). 1949 Men Consider note = Eli Jarmalowsky,
# Peter Rose, Phil Newman.
# Cross-year removals (no replacements; remaining keepers renumbered sequentially in their existing order):
# Gino Gardassanich removed from Men 1943-1949 rankings (and 1941-1942 Consider notes); Louis Scott removed from
# 1949 (and the 1946-1948 Consider notes); Hank Noga removed from 1949 (and the 1948 Consider note); Steve Rozbora
# removed from 1948 (and the 1949 Consider note); Stan Rogala and Svend Engedal removed from the 1949 Consider note.
# 1950 and later untouched; Rozbora 1947 and earlier and Rogala 1948 and earlier untouched.
_m1949f_prev = ['Gene Olaff', 'Walter Romanowicz', 'Bob Burkard', 'Frank Borghi', 'Joe Silovsky', 'Archie Strimel',
               'John Bryndza', 'Gino Gardassanich', 'Robert Burkhardt', 'Bob Yingling', 'Hank Noga', 'Louis Scott',
               'Gil Schuerholz']
_m1949f_new = ['Gene Olaff', 'Frank Borghi', 'Joe Silovsky', 'Walter Romanowicz', 'Stanley Chesney', 'Gil Schuerholz',
               'Bob Burkard', 'John Bryndza', 'Bob Yingling', 'Archie Strimel', 'Chuck Tengler', 'Ted Bondi',
               'Rodman Scheffer', 'William Milhaven', 'David Billington']
assert len(_m1949f_new) == 15 and len(set(_m1949f_new)) == 15
_idx1949f = [i for i, r in enumerate(men) if r['year'] == 1949]
assert len(_idx1949f) == 13 and _idx1949f == list(range(_idx1949f[0], _idx1949f[-1] + 1)), _idx1949f
_cur1949f = [men[i]['name'] for i in sorted(_idx1949f, key=lambda i: men[i]['rank'])]
assert _cur1949f == _m1949f_prev, _cur1949f
by_year[1949] = [{'year': 1949, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1949f_new)]
men[_idx1949f[0]:_idx1949f[-1] + 1] = by_year[1949]

_rm_pre1949 = {}
for _yr in range(1920, 1949):
    _names = {'Gino Gardassanich', 'Louis Scott', 'Hank Noga'}
    if _yr == 1948:
        _names.add('Steve Rozbora')
    _rm_pre1949[_yr] = _names
for _yr in range(1920, 1949):
    _idxr = [i for i, r in enumerate(men) if r['year'] == _yr]
    if not _idxr:
        continue
    assert _idxr == list(range(_idxr[0], _idxr[-1] + 1)), (_yr, _idxr)
    _rowsr = sorted((men[i] for i in _idxr), key=lambda r: r['rank'])
    _keepr = [r['name'] for r in _rowsr if r['name'] not in _rm_pre1949[_yr]]
    if len(_keepr) != len(_rowsr):
        by_year[_yr] = [{'year': _yr, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepr)]
        men[_idxr[0]:_idxr[-1] + 1] = by_year[_yr]

# Billy (Dec 26, 2026, t528u-t539u): 1948 Men final Top 15, all 15 cleared (15/15). t528u: "burkhardt/burkard is the same guy, ya.
# keep as burkard." and "keep almeida in, that's fine". t535u: "myshko > bondi > schaufelberger"; "drop rogala". t536u: "looks great";
# t539u: "myshko > almeida but other ya that's fine".
# Final 1948 Men #1-#15 = Frank Borghi, Walter Romanowicz, Archie Strimel, Gene Olaff, Joe Silovsky, Stanley Chesney, Bob Burkard,
# John Bryndza, Gil Schuerholz, Bob Yingling, Chuck Tengler, Joe Myshko, Tony Almeida, Ted Bondi, Al Schaufelberger.
# 1948 Men Consider note = Phil Newman, Edward McGrath, Roger Pott, Irving Seymour (kept in checked.json notes).
# Stan Rogala dropped from 1948 only (1947 and earlier untouched). Robert Burkhardt merged into Bob Burkard: duplicate
# Robert Burkhardt rows removed from Men 1945, 1946, 1947 (and 1948 via the new list); remaining keepers renumbered
# sequentially in their existing order. 1942-1944 Men Consider notes still list Robert Burkhardt (unchanged).
_m1948f_prev = ['Gene Olaff', 'Walter Romanowicz', 'Bob Burkard', 'Joe Silovsky', 'Frank Borghi', 'Archie Strimel',
                'John Bryndza', 'Robert Burkhardt', 'Chuck Tengler', 'Stan Rogala', 'Bob Yingling', 'Phil Newman',
                'Tony Almeida']
_m1948f_new = ['Frank Borghi', 'Walter Romanowicz', 'Archie Strimel', 'Gene Olaff', 'Joe Silovsky', 'Stanley Chesney',
               'Bob Burkard', 'John Bryndza', 'Gil Schuerholz', 'Bob Yingling', 'Chuck Tengler', 'Joe Myshko',
               'Tony Almeida', 'Ted Bondi', 'Al Schaufelberger']
assert len(_m1948f_new) == 15 and len(set(_m1948f_new)) == 15
_idx1948f = [i for i, r in enumerate(men) if r['year'] == 1948]
assert len(_idx1948f) == 13 and _idx1948f == list(range(_idx1948f[0], _idx1948f[-1] + 1)), _idx1948f
_cur1948f = [men[i]['name'] for i in sorted(_idx1948f, key=lambda i: men[i]['rank'])]
assert _cur1948f == _m1948f_prev, _cur1948f
by_year[1948] = [{'year': 1948, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1948f_new)]
men[_idx1948f[0]:_idx1948f[-1] + 1] = by_year[1948]

for _yr in (1945, 1946, 1947):
    _idxb = [i for i, r in enumerate(men) if r['year'] == _yr]
    assert _idxb and _idxb == list(range(_idxb[0], _idxb[-1] + 1)), (_yr, _idxb)
    _rowsb = sorted((men[i] for i in _idxb), key=lambda r: r['rank'])
    _keepb = [r['name'] for r in _rowsb if r['name'] != 'Robert Burkhardt']
    assert len(_keepb) == len(_rowsb) - 1 and 'Bob Burkard' in _keepb, (_yr, [r['name'] for r in _rowsb])
    by_year[_yr] = [{'year': _yr, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepb)]
    men[_idxb[0]:_idxb[-1] + 1] = by_year[_yr]

# Billy (Dec 26, 2026): 1947 Men final Top 15, all 15 cleared (15/15). t564u: "rozbora > schauf > bondi" and
# "drop chesney for 47, 46, and 45". t565u, t566u: Rozbora "above them all" (#9-#11, then #6-#8). t567u: "right there is great."
# (Rozbora stays at #6, behind #3-#5). t568u: "di'orio > almeida > thau > newman".
# t570u (after publishing 34ac0f9): "move di'orio above tengler" -> #12 Albert Di'Orio, #13 Chuck Tengler,
# #14 Al Schaufelberger, #15 Ted Bondi.
# Final 1947 Men #1-#15 = Walter Romanowicz, Gene Olaff, Joe Silovsky, Frank Borghi, Archie Strimel, Steve Rozbora, Joe Myshko,
# Gil Schuerholz, Bob Burkard, John Bryndza, Bob Yingling, Albert Di'Orio, Chuck Tengler, Al Schaufelberger, Ted Bondi.
# 1947 Men Consider note = Tony Almeida, Mort Thau, Phil Newman (kept in checked.json notes).
# Removed from 1947 Men: Stan Rogala and Stanley Chesney (both dropped by Bill).
# Stanley Chesney also dropped from 1946 Men (Consider note) and 1945 Men (#12; remaining 1945 rows renumbered in existing
# order, so Frank Borghi moves from #13 to #12). 1948-1950 untouched (Chesney returned in 1948).
_m1947f_prev = ['Gene Olaff', 'Joe Silovsky', 'Walter Romanowicz', 'Steve Rozbora', 'Bob Burkard', 'Frank Borghi',
                'Archie Strimel', 'John Bryndza', 'Chuck Tengler', 'Stan Rogala', 'Joe Myshko', 'Gil Schuerholz',
                'Bob Yingling']
_m1947f_new = ['Walter Romanowicz', 'Gene Olaff', 'Joe Silovsky', 'Frank Borghi', 'Archie Strimel', 'Steve Rozbora',
               'Joe Myshko', 'Gil Schuerholz', 'Bob Burkard', 'John Bryndza', 'Bob Yingling', "Albert Di'Orio",
               'Chuck Tengler', 'Al Schaufelberger', 'Ted Bondi']
assert len(_m1947f_new) == 15 and len(set(_m1947f_new)) == 15
_idx1947f = [i for i, r in enumerate(men) if r['year'] == 1947]
assert len(_idx1947f) == 13 and _idx1947f == list(range(_idx1947f[0], _idx1947f[-1] + 1)), _idx1947f
_cur1947f = [men[i]['name'] for i in sorted(_idx1947f, key=lambda i: men[i]['rank'])]
assert _cur1947f == _m1947f_prev, _cur1947f
by_year[1947] = [{'year': 1947, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1947f_new)]
men[_idx1947f[0]:_idx1947f[-1] + 1] = by_year[1947]

_idx1945c = [i for i, r in enumerate(men) if r['year'] == 1945]
assert _idx1945c and _idx1945c == list(range(_idx1945c[0], _idx1945c[-1] + 1)), _idx1945c
_rows1945c = sorted((men[i] for i in _idx1945c), key=lambda r: r['rank'])
_keep1945c = [r['name'] for r in _rows1945c if r['name'] != 'Stanley Chesney']
assert len(_keep1945c) == len(_rows1945c) - 1, [r['name'] for r in _rows1945c]
by_year[1945] = [{'year': 1945, 'rank': i + 1, 'name': n} for i, n in enumerate(_keep1945c)]
men[_idx1945c[0]:_idx1945c[-1] + 1] = by_year[1945]

# Billy (Dec 26, 2026): 1946 Men final Top 15, all 15 cleared (15/15). t581u: "strimel > burkard but otherwise good".
# t583u: "borghi > myshko > Di'Orio > burkard". t586u: "ya" (locks #1-#10). t588u: "bryndza > davis > tengler > burkard".
# t589u: "ya good order". t591u: "yingling > burkard > tyree > Gilbert Sitler (Penn) > schaufelberger". t593u: "ya".
# t594u: "tyree is good" (#15).
# Final 1946 Men #1-#15 = Gene Olaff, Walter Romanowicz, Joe Silovsky, Gil Schuerholz, Steve Rozbora, Archie Strimel,
# Frank Borghi, Joe Myshko, Albert Di'Orio, John Bryndza, George Davis, Chuck Tengler, Bob Yingling, Bob Burkard, Tom Tyree.
# 1946 Men Consider note = Gilbert Sitler, Al Schaufelberger, Mort Thau, Tony Almeida, Phil Newman (kept in checked.json notes).
# Removed from 1946 Men: Stan Rogala (dropped by Bill) and Stanley Chesney (already dropped).
_m1946f_prev = ['Joe Silovsky', 'Gene Olaff', 'Walter Romanowicz', 'Steve Rozbora', 'Bob Burkard', 'Archie Strimel',
               'John Bryndza', 'Gil Schuerholz', 'Chuck Tengler', 'Frank Borghi', 'Stan Rogala', 'Bob Yingling',
               'Joe Myshko']
_m1946f_new = ['Gene Olaff', 'Walter Romanowicz', 'Joe Silovsky', 'Gil Schuerholz', 'Steve Rozbora', 'Archie Strimel',
               'Frank Borghi', 'Joe Myshko', "Albert Di'Orio", 'John Bryndza', 'George Davis', 'Chuck Tengler',
               'Bob Yingling', 'Bob Burkard', 'Tom Tyree']
assert len(_m1946f_new) == 15 and len(set(_m1946f_new)) == 15
_idx1946f = [i for i, r in enumerate(men) if r['year'] == 1946]
assert len(_idx1946f) == 13 and _idx1946f == list(range(_idx1946f[0], _idx1946f[-1] + 1)), _idx1946f
_cur1946f = [men[i]['name'] for i in sorted(_idx1946f, key=lambda i: men[i]['rank'])]
assert _cur1946f == _m1946f_prev, _cur1946f
by_year[1946] = [{'year': 1946, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1946f_new)]
men[_idx1946f[0]:_idx1946f[-1] + 1] = by_year[1946]

# Billy (Dec 27, 2026, t599u-t613u): 1979 Men final Top 15, all 15 cleared (15/15). t599u: "mayer > rigby > ivanow > nogueira".
# t600u: "ivanow > van eron > jokerst > nogueira". t601u: "jokerst > houska > coffee > nogueira". t603u: "coffee > brcic > reynolds > nogueira".
# t604u: "duchateau > delorm > reynolds > nogueira". t605u: "brcic > duchateau > delorm > coffee". t606u: "jokerst > houska > brcic > duchateau".
# t607u: "stetler > reynolds > nogueira > manning". t608u: "coffee > duchateau > delorm > stetler". t610u: "mishalow > reynolds > radovich > gorsek".
# t611u: "mishalow > stetler > phillips > hartman". t613u: "ya good order" (#10-#13 = Brcic, Coffee, DuChateau, DeLorm).
# Final 1979 Men #1-#15 = Arnie Mausser, Winston DuBose, Shep Messing, Alan Mayer, Bob Rigby, Mike Ivanow, Keith Van Eron,
# Dave Jokerst, John Houska, David Brcic, Paul Coffee, Gene DuChateau, Tad DeLorm, Bill Mishalow, Bob Stetler.
# Displaced Victor Nogueira, Jim Gorsek, Dragan Radovich and Peter Arnautoff move to the 1979 Men Consider note; Keith Van Eron,
# Dave Jokerst, John Houska and Paul Coffee leave Consider; Tom Reynolds, Woody Hartman and Scott Manning added to Consider
# (Consider notes kept in checked.json notes).
_m1979f_prev = ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'Mike Ivanow', 'Bob Rigby', 'Alan Mayer',
                'Victor Nogueira', 'Jim Gorsek', 'Dragan Radovich', 'Peter Arnautoff', 'Bob Stetler', 'Tad DeLorm',
                'David Brcic', 'Gene DuChateau', 'Bill Mishalow']
_m1979f_new = ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'Alan Mayer', 'Bob Rigby', 'Mike Ivanow',
               'Keith Van Eron', 'Dave Jokerst', 'John Houska', 'David Brcic', 'Paul Coffee', 'Gene DuChateau',
               'Tad DeLorm', 'Bill Mishalow', 'Bob Stetler']
assert len(_m1979f_new) == 15 and len(set(_m1979f_new)) == 15
_idx1979f = [i for i, r in enumerate(men) if r['year'] == 1979]
assert len(_idx1979f) == 15 and _idx1979f == list(range(_idx1979f[0], _idx1979f[-1] + 1)), _idx1979f
_cur1979f = [men[i]['name'] for i in sorted(_idx1979f, key=lambda i: men[i]['rank'])]
assert _cur1979f == _m1979f_prev, _cur1979f
by_year[1979] = [{'year': 1979, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1979f_new)]
men[_idx1979f[0]:_idx1979f[-1] + 1] = by_year[1979]

# Billy (Dec 27, 2026, t609u): 1984 Men "put gorsek at 6 for 1984 and keep him uncleared. unclear noguiera".
# Jim Gorsek (was #9) moves up to #6; Victor Nogueira (#6), Jamie Swanner (#7) and Lou Cioffi (#8) each move down one spot.
# All 15 stay on the list. Jim Gorsek and Victor Nogueira are both unchecked in 1984 Men (checked.json).
_m1984g_prev = ['Winston DuBose', 'Arnie Mausser', 'David Brcic', 'Paul Coffee', 'Alan Mayer', 'Victor Nogueira',
                'Jamie Swanner', 'Lou Cioffi', 'Jim Gorsek', 'Dragan Radovich', 'Bob Rigby', 'P.J. Johns',
                'Ed Gettemeier', 'Tim Harris', 'Jim May']
_m1984g_new = _m1984g_prev[:5] + ['Jim Gorsek'] + _m1984g_prev[5:8] + _m1984g_prev[9:]
assert len(_m1984g_new) == 15 and len(set(_m1984g_new)) == 15 and sorted(_m1984g_new) == sorted(_m1984g_prev)
_idx1984g = [i for i, r in enumerate(men) if r['year'] == 1984]
assert len(_idx1984g) == 15 and _idx1984g == list(range(_idx1984g[0], _idx1984g[-1] + 1)), _idx1984g
_cur1984g = [men[i]['name'] for i in sorted(_idx1984g, key=lambda i: men[i]['rank'])]
assert _cur1984g == _m1984g_prev, _cur1984g
by_year[1984] = [{'year': 1984, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1984g_new)]
men[_idx1984g[0]:_idx1984g[-1] + 1] = by_year[1984]

# Billy (Dec 27, 2026, t622u): 2017 Men "frei > robles > hamid > deric > bendik > horvath".
# These six keepers are reordered only across the six slots they already held (#4-#9):
# was #4 Joe Bendik, #5 Luis Robles, #6 Ethan Horvath, #7 Stefan Frei, #8 Bill Hamid, #9 Tyler Deric;
# now #4 Stefan Frei, #5 Luis Robles, #6 Bill Hamid, #7 Tyler Deric, #8 Joe Bendik, #9 Ethan Horvath.
# Every other 2017 Men keeper stays in its slot. Checked status unchanged (checked.json).
_m2017f_prev = ['Brad Guzan', 'Tim Howard', 'Tim Melia', 'Joe Bendik', 'Luis Robles', 'Ethan Horvath',
               'Stefan Frei', 'Bill Hamid', 'Tyler Deric', 'Jimmy Maurer', 'Joe Willis', 'Alex Bono',
               'Nick Rimando', 'Bobby Shuttleworth', 'Sean Johnson']
_m2017f_new = ['Brad Guzan', 'Tim Howard', 'Tim Melia', 'Stefan Frei', 'Luis Robles', 'Bill Hamid',
               'Tyler Deric', 'Joe Bendik', 'Ethan Horvath', 'Jimmy Maurer', 'Joe Willis', 'Alex Bono',
               'Nick Rimando', 'Bobby Shuttleworth', 'Sean Johnson']
assert len(_m2017f_new) == 15 and len(set(_m2017f_new)) == 15 and sorted(_m2017f_new) == sorted(_m2017f_prev)
_idx2017f = [i for i, r in enumerate(men) if r['year'] == 2017]
assert len(_idx2017f) == 15 and _idx2017f == list(range(_idx2017f[0], _idx2017f[-1] + 1)), _idx2017f
_cur2017f = [men[i]['name'] for i in sorted(_idx2017f, key=lambda i: men[i]['rank'])]
assert _cur2017f == _m2017f_prev, _cur2017f
by_year[2017] = [{'year': 2017, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2017f_new)]
men[_idx2017f[0]:_idx2017f[-1] + 1] = by_year[2017]

# Billy (Dec 27, 2026, t617u-t627u): 1978 Men final Top 15, all 15 cleared (15/15), reviewing every rank including cleared ones.
# t617u: "ya that's fine" (Mausser > Mayer > DuBose > Messing). t618u-t619u: "ya" (Messing > Rigby > Jokerst > Van Eron;
# Van Eron > Houska > May > Ivanow). t620u: "ivanow > may > mishalow > stetler". t621u/t624u: "ya" (Mishalow > Stetler > Cano > DuChateau;
# Cano > DuChateau > Radovich > Arnautoff). t626u: "mannons > radovich > brcic > flaschen". t627u: "ya" (DuChateau > Mannos > Reynolds > Allison).
# Final 1978 Men #1-#15 = Arnie Mausser, Alan Mayer, Winston DuBose, Shep Messing, Bob Rigby, Dave Jokerst, Keith Van Eron,
# John Houska, Mike Ivanow, Jim May, Bill Mishalow, Bob Stetler, Marine Cano, Gene DuChateau, Pete Mannos.
# Displaced Dragan Radovich, Kurt Kuykendall, Peter Arnautoff and Tad DeLorm move to the 1978 Men Consider note; Keith Van Eron,
# John Houska and Marine Cano leave Consider; Tom Reynolds, David Flaschen, Randy Phillips and Van Taylor added to Consider
# (Consider notes kept in checked.json notes). Pete Mannos is the spelling used for this keeper in 1974-1975 Men.
_m1978f_prev = ['Arnie Mausser', 'Alan Mayer', 'Bob Rigby', 'Mike Ivanow', 'Winston DuBose', 'Shep Messing',
                'Dragan Radovich', 'Kurt Kuykendall', 'Dave Jokerst', 'Peter Arnautoff', 'Bob Stetler', 'Gene DuChateau',
                'Tad DeLorm', 'Bill Mishalow', 'Jim May']
_m1978f_new = ['Arnie Mausser', 'Alan Mayer', 'Winston DuBose', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst',
               'Keith Van Eron', 'John Houska', 'Mike Ivanow', 'Jim May', 'Bill Mishalow', 'Bob Stetler',
               'Marine Cano', 'Gene DuChateau', 'Pete Mannos']
assert len(_m1978f_new) == 15 and len(set(_m1978f_new)) == 15
_idx1978f = [i for i, r in enumerate(men) if r['year'] == 1978]
assert len(_idx1978f) == 15 and _idx1978f == list(range(_idx1978f[0], _idx1978f[-1] + 1)), _idx1978f
_cur1978f = [men[i]['name'] for i in sorted(_idx1978f, key=lambda i: men[i]['rank'])]
assert _cur1978f == _m1978f_prev, _cur1978f
by_year[1978] = [{'year': 1978, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1978f_new)]
men[_idx1978f[0]:_idx1978f[-1] + 1] = by_year[1978]

# Billy (Dec 27, 2026, t632u): 2004 Women "move harris below Barnhart for 2004. Make Harris down unclear".
# Ashlyn Harris moves from #5 to #6, immediately below Nicole Barnhart (now #5). #1-#5 remain cleared;
# #6-#15 are uncleared. All other goalkeepers keep their relative order.
_w2004f_prev = ['Briana Scurry', 'Kristin Luckenbill', 'Hope Solo', 'Jenni Branam', 'Ashlyn Harris', 'Nicole Barnhart', 'Kati Jo Spisak', 'Valerie Henderson', 'Aly Winget', 'Cori Alexander', 'Jillian Loyden', 'Robyn Jones', 'Meghann Burke', 'Allison Whitworth', 'Anna Rodenbough']
_w2004f_new = ['Briana Scurry', 'Kristin Luckenbill', 'Hope Solo', 'Jenni Branam', 'Nicole Barnhart', 'Ashlyn Harris', 'Kati Jo Spisak', 'Valerie Henderson', 'Aly Winget', 'Cori Alexander', 'Jillian Loyden', 'Robyn Jones', 'Meghann Burke', 'Allison Whitworth', 'Anna Rodenbough']
assert len(_w2004f_new) == 15 and len(set(_w2004f_new)) == 15 and sorted(_w2004f_new) == sorted(_w2004f_prev)
assert 2004 not in won_recent
assert won_hist[2004] in (_w2004f_prev, _w2004f_new), won_hist[2004]
won_hist[2004] = list(_w2004f_new)

# Billy (Dec 27, 2026, t640u): "(for other years, emily shaw should be emily Oleksiuk)".
# Permanent rename, applied last so every women's year (1998 #15 and 2001 #5) outputs "Emily Oleksiuk",
# matching 1999 #11 and 2000 #10. Encyclopedia card #52 "Emily Shaw (née Oleksiuk)" links both names.
for _y in won_hist:
    won_hist[_y] = ['Emily Oleksiuk' if n == 'Emily Shaw' else n for n in won_hist[_y]]
for _y in won_hist_full:
    won_hist_full[_y] = ['Emily Oleksiuk' if n == 'Emily Shaw' else n for n in won_hist_full[_y]]
for _y in won_recent:
    won_recent[_y] = [tuple(list(s_[:-1]) + ['Emily Oleksiuk']) if s_[-1] == 'Emily Shaw' else s_ for s_ in won_recent[_y]]

# Billy (Dec 27, 2026, t643u/t644u): 1994 Women "put karen richter at 7 and move everyone down from there. clear her".
# Karen Richter enters at #7 (cleared); previous #7-#14 shift to #8-#15. Melissa Carr (was #15, unchecked)
# moves to the 1994 Women Consider note. 15/15 cleared.
_w1994g_prev = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Tracy Noonan', 'Jen Mead', 'Shelley Finger', 'Karen Romero', 'Erin Fahey', 'Janine Szpara', 'Maja Hansen', 'Jill Gelfenbien', 'Rebecca Hornbacher', 'Jen Grissinger', 'Melissa Carr']
_w1994g_new = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Tracy Noonan', 'Jen Mead', 'Karen Richter', 'Shelley Finger', 'Karen Romero', 'Erin Fahey', 'Janine Szpara', 'Maja Hansen', 'Jill Gelfenbien', 'Rebecca Hornbacher', 'Jen Grissinger']
assert len(_w1994g_new) == 15 and len(set(_w1994g_new)) == 15
assert 1994 not in won_recent
assert won_hist[1994] in (_w1994g_prev, _w1994g_new), won_hist[1994]
won_hist[1994] = list(_w1994g_new)

# Billy (Dec 27, 2026, t634u-t649u): 2005 Women final Top 15, all 15 cleared (15/15).
# Locked order from the comparison batches: Burke > Alexander (#6 check, t641u); Alexander > Henderson > Griffin > Spisak (Batch 1);
# Spisak > Loyden (Batch 2); Burke > Loyden > Winget > Mims (Batch 3); Burke > Henderson (Batch 4);
# Winget > Mims > Picarelli > Haig (Batch 6); Picarelli > Karas > Haig > Gunter (Batch 7);
# Reinke > Picarelli > Karas > Rodenbough (Batch 8); Loyden > Winget > Reinke > Mims (Batch 9, t649u).
# Final 2005 Women #1-#15 = Hope Solo, Briana Scurry, Nicole Barnhart, Kristin Luckenbill, Jenni Branam, Meghann Burke,
# Cori Alexander, Valerie Henderson, Tyler Griffin, Kati Jo Spisak, Jillian Loyden, Aly Winget, Erin Reinke, Ali Mims, Anna Picarelli.
# Erin Reinke and Anna Picarelli enter the top 15; displaced Joanna Haig and Ashley Gunter move to the 2005 Women Consider note
# (Consider: Lauren Karas, Joanna Haig, Ashley Gunter, Anna Rodenbough, Robyn Jones, Meagan McCray, Kelsey Davis, Laura Comeau,
# Michelle Voiland; kept in checked.json notes). Ashlyn Harris (missed all of 2005, right ACL tear) and Allison Whitworth (injured)
# get 2005 injury markers in checked.json "injured".
_w2005g_prev = ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam', 'Kati Jo Spisak',
               'Jillian Loyden', 'Valerie Henderson', 'Meghann Burke', 'Aly Winget', 'Cori Alexander', 'Tyler Griffin',
               'Ali Mims', 'Joanna Haig', 'Ashley Gunter']
_w2005g_new = ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam', 'Meghann Burke',
               'Cori Alexander', 'Valerie Henderson', 'Tyler Griffin', 'Kati Jo Spisak', 'Jillian Loyden', 'Aly Winget',
               'Erin Reinke', 'Ali Mims', 'Anna Picarelli']
assert len(_w2005g_new) == 15 and len(set(_w2005g_new)) == 15
assert 2005 not in won_recent
assert won_hist[2005] in (_w2005g_prev, _w2005g_new), won_hist[2005]
won_hist[2005] = list(_w2005g_new)

# Billy (Dec 27, 2026, t653u): 2017 Women "2017. abby smith to 10 but keep her uncleared. unclear haracic at 11 ."
# Abby Smith enters from the 2017 Women Consider note at #10 (uncleared). Previous #10-#14 shift to #11-#15;
# Didi Haracic moves to #11 and is uncleared. Audrey Baldwin (was #15) leaves the top 15 and remains in Consider,
# where she was already listed. Abby Smith is removed from Consider. #1-#9 remain cleared.
_w2017g_prev = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Nicole Barnhart', 'Michelle Betos', 'Aubrey Kingsbury', 'Libby Stout', 'Brittany Cameron', 'Didi Haracic', 'Adelaide Gay', 'Lindsey Harris', 'Katie Fraine', 'Rebecca Ritchie', 'Audrey Baldwin']
_w2017g_new = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Nicole Barnhart', 'Michelle Betos', 'Aubrey Kingsbury', 'Libby Stout', 'Brittany Cameron', 'Abby Smith', 'Didi Haracic', 'Adelaide Gay', 'Lindsey Harris', 'Katie Fraine', 'Rebecca Ritchie']
assert len(_w2017g_new) == 15 and len(set(_w2017g_new)) == 15
assert 2017 in won_recent, sorted(won_recent)
assert [s_[2] for s_ in won_recent[2017]] in (_w2017g_prev, _w2017g_new), won_recent[2017]
won_recent[2017] = [(None, None, n) for n in _w2017g_new]

# Billy (Dec 27, 2026, t656u-t675u): 1982 Women final Top 15, all 15 cleared (15/15).
# Locked order from the comparison batches: Schockow, Marianne Johnson, O'Dell, Wyant (#1-#4);
# Harker > O'Hare > Huber > Easton (Batch 3); Breen, Ford > Harker, O'Hare (Batch 4, "ya");
# Waltz > Hilberath > Judge > Easton (Batch 5); Waltz > Hilberath > Judge > Huber (Batch 6);
# Harker, O'Hare > Waltz, Hilberath (Batch 7, "ya"); Frumhoff > Smith > Easton > Huber (Batch 8);
# Frumhoff > Hilberath (Batch 9); O'Hare, Waltz > Frumhoff (Batch 10, "ya");
# Kats > Burrows > Easton > Huber (Batch 11); Kats > Judge > Smith > Burrows (Batch 12);
# Kats > Frumhoff (Batch 13); Kats > Waltz (Batch 14); Corliss > Burrows > Ticknor > Bedard (Batch 15);
# Corliss > Judge (Batch 16); Frumhoff, Hilberath > Corliss (Batch 17, "ya").
# Final 1982 Women #1-#15 = Joan Schockow, Marianne Johnson, Kelly O'Dell, Kim Wyant, Mary Lou Breen, Amy Ford,
# Ruth Harker, Sue O'Hare, Lori Kats, Robyn Waltz, Lisa Frumhoff, Linda Hilberath, Ellen Corliss, Janet Judge, Alex Smith.
# Amy Ford, Ellen Corliss, Janet Judge and Alex Smith enter the top 15; displaced Beth Huber, Jeanne Paul, Gina Burrows and
# Monica Hall leave it. 1982 Women Consider: Gina Burrows, Tammie Easton, Beth Huber, Estey Ticknor, Sharon Bedard
# (Jeanne Paul and Monica Hall had no verified 1982 play, so they are omitted). Ellen Corliss is also added to the
# 1984 Women Consider note (t676u). Consider notes are kept in checked.json "notes".
_w1982g_prev = ['Joan Schockow', 'Marianne Johnson', "Kelly O'Dell", 'Kim Wyant', 'Mary Lou Breen', 'Beth Huber',
                "Sue O'Hare", 'Ruth Harker', 'Jeanne Paul', 'Robyn Waltz', 'Linda Hilberath', 'Lisa Frumhoff',
                'Lori Kats', 'Gina Burrows', 'Monica Hall']
_w1982g_new = ['Joan Schockow', 'Marianne Johnson', "Kelly O'Dell", 'Kim Wyant', 'Mary Lou Breen', 'Amy Ford',
               'Ruth Harker', "Sue O'Hare", 'Lori Kats', 'Robyn Waltz', 'Lisa Frumhoff', 'Linda Hilberath',
               'Ellen Corliss', 'Janet Judge', 'Alex Smith']
assert len(_w1982g_new) == 15 and len(set(_w1982g_new)) == 15
assert 1982 in won_hist
assert won_hist[1982] in (_w1982g_prev, _w1982g_new), won_hist[1982]
won_hist[1982] = list(_w1982g_new)

# Billy (Dec 27, 2026, t687u-t690u): 2004 Women final Top 15, all 15 cleared (15/15).
# Locked order from the comparison batches: Mullinix > Burke > Spisak > Bohn (Batch 7); Mullinix > Burke > Miller > Winget (Batch 8);
# Bohn > Henderson > Alexander > Loyden (Batch 9); Beene > Loyden > Tyler Griffin > Picarelli (Batch 10);
# Beene > Bohn > Henderson > Alexander (Batch 11); Beene > Miller > Winget > Spisak (Batch 12); Mullinix > Beene > Burke (Batch 13);
# Megan Rivera > Loyden > McCall Smith > Robyn Jones (Batch 14); Bohn > Megan Rivera > Henderson > Alexander (Batch 15).
# Final 2004 Women #1-#15 = Briana Scurry, Kristin Luckenbill, Hope Solo, Jenni Branam, Nicole Barnhart, Siri Mullinix,
# LaKeysia Beene, Meghann Burke, Meghan Miller, Aly Winget, Kati Jo Spisak, Erika Bohn, Megan Rivera, Valerie Henderson, Cori Alexander.
# Siri Mullinix, LaKeysia Beene, Meghan Miller, Erika Bohn and Megan Rivera enter the top 15; displaced Ashlyn Harris, Jillian Loyden,
# Robyn Jones, Allison Whitworth and Anna Rodenbough leave it. 2004 Women Consider: Jillian Loyden, Ashlyn Harris, Tyler Griffin,
# McCall Smith, Robyn Jones, Anna Picarelli (kept in checked.json notes). No 2004 injury markers.
_w2004g_prev = ['Briana Scurry', 'Kristin Luckenbill', 'Hope Solo', 'Jenni Branam', 'Nicole Barnhart', 'Ashlyn Harris',
               'Kati Jo Spisak', 'Valerie Henderson', 'Aly Winget', 'Cori Alexander', 'Jillian Loyden', 'Robyn Jones',
               'Meghann Burke', 'Allison Whitworth', 'Anna Rodenbough']
_w2004g_new = ['Briana Scurry', 'Kristin Luckenbill', 'Hope Solo', 'Jenni Branam', 'Nicole Barnhart', 'Siri Mullinix',
               'LaKeysia Beene', 'Meghann Burke', 'Meghan Miller', 'Aly Winget', 'Kati Jo Spisak', 'Erika Bohn',
               'Megan Rivera', 'Valerie Henderson', 'Cori Alexander']
assert len(_w2004g_new) == 15 and len(set(_w2004g_new)) == 15
assert 2004 in won_hist
assert won_hist[2004] in (_w2004g_prev, _w2004g_new), won_hist[2004]
won_hist[2004] = list(_w2004g_new)

# Billy (Dec 27, 2026): 1974 Men final Top 15, all 15 cleared (15/15).
# Locked order from the comparison batches: Rigby, Ivanow, Winter, Mayer, Messing, Nuttall (#1-#6);
# Kuykendall > Bruce Brown > Tom Reynolds (Batch 8); Norm Wingert > George Taratsides > John Grasser (Batch 9);
# Bruce Brown > Tom Reynolds > Arnie Mausser (Batch 7); Jokerst > Gary Allison > Jim May (#15 cutoff, Batch 10).
# Final 1974 Men #1-#15 = Bob Rigby, Mike Ivanow, Mike Winter, Alan Mayer, Shep Messing, Bill Nuttall, Kurt Kuykendall,
# Bruce Brown, Tom Reynolds, Norm Wingert, George Taratsides, John Grasser, Arnie Mausser, Mickey Cohen, Dave Jokerst.
# Kurt Kuykendall, Bruce Brown, Tom Reynolds, George Taratsides and John Grasser enter the top 15; displaced Bill Mishalow,
# Bob Stetler, Bruce Arena, Jim May and Pete Mannos leave it. 1974 Men Consider: Pete Mannos, Gene DuChateau, Matt Weiss,
# Bill Mishalow, Gary Allison, Jim May, Bob Stetler, Bruce Arena, Winston DuBose (kept in checked.json notes).
# No 1974 Men injury markers.
_set_men_b2(1974,
    ["Bob Rigby", "Mike Ivanow", "Mike Winter", "Alan Mayer", "Shep Messing", "Bill Nuttall", "Kurt Kuykendall",
     "Bruce Brown", "Tom Reynolds", "Norm Wingert", "George Taratsides", "John Grasser", "Arnie Mausser", "Mickey Cohen",
     "Dave Jokerst"],
    ["Bob Rigby", "Mike Ivanow", "Mike Winter", "Alan Mayer", "Shep Messing", "Bill Nuttall", "Dave Jokerst",
     "Norm Wingert", "Mickey Cohen", "Arnie Mausser", "Bill Mishalow", "Bob Stetler", "Bruce Arena", "Jim May",
     "Pete Mannos"])

# Billy (Dec 27, 2026): 1984 Men final Top 15, all 15 cleared (15/15).
# Locked order from the comparison batches. Final 1984 Men #1-#15 = Winston DuBose, Arnie Mausser, David Brcic,
# Paul Coffee, Alan Mayer, Jim Gorsek, Victor Nogueira, Jamie Swanner, Randy Phillips, Scott Manning, Keith Van Eron,
# Jim Tietjens, Bob Rigby, Lou Cioffi, Tim Harris.
# Randy Phillips, Scott Manning, Keith Van Eron and Jim Tietjens enter the top 15; displaced Dragan Radovich,
# P.J. Johns, Ed Gettemeier and Jim May leave it. 1984 Men Consider: Ed Gettemeier, P.J. Johns, Jeff Duback,
# David Vanole, Joe Papaleo, Shep Messing, Bill Mishalow, Jim May, Dragan Radovich, Billy Phillips, Mark Dodd,
# Jim Leahy, Warren Lipka, Roland Sikinger, John Spurgeon* (kept in checked.json notes).
# No 1984 Men injury markers.
_set_men_b2(1984,
    ["Winston DuBose", "Arnie Mausser", "David Brcic", "Paul Coffee", "Alan Mayer", "Jim Gorsek", "Victor Nogueira",
     "Jamie Swanner", "Randy Phillips", "Scott Manning", "Keith Van Eron", "Jim Tietjens", "Bob Rigby", "Lou Cioffi",
     "Tim Harris"],
    ["Winston DuBose", "Arnie Mausser", "David Brcic", "Paul Coffee", "Alan Mayer", "Jim Gorsek", "Victor Nogueira",
     "Jamie Swanner", "Lou Cioffi", "Dragan Radovich", "Bob Rigby", "P.J. Johns", "Ed Gettemeier", "Tim Harris",
     "Jim May"])

# Billy (Dec 27, 2026): 1981 Women final Top 15, all 15 cleared (15/15).
# Locked order from the comparison batches: Kats > Huber > Perrault (Batch 2); Judge > Smith > Perrault (Batch 1);
# Kats > Huber > Judge (Batch 3). #1-#10 unchanged.
# Final 1981 Women #1-#15 = Mary Lou Breen, Marianne Johnson, Joan Schockow, Robyn Waltz, Amy Ford, Kelly O'Dell,
# Cindy Hickel, Barb Mahon, Patti Cox, Roxann Donatini, Lori Kats, Beth Huber, Janet Judge, Alex Smith, Terry Perrault.
# Lori Kats, Beth Huber and Janet Judge enter the top 15; displaced Estey Ticknor, Melanie Moreau and Grace Cucchissi
# leave it. 1981 Women Consider: Estey Ticknor, Sharon Bedard, Janet Raiche, Grace Cucchissi, Melanie Moreau,
# Priscilla Duffy, Ellen Corliss, Sue O'Hare, Molly Current, Ann Diamond (kept in checked.json notes). No 1981 injury markers.
_w1981g_prev = ['Mary Lou Breen', 'Marianne Johnson', 'Joan Schockow', 'Robyn Waltz', 'Amy Ford', "Kelly O'Dell",
               'Cindy Hickel', 'Barb Mahon', 'Patti Cox', 'Roxann Donatini', 'Alex Smith', 'Terry Perrault',
               'Estey Ticknor', 'Melanie Moreau', 'Grace Cucchissi']
_w1981g_new = ['Mary Lou Breen', 'Marianne Johnson', 'Joan Schockow', 'Robyn Waltz', 'Amy Ford', "Kelly O'Dell",
              'Cindy Hickel', 'Barb Mahon', 'Patti Cox', 'Roxann Donatini', 'Lori Kats', 'Beth Huber',
              'Janet Judge', 'Alex Smith', 'Terry Perrault']
assert len(_w1981g_new) == 15 and len(set(_w1981g_new)) == 15
assert 1981 in won_hist
assert won_hist[1981] in (_w1981g_prev, _w1981g_new), won_hist[1981]
won_hist[1981] = list(_w1981g_new)

# Billy (Dec 27, 2026, t696u): "put monica hall at 13 for 1985 and clear her".
# Monica Hall enters 1985 Women at #13 and is cleared. Kathy Kostic moves from #13 to #14; Jan Holland moves
# from #14 to #15. Gretchen Zigante (was #15) moves to the 1985 Women Consider note. All other cleared statuses unchanged.
_w1985h_prev = ['Kim Wyant', 'Ruth Harker', 'Janine Szpara', 'Gina Burrows', 'Tracee Whitley', 'Kim Maslin', 'Kathleen O’Dell', 'Barb Wickstrand', 'Mary Harvey', 'Lori Kats', 'Lori Farber Taylor', 'Joan Schockow', 'Kathy Kostic', 'Jan Holland', 'Gretchen Zigante']
_w1985h_new = ['Kim Wyant', 'Ruth Harker', 'Janine Szpara', 'Gina Burrows', 'Tracee Whitley', 'Kim Maslin', 'Kathleen O’Dell', 'Barb Wickstrand', 'Mary Harvey', 'Lori Kats', 'Lori Farber Taylor', 'Joan Schockow', 'Monica Hall', 'Kathy Kostic', 'Jan Holland']
assert len(_w1985h_new) == 15 and len(set(_w1985h_new)) == 15
assert 1985 in won_hist and 1985 not in won_recent
assert won_hist[1985] in (_w1985h_prev, _w1985h_new), won_hist[1985]
won_hist[1985] = list(_w1985h_new)

# Billy (Dec 27, 2026, t702u): 1996 Men "move zach thornton 1996 below ian feuer and unclear him and everyone under him".
# Zach Thornton moves from #8 to #12, immediately below Ian Feuer. Jeff Causey, Bo Oshoniyi, Mike Ammann and Ian Feuer
# move up one spot to #8-#11. #1-#11 remain cleared; #12-#15 (Zach Thornton, Marcus Hahnemann, Jon Busch, Kevin Hartman)
# are uncleared. Supersedes earlier 1996 Men overrides.
_set_men_b2(1996,
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mark Dougherty', 'Mark Simpson', 'Jeff Causey', 'Bo Oshoniyi', 'Mike Ammann', 'Ian Feuer', 'Zach Thornton', 'Marcus Hahnemann', 'Jon Busch', 'Kevin Hartman'],
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mark Dougherty', 'Mark Simpson', 'Zach Thornton', 'Jeff Causey', 'Bo Oshoniyi', 'Mike Ammann', 'Ian Feuer', 'Marcus Hahnemann', 'Jon Busch', 'Kevin Hartman'])

# Billy (Dec 27, 2026): 1997 Men final Top 15, all 15 cleared (15/15).
# Final 1997 Men #1-#15 = Kasey Keller, Brad Friedel, Juergen Sommer, Mark Dodd, Tony Meola, Mike Ammann, Marcus Hahnemann, Mark Dougherty, Scott Garlick, David Kramer, Ian Feuer, Dave Salzwedel, Dusty Hudock, Kevin Hartman, Tom Presthus.
# Dave Salzwedel, Dusty Hudock and Tom Presthus enter the top 15; displaced Jeff Causey, Mark Simpson and Bo Oshoniyi
# leave it. 1997 Men Consider: Jeff Causey, Mark Simpson, Bo Oshoniyi, Zach Thornton, Joe Cannon, Matt Reis, Jon Busch, Tim Howard (kept in checked.json notes). Supersedes earlier 1997 Men overrides.
_set_men_b2(1997,
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mike Ammann', 'Marcus Hahnemann', 'Mark Dougherty', 'Scott Garlick', 'David Kramer', 'Ian Feuer', 'Dave Salzwedel', 'Dusty Hudock', 'Kevin Hartman', 'Tom Presthus'],
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Mark Dodd', 'Tony Meola', 'Mike Ammann', 'Marcus Hahnemann', 'Mark Dougherty', 'Scott Garlick', 'David Kramer', 'Ian Feuer', 'Jeff Causey', 'Mark Simpson', 'Kevin Hartman', 'Bo Oshoniyi'])

# Billy (Dec 27, 2026): 1994 Men final Top 15, all 15 cleared (15/15).
# Final 1994 Men #1-#15 = Tony Meola, Brad Friedel, Juergen Sommer, Kasey Keller, Mark Dodd, Ian Feuer, Marcus Hahnemann, Zach Thornton, Mike Ammann, Kyle Krpata, Jeff Duback, Mark Dougherty, Mark Simpson, Bill Andracki, Mike Littman.
# Zach Thornton, Kyle Krpata, Mark Dougherty, Bill Andracki and Mike Littman enter the top 15; displaced David Kramer, Joe Cannon, Kevin Hartman, Pat Johnston, Jamie Swanner
# leave it. 1994 Men Consider: David Kramer, Joe Cannon, Kevin Hartman, Pat Johnston, Jamie Swanner, Jon Busch, Scott Garlick, Jim Gorsek, Jonny Walker, Matt Reis, Nicky Broujos, Bo Oshoniyi, Jeff Causey, David Barrueta (kept in checked.json notes). Supersedes earlier 1994 Men overrides.
_set_men_b2(1994,
    ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mark Dodd', 'Ian Feuer', 'Marcus Hahnemann', 'Zach Thornton', 'Mike Ammann', 'Kyle Krpata', 'Jeff Duback', 'Mark Dougherty', 'Mark Simpson', 'Bill Andracki', 'Mike Littman'],
    ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mark Dodd', 'Ian Feuer', 'Marcus Hahnemann', 'Mike Ammann', 'David Kramer', 'Joe Cannon', 'Jeff Duback', 'Kevin Hartman', 'Pat Johnston', 'Mark Simpson', 'Jamie Swanner'])

# Billy (Dec 27, 2026): 2022 Women final Top 15, all 15 cleared (15/15).
# Final 2022 Women #1-#15 = Bella Bixby, Aubrey Kingsbury, Alyssa Naeher, Jane Campbell, Casey Murphy, Adrianna Franch, Phallon Tullis-Joyce, Michelle Betos, Mandy McGlynn, Katie Atkinson, Kaylan Marckese, Katie Fraine, Katelyn Rowland, Ashlyn Harris, Emily Boyd.
# Kaylan Marckese enters the top 15; displaced Cassie Miller leaves it.
# 2022 Women Consider: Cassie Miller, Abby Smith, Jalen Tompkins, Kelsey Daugherty, Cosette Morche, Shae Yanez, Carly Nelson (kept in checked.json notes). Supersedes earlier 2022 Women overrides.
_w2022_final_prev = ['Bella Bixby', 'Aubrey Kingsbury', 'Alyssa Naeher', 'Jane Campbell', 'Casey Murphy', 'Adrianna Franch', 'Phallon Tullis-Joyce', 'Michelle Betos', 'Mandy McGlynn', 'Katie Atkinson', 'Ashlyn Harris', 'Katie Fraine', 'Emily Boyd', 'Katelyn Rowland', 'Cassie Miller']
_w2022_final = ['Bella Bixby', 'Aubrey Kingsbury', 'Alyssa Naeher', 'Jane Campbell', 'Casey Murphy', 'Adrianna Franch', 'Phallon Tullis-Joyce', 'Michelle Betos', 'Mandy McGlynn', 'Katie Atkinson', 'Kaylan Marckese', 'Katie Fraine', 'Katelyn Rowland', 'Ashlyn Harris', 'Emily Boyd']
assert len(_w2022_final) == 15 and len(set(_w2022_final)) == 15
assert 2022 in won_recent and 2022 not in won_hist
assert [s[2] for s in won_recent[2022]] in (_w2022_final_prev, _w2022_final), won_recent[2022]
won_recent[2022] = [(None, None, n) for n in _w2022_final]

# Billy (Dec 27, 2026): add Nick Riggio to Men's Consider for every year 1947-1964 inclusive (t706u).
# Appended to existing notes in checked.json "notes" -> "men"; 1960 and 1961 previously had no Consider note.
# Rankings, cleared status, discontinuityCleared, and injured unchanged. Supersedes earlier Consider-clearing overrides for these years only as to Nick Riggio.

# Billy (Dec 27, 2026): 1965 Men final Top 15, all 15 cleared (15/15).
# Final 1965 Men #1-#15 = Victor Gerley, Uwe Schwart, Gary DeLong, Nick Riggio, Hank Noga, Paul Freitag, Sandy Feher, Joe Machnik, Dave Robben, Dave Wilson, Timothy Tarpley, Frank Mangiola, John Petronis, Thomas Allen, Don Brennan.
# Nick Riggio, Hank Noga, Dave Robben, Dave Wilson, Timothy Tarpley, Frank Mangiola and John Petronis enter the top 15; displaced John Cotton, Mike Spinello, Mike Ivanow, John Garrison, George Scipione, Ted Isaacson and Gerald Vredenburgh
# leave it. 1965 Men Consider: John Cotton, Mike Spinello, Mike Ivanow, John Garrison, George Scipione, Ted Isaacson, Gerald Vredenburgh, Rob Black, Jim Conley, Ford Brunner, Dave Jokerst, Orest Banach, Nelson Yableski* (kept in checked.json notes). Supersedes earlier 1965 Men overrides.
_set_men_b2(1965,
    ['Victor Gerley', 'Uwe Schwart', 'Gary DeLong', 'Nick Riggio', 'Hank Noga', 'Paul Freitag', 'Sandy Feher', 'Joe Machnik', 'Dave Robben', 'Dave Wilson', 'Timothy Tarpley', 'Frank Mangiola', 'John Petronis', 'Thomas Allen', 'Don Brennan'],
    ['Victor Gerley', 'Uwe Schwart', 'Paul Freitag', 'Gary DeLong', 'Joe Machnik', 'Don Brennan', 'Sandy Feher', 'John Cotton', 'Mike Spinello', 'Thomas Allen', 'Mike Ivanow', 'John Garrison', 'George Scipione', 'Ted Isaacson', 'Gerald Vredenburgh'])

# Billy (Dec 27, 2026, t718u): "put sue wall at 15 and clear her for 1993."
# Sue Wall enters 1993 Women at #15 and is cleared. Maja Hansen (was #15) moves to the 1993 Women Consider note
# (kept in checked.json notes -> women -> "1993"). #1-#14 and all other cleared statuses unchanged.
_w1993s_prev = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Briana Scurry', 'Jen Mead',
     'Shelley Finger', 'Skye Eddy', 'Karen Romero', 'Erin Fahey', 'Tracy Noonan', 'Jen Grissinger', 'Janine Szpara',
     'Maja Hansen']
_w1993s_new = ['Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Amy Griffin', 'Karen Richter', 'Briana Scurry', 'Jen Mead',
     'Shelley Finger', 'Skye Eddy', 'Karen Romero', 'Erin Fahey', 'Tracy Noonan', 'Jen Grissinger', 'Janine Szpara',
     'Sue Wall']
assert len(_w1993s_new) == 15 and len(set(_w1993s_new)) == 15
assert 1993 in won_hist, sorted(won_hist)
assert won_hist[1993] in (_w1993s_prev, _w1993s_new), won_hist[1993]
won_hist[1993] = list(_w1993s_new)

# Billy (Dec 28, 2026): 1973 Men final Top 15, all 15 cleared (15/15).
# Final 1973 Men #1-#15 = Bob Rigby, Mike Winter, Mike Ivanow, Norm Wingert, Shep Messing, Tony DiCicco, Dave Jokerst, Mickey Cohen, Bill Nuttall,
# Frank Tusinski, Kurt Kuykendall, George Taratsides, Alan Mayer, Pete Mannos, Gary Allison.
# Tony DiCicco, Kurt Kuykendall, George Taratsides and Pete Mannos enter the top 15; displaced Chuck Zorumski, Bruce Arena, Jim May and Gene DuChateau
# move to the 1973 Men Consider note: Chuck Zorumski, Bruce Arena, Jim May, Gene DuChateau, Arnie Mausser, Bill Mishalow, Bob Stetler, Matt Weiss, John Grasser
# (kept in checked.json notes -> men -> "1973"). Supersedes earlier 1973 Men overrides.
_set_men_b2(1973,
    ['Bob Rigby', 'Mike Winter', 'Mike Ivanow', 'Norm Wingert', 'Shep Messing', 'Tony DiCicco', 'Dave Jokerst', 'Mickey Cohen',
     'Bill Nuttall', 'Frank Tusinski', 'Kurt Kuykendall', 'George Taratsides', 'Alan Mayer', 'Pete Mannos', 'Gary Allison'],
    ['Bob Rigby', 'Mike Winter', 'Mike Ivanow', 'Norm Wingert', 'Shep Messing', 'Gary Allison', 'Dave Jokerst', 'Mickey Cohen',
     'Bill Nuttall', 'Alan Mayer', 'Bruce Arena', 'Chuck Zorumski', 'Frank Tusinski', 'Jim May', 'Gene DuChateau'])

# Billy (Dec 28, 2026): 2009 Men final Top 15, all 15 cleared (15/15).
# Final 2009 Men #1-#15 = Tim Howard, Brad Friedel, Brad Guzan, Nick Rimando, Marcus Hahnemann, Zach Thornton, Jon Busch, Troy Perkins,
# Kasey Keller, Joe Cannon, Matt Reis, Kevin Hartman, Luis Robles, David Yelldell, Matt Pickens.
# Luis Robles (2009 Men Consider note) and David Yelldell enter the top 15; displaced Andy Gruenebaum (was #13) and Will Hesmer (was #15)
# move to the front of the 2009 Men Consider note: Will Hesmer, Andy Gruenebaum, Dan Kennedy, Steve Clark, Bill Hamid, Stefan Frei
# (kept in checked.json notes -> men -> "2009"). Dan Kennedy gets the 2009 injury icon (checked.json injured -> men -> "2009").
# Supersedes earlier 2009 Men overrides.
_set_men_b2(2009,
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Nick Rimando', 'Marcus Hahnemann', 'Zach Thornton', 'Jon Busch', 'Troy Perkins',
     'Kasey Keller', 'Joe Cannon', 'Matt Reis', 'Kevin Hartman', 'Luis Robles', 'David Yelldell', 'Matt Pickens'],
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Nick Rimando', 'Marcus Hahnemann', 'Zach Thornton', 'Jon Busch', 'Kasey Keller',
     'Joe Cannon', 'Matt Reis', 'Kevin Hartman', 'Matt Pickens', 'Andy Gruenebaum', 'Troy Perkins', 'Will Hesmer'])

# Billy (Dec 28, 2026): 2017 Women final Top 15, all 15 cleared (15/15).
# Final 2017 Women #1-#15 = Alyssa Naeher, Ashlyn Harris, Adrianna Franch, Haley Kopmeyer, Nicole Barnhart, Jane Campbell,
# Katelyn Rowland, Aubrey Kingsbury, Michelle Betos, Abby Smith, Alyssa Giannetti, Brittany Cameron, Katie Fraine,
# Bryane Heaberlin, Sammy Jo Prudhomme.
# Jane Campbell, Katelyn Rowland, Alyssa Giannetti, Bryane Heaberlin and Sammy Jo Prudhomme (2017 Women Consider note) enter the top 15;
# displaced Libby Stout (was #8), Didi Haracic (was #11), Adelaide Gay (was #12), Lindsey Harris (was #13) and Rebecca Ritchie (was #15)
# move to the front of the 2017 Women Consider note: Libby Stout, Didi Haracic, Adelaide Gay, Lindsey Harris, Rebecca Ritchie,
# Audrey Baldwin, Brett Maron, Megan Dorsey, Kelsey Wys, Christina Dineson, Michele Dalton, Caroline Casey, Cat Parkhill,
# Ashley Thompson, Megan Kufeld, Emily Armstrong, Emily Boyd (kept in checked.json notes -> women -> "2017").
# Kelsey Wys gets the 2017 injury icon (checked.json injured -> women -> "2017", alongside Hope Solo).
# Supersedes earlier 2017 Women overrides.
_w2017f_prev = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Nicole Barnhart', 'Michelle Betos', 'Aubrey Kingsbury', 'Libby Stout', 'Brittany Cameron', 'Abby Smith', 'Didi Haracic', 'Adelaide Gay', 'Lindsey Harris', 'Katie Fraine', 'Rebecca Ritchie']
_w2017f_new = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Nicole Barnhart', 'Jane Campbell', 'Katelyn Rowland', 'Aubrey Kingsbury', 'Michelle Betos', 'Abby Smith', 'Alyssa Giannetti', 'Brittany Cameron', 'Katie Fraine', 'Bryane Heaberlin', 'Sammy Jo Prudhomme']
assert len(_w2017f_new) == 15 and len(set(_w2017f_new)) == 15
assert 2017 in won_recent, sorted(won_recent)
assert [s_[2] for s_ in won_recent[2017]] in (_w2017f_prev, _w2017f_new), won_recent[2017]
won_recent[2017] = [(None, None, n) for n in _w2017f_new]

# Billy (Dec 28, 2026): 2011 Men final Top 15, all 15 cleared (15/15).
# Final 2011 Men #1-#15 = Tim Howard, Brad Friedel, Brad Guzan, Nick Rimando, David Yelldell, Marcus Hahnemann, Troy Perkins,
# Dan Kennedy, Matt Pickens, Jon Busch, Tally Hall, Kevin Hartman, Kasey Keller, Luis Robles, Sean Johnson.
# David Yelldell, Marcus Hahnemann, Luis Robles and Sean Johnson (2011 Men Consider note) enter the top 15;
# displaced Bill Hamid (was #10), Will Hesmer (was #9), Joe Cannon (was #15) and Matt Reis (was #14)
# move to the front of the 2011 Men Consider note: Bill Hamid, Will Hesmer, Joe Cannon, Matt Reis, Steve Clark, Brad Knighton
# (kept in checked.json notes -> men -> "2011"). Zach Thornton gets the 2011 injury icon (checked.json injured -> men -> "2011").
# Supersedes earlier 2011 Men overrides.
_set_men_b2(2011,
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Nick Rimando', 'David Yelldell', 'Marcus Hahnemann', 'Troy Perkins',
     'Dan Kennedy', 'Matt Pickens', 'Jon Busch', 'Tally Hall', 'Kevin Hartman', 'Kasey Keller', 'Luis Robles', 'Sean Johnson'],
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Kasey Keller', 'Nick Rimando', 'Tally Hall', 'Kevin Hartman', 'Matt Pickens',
     'Will Hesmer', 'Bill Hamid', 'Dan Kennedy', 'Jon Busch', 'Troy Perkins', 'Matt Reis', 'Joe Cannon'])

# Billy (Dec 28, 2026): 2010 Men final Top 15, all 15 cleared (15/15).
# Final 2010 Men #1-#15 = Tim Howard, Brad Friedel, Brad Guzan, Marcus Hahnemann, Nick Rimando, Troy Perkins, Kevin Hartman,
# Jon Busch, Matt Pickens, David Yelldell, Kasey Keller, Will Hesmer, Zach Thornton, Sean Johnson, Bill Hamid.
# David Yelldell enters the top 15 at #10; displaced Steve Clark (was #15)
# moves to the front of the 2010 Men Consider note: Steve Clark (kept in checked.json notes -> men -> "2010").
# Supersedes earlier 2010 Men overrides.
_set_men_b2(2010,
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Marcus Hahnemann', 'Nick Rimando', 'Troy Perkins', 'Kevin Hartman',
     'Jon Busch', 'Matt Pickens', 'David Yelldell', 'Kasey Keller', 'Will Hesmer', 'Zach Thornton', 'Sean Johnson', 'Bill Hamid'],
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Marcus Hahnemann', 'Nick Rimando', 'Troy Perkins', 'Kevin Hartman',
     'Jon Busch', 'Matt Pickens', 'Will Hesmer', 'Kasey Keller', 'Zach Thornton', 'Sean Johnson', 'Bill Hamid', 'Steve Clark'])

# Billy (Dec 28, 2026, t741u): 1992 Men move Marcus Hahnemann off #10 to the bottom of 1992 Consider;
# #11-#15 move up to #10-#14; Scott Garlick (1992 Men Consider note) in at #15. Checked status unchanged.
# Supersedes earlier 1992 Men overrides.
_set_men_b2(1992,
    ['Tony Meola', 'Kasey Keller', 'Mark Dodd', 'Brad Friedel', 'Juergen Sommer', 'Mark Dougherty', 'Ian Feuer', 'Victor Nogueira', 'Nicky Broujos', 'Jeff Duback', 'Jamie Swanner', 'Pat Johnston', 'Mark Simpson', 'Kevin Hartman', 'Scott Garlick'],
    ['Tony Meola', 'Kasey Keller', 'Mark Dodd', 'Brad Friedel', 'Juergen Sommer', 'Mark Dougherty', 'Ian Feuer', 'Victor Nogueira', 'Nicky Broujos', 'Marcus Hahnemann', 'Jeff Duback', 'Jamie Swanner', 'Pat Johnston', 'Mark Simpson', 'Kevin Hartman'])

# Billy (Dec 28, 2026): 1993 Men final Top 15, all 15 cleared (15/15).
# Final 1993 Men #1-#15 = Tony Meola, Brad Friedel, Kasey Keller, Juergen Sommer, Mark Dodd, Mark Dougherty, Ian Feuer,
# Jim St. Andre, Victor Nogueira, Jamie Swanner, Nicky Broujos, Joe Papaleo, Jim Gorsek, Bill Andracki, Kris Peat.
# Jim St. Andre, Joe Papaleo, Jim Gorsek and Kris Peat enter the top 15;
# displaced Tim Deck (was #15) moves to the front of the 1993 Men Consider note.
# Billy dropped Jeff Duback (was #14), Pat Johnston (was #10), Matt Reis, Matthew Olson and Justin Bryant for 1993 only.
# 1993 Men Consider note: Tim Deck, Bo Oshoniyi, Marcus Hahnemann, Zach Thornton, P.J. Johns, Tony Pierce, Jeff Causey,
# Kyle Krpata, Mike Ammann, Dusty Hudock, Joe Cannon, Kevin Hartman, Tom Presthus (kept in checked.json notes -> men -> "1993").
# Mark Simpson (was #13) gets the 1993 injury icon (checked.json injured -> men -> "1993").
# Supersedes earlier 1993 Men overrides.
_set_men_b2(1993,
    ['Tony Meola', 'Brad Friedel', 'Kasey Keller', 'Juergen Sommer', 'Mark Dodd', 'Mark Dougherty', 'Ian Feuer',
     'Jim St. Andre', 'Victor Nogueira', 'Jamie Swanner', 'Nicky Broujos', 'Joe Papaleo', 'Jim Gorsek', 'Bill Andracki', 'Kris Peat'],
    ['Tony Meola', 'Brad Friedel', 'Kasey Keller', 'Juergen Sommer', 'Mark Dodd', 'Mark Dougherty', 'Ian Feuer',
     'Nicky Broujos', 'Bill Andracki', 'Pat Johnston', 'Victor Nogueira', 'Jamie Swanner', 'Mark Simpson', 'Jeff Duback', 'Tim Deck'])

# Billy (Dec 28, 2026, t754u): 1990 Men final Top 15, all 15 cleared (15/15).
# Final 1990 Men #1-#15 = Tony Meola, Kasey Keller, David Vanole, Mark Dodd, Dale Caya, Arnie Mausser, Mark White,
# Winston DuBose, Anton Nistl, Mark Dougherty, Jeff Duback, Nicky Broujos, Mark Simpson, Pat Johnston, Dragan Radovich.
# Dale Caya, Arnie Mausser, Winston DuBose, Anton Nistl, Mark Dougherty and Mark Simpson enter the top 15;
# displaced Victor Nogueira (was #9), Jamie Swanner (was #10), Joe Papaleo (was #11), P.J. Johns (was #12),
# Scott Manning (was #13) and Charles Arndt (was #14) move to the 1990 Men Consider note.
# Billy (t755u): "you don't need 16+ actually" - the other 16+ candidates from the ranking tool are not added to Consider.
# 1990 Men Consider note: Juergen Sommer, Jamie Swanner, Victor Nogueira, Charles Arndt, Joe Papaleo, David Brcic,
# P.J. Johns, Scott Manning, Brad Friedel, Marcus Hahnemann (kept in checked.json notes -> men -> "1990").
# Supersedes earlier 1990 Men overrides.
_set_men_b2(1990,
    ['Tony Meola', 'Kasey Keller', 'David Vanole', 'Mark Dodd', 'Dale Caya', 'Arnie Mausser', 'Mark White',
     'Winston DuBose', 'Anton Nistl', 'Mark Dougherty', 'Jeff Duback', 'Nicky Broujos', 'Mark Simpson', 'Pat Johnston', 'Dragan Radovich'],
    ['Tony Meola', 'Kasey Keller', 'David Vanole', 'Mark Dodd', 'Nicky Broujos', 'Jeff Duback', 'Mark White',
     'Pat Johnston', 'Victor Nogueira', 'Jamie Swanner', 'Joe Papaleo', 'P.J. Johns', 'Scott Manning', 'Charles Arndt', 'Dragan Radovich'])

# 1964 Men (Billy, Dec 28, 2026, t760u, slider ranking tool): final #1-#15 = Uwe Schwart, Victor Gerley, Helmut Michel,
# Nick Riggio, Gary DeLong, Hank Noga, Heinz Grett, Dave Robben, Sandy Feher, Dave Wilson, Leroy Franks, Roger Rupp,
# Timothy Tarpley, Frank Mangiola, Walter Kopczuk. All 15 cleared.
# Helmut Michel, Nick Riggio, Heinz Grett, Dave Wilson, Leroy Franks, Roger Rupp and Walter Kopczuk (1964 Men Consider)
# enter the top 15; displaced Paul Freitag (was #3), Joe Machnik (was #7), Bob Johnson (was #9), Mike Spinello (was #12),
# Charlie Toth (was #13), John Garrison (was #14) and Robert Levering (was #15) move to the 1964 Men Consider note,
# ahead of the remaining Consider keepers (kept in checked.json notes -> men -> "1964").
# Supersedes the Dec 23, 2026 1964 Men override.
_set_men_b2(1964,
    ['Uwe Schwart', 'Victor Gerley', 'Helmut Michel', 'Nick Riggio', 'Gary DeLong', 'Hank Noga', 'Heinz Grett',
     'Dave Robben', 'Sandy Feher', 'Dave Wilson', 'Leroy Franks', 'Roger Rupp', 'Timothy Tarpley', 'Frank Mangiola',
     'Walter Kopczuk'],
    ['Uwe Schwart', 'Victor Gerley', 'Paul Freitag', 'Hank Noga', 'Gary DeLong', 'Sandy Feher', 'Joe Machnik',
     'Timothy Tarpley', 'Bob Johnson', 'Frank Mangiola', 'Dave Robben', 'Mike Spinello', 'Charlie Toth',
     'John Garrison', 'Robert Levering'])

# 1989 Men (Billy, Dec 28, 2026, t764u, slider ranking tool): final #1-#15 = Tony Meola, David Vanole, Jeff Duback,
# Winston DuBose, Arnie Mausser, Mark Dodd, Kasey Keller, Dale Caya, Mark Dougherty, Tim Harris, Dragan Radovich,
# Anton Nistl, David Brcic, Victor Nogueira, Nicky Broujos. All 15 cleared.
# Mark Dodd, Dale Caya, Dragan Radovich and David Brcic (1989 Men Consider note) and Nicky Broujos (unlisted) enter the
# top 15; displaced Pat Johnston (was #9), Lou Cioffi (was #10), Scott Manning (was #13), Jamie Swanner (was #14) and
# P.J. Johns (was #15) move to the 1989 Men Consider note, ahead of the remaining Consider keepers (kept in
# checked.json notes -> men -> "1989").
_set_men_b2(1989,
    ['Tony Meola', 'David Vanole', 'Jeff Duback', 'Winston DuBose', 'Arnie Mausser', 'Mark Dodd', 'Kasey Keller',
     'Dale Caya', 'Mark Dougherty', 'Tim Harris', 'Dragan Radovich', 'Anton Nistl', 'David Brcic', 'Victor Nogueira',
     'Nicky Broujos'],
    ['Tony Meola', 'David Vanole', 'Jeff Duback', 'Winston DuBose', 'Victor Nogueira', 'Arnie Mausser',
     'Mark Dougherty', 'Tim Harris', 'Pat Johnston', 'Lou Cioffi', 'Kasey Keller', 'Anton Nistl', 'Scott Manning',
     'Jamie Swanner', 'P.J. Johns'])

# 1988 Men (Billy, Dec 28, 2026): final #1-#15 = David Vanole, Tony Meola, Jeff Duback, Winston DuBose,
# Jamie Swanner, Arnie Mausser, David Brcic, Victor Nogueira, Mark Dodd, Stephen Fuchs, Tim Harris,
# Dale Caya, Alan Mayer, Jim Gorsek, Joe Papaleo. All 15 cleared.
# Mark Dodd and Tim Harris (previously unchecked in the top 15), Stephen Fuchs, Dale Caya and Joe Papaleo
# (1988 Men Consider note) and Alan Mayer (unlisted) enter #9-#15; displaced P.J. Johns (was #10),
# Kasey Keller (was #11), Charles Arndt (was #12) and Dragan Radovich (was #15) move to the 1988 Men
# Consider note (kept in checked.json notes -> men -> "1988").
_set_men_b2(1988,
    ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Jamie Swanner', 'Arnie Mausser',
     'David Brcic', 'Victor Nogueira', 'Mark Dodd', 'Stephen Fuchs', 'Tim Harris', 'Dale Caya',
     'Alan Mayer', 'Jim Gorsek', 'Joe Papaleo'],
    ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Jamie Swanner', 'Arnie Mausser',
     'David Brcic', 'Victor Nogueira', 'Jim Gorsek', 'P.J. Johns', 'Kasey Keller', 'Charles Arndt',
     'Mark Dodd', 'Tim Harris', 'Dragan Radovich'])

# 1991 Men (Billy, Dec 28, 2026): final #1-#15 = Tony Meola, Mark Dodd, Kasey Keller, Brad Friedel,
# Nicky Broujos, Jeff Duback, Pat Johnston, David Vanole, Mark Dougherty, Steve Powers, Juergen Sommer,
# Mark White, Arnie Mausser, Winston DuBose, Victor Nogueira. All 15 cleared.
# Mark Dougherty, Steve Powers, Arnie Mausser and Winston DuBose (unlisted) and Mark White (1991 Men Consider note)
# enter #9-#15; displaced Jamie Swanner (was #10), Jim Gorsek (was #11), P.J. Johns (was #12),
# Mark Simpson (was #13) and Tony Pierce (was #14) move to the 1991 Men Consider note, with Charles Arndt and
# Dale Caya (checked against the cutoff) ahead of the remaining Consider keepers (kept in checked.json
# notes -> men -> "1991"). Supersedes the Dec 22, 2026 1991 Men override.
_set_men_b2(1991,
    ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Nicky Broujos', 'Jeff Duback',
     'Pat Johnston', 'David Vanole', 'Mark Dougherty', 'Steve Powers', 'Juergen Sommer', 'Mark White',
     'Arnie Mausser', 'Winston DuBose', 'Victor Nogueira'],
    ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Nicky Broujos', 'Jeff Duback',
     'Pat Johnston', 'David Vanole', 'Victor Nogueira', 'Jamie Swanner', 'Jim Gorsek', 'P.J. Johns',
     'Mark Simpson', 'Tony Pierce', 'Juergen Sommer'])

# Billy (Dec 28, 2026, t766u): "also robert burkhardt is bob burkard."
# Permanent merge across all years into "Bob Burkard" (Encyclopedia #47). Keep the higher-ranked entry if both
# appear in the same year. The duplicate stub card #469 was removed from encyclopedia-extra.json, and duplicate
# Consider entries were removed from checked.json for 1942, 1943 and 1944 (Bob Burkard is already in those top 15s).
def _merge_burkard(rows):
    out = []
    seen = set()
    best = {}
    for r in rows:
        if r['name'] in ('Robert Burkhardt', 'Bob Burkard'):
            y = r['year']
            best[y] = min(best.get(y, r['rank']), r['rank'])
    by_y = {}
    for r in rows:
        by_y.setdefault(r['year'], []).append(r)
    changed = {r['year'] for r in rows if r['name'] == 'Robert Burkhardt'}
    for y in changed:
        kept = []
        for r in sorted(by_y[y], key=lambda r: r['rank']):
            if r['name'] in ('Robert Burkhardt', 'Bob Burkard'):
                if y in seen:
                    continue
                seen.add(y)
                r = dict(r, name='Bob Burkard')
            kept.append(dict(r, rank=len(kept) + 1))
        by_y[y] = kept
    emitted = set()
    for r in rows:
        y = r['year']
        if y not in changed:
            out.append(r)
        elif y not in emitted:
            out.extend(by_y[y])
            emitted.add(y)
    return out

men = _merge_burkard(men)
for _y in list(by_year):
    by_year[_y] = _merge_burkard(by_year[_y])

# 1945 Men (Billy, Dec 28, 2026): final #1-#15 = Steve Rozbora, Joe Silovsky, Gil Schuerholz, Joe Myshko,
# George Davis, Stanley Chesney, Chuck Tengler, Albert Di'Orio, Phil Newman, Walter Romanowicz, Tony Almeida,
# Bob Burkard, Frank Borghi, Tom Tyree, Al Jackson. All 15 cleared (15/15).
# Joe Myshko, Albert Di'Orio, Phil Newman and Tony Almeida (1945 Men Consider note), Stanley Chesney, Tom Tyree and
# Al Jackson (unlisted) enter the list. Billy removed Gene Olaff, Archie Strimel, Stan Rogala, Bob Yingling and
# John Bryndza from 1945 for wartime service, and dropped Steve Wisniewski*; the 1945 Men Consider note is now empty
# (checked.json notes -> men -> "1945" = ""). Applied after the Burkhardt/Burkard merge and the earlier 1945 steps.
_m1945f_prev = ['Joe Silovsky', 'Walter Romanowicz', 'Gene Olaff', 'Steve Rozbora', 'Gil Schuerholz', 'Bob Burkard',
               'Archie Strimel', 'John Bryndza', 'George Davis', 'Chuck Tengler', 'Stan Rogala', 'Frank Borghi']
_m1945f_new = ['Steve Rozbora', 'Joe Silovsky', 'Gil Schuerholz', 'Joe Myshko', 'George Davis', 'Stanley Chesney',
               'Chuck Tengler', "Albert Di'Orio", 'Phil Newman', 'Walter Romanowicz', 'Tony Almeida', 'Bob Burkard',
               'Frank Borghi', 'Tom Tyree', 'Al Jackson']
assert len(_m1945f_new) == 15 and len(set(_m1945f_new)) == 15
_idx1945f = [i for i, r in enumerate(men) if r['year'] == 1945]
assert _idx1945f and _idx1945f == list(range(_idx1945f[0], _idx1945f[-1] + 1)), _idx1945f
_cur1945f = [men[i]['name'] for i in sorted(_idx1945f, key=lambda i: men[i]['rank'])]
assert _cur1945f in (_m1945f_prev, _m1945f_new), _cur1945f
by_year[1945] = [{'year': 1945, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1945f_new)]
men[_idx1945f[0]:_idx1945f[-1] + 1] = by_year[1945]

# Billy (Dec 28, 2026, t767u): drop Steve Wisniewski and Herman Schmidtke from years before 1944.
# Removed Herman Schmidtke* from 1941 Men Consider (checked.json). Neither was in a pre-1944 top 15.
# Steve Wisniewski remains in 1945, 1946 and 1950 Consider.

# 1963 Men (Billy, Dec 28, 2026): final #1-#15 = Uwe Schwart, Helmut Michel, Hank Noga, Leroy Franks, Heinz Grett,
# Dan Bell, Dave Wilson, Stephen Daar, Dave Robben, Roger Curylo, Don Malinowski, Nick Riggio, Sandy Feher,
# Gary DeLong, Roger Rupp. All 15 cleared (15/15).
# Dave Wilson, Stephen Daar and Nick Riggio enter the list; Paul Freitag, Victor Gerley and Joe Machnik move to the
# 1963 Men Consider note. Billy dropped Frank Borghi (not playing in 1963); "Donald Bell" in 1963 Consider was a
# duplicate of Dan Bell and is dropped; Frank Martinez* and Louis Talarico are held out pending a nationality check.
# checked.json notes -> men -> "1963" = "Kevin O'Connell, Victor Gerley, Paul Freitag, Joe Machnik, Bob Johnson,
# Walter Kopczuk, Richard Trout, Ken Eklund, Timothy Tarpley, David Meyers".
_m1963f_prev = ['Uwe Schwart', 'Helmut Michel', 'Hank Noga', 'Dave Robben', 'Leroy Franks', 'Don Malinowski',
               'Heinz Grett', 'Roger Curylo', 'Paul Freitag', 'Gary DeLong', 'Roger Rupp', 'Dan Bell',
               'Victor Gerley', 'Sandy Feher', 'Joe Machnik']
_m1963f_new = ['Uwe Schwart', 'Helmut Michel', 'Hank Noga', 'Leroy Franks', 'Heinz Grett', 'Dan Bell',
               'Dave Wilson', 'Stephen Daar', 'Dave Robben', 'Roger Curylo', 'Don Malinowski', 'Nick Riggio',
               'Sandy Feher', 'Gary DeLong', 'Roger Rupp']
assert len(_m1963f_new) == 15 and len(set(_m1963f_new)) == 15
_idx1963f = [i for i, r in enumerate(men) if r['year'] == 1963]
assert _idx1963f and _idx1963f == list(range(_idx1963f[0], _idx1963f[-1] + 1)), _idx1963f
_cur1963f = [men[i]['name'] for i in sorted(_idx1963f, key=lambda i: men[i]['rank'])]
assert _cur1963f in (_m1963f_prev, _m1963f_new), _cur1963f
by_year[1963] = [{'year': 1963, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1963f_new)]
men[_idx1963f[0]:_idx1963f[-1] + 1] = by_year[1963]

# 2018 Women (Billy, Dec 28, 2026): final #1-#15 = Alyssa Naeher, Ashlyn Harris, Jane Campbell, Adrianna Franch,
# Aubrey Kingsbury, Abby Smith, Michelle Betos, Katie Fraine, Bryane Heaberlin, Haley Kopmeyer, Lindsey Harris,
# Britt Eckerstrom, Katelyn Rowland, Nicole Barnhart, Casey Murphy. All 15 cleared (15/15).
# Katelyn Rowland (2018 Women Consider note) and Casey Murphy (unlisted) enter #13 and #15; Nicole Barnhart moves
# from #13 to #14. Displaced Adelaide Gay (was #14) moves to the front of the 2018 Women Consider note:
# Adelaide Gay, Emily Dolan, Megan Dorsey, Audrey Baldwin, Hannah Seabert, Kaylie Collins, Emily Armstrong
# (kept in checked.json notes -> women -> "2018"). Billy (t128u): drop Didi Haracic from 2018 and on, as she
# started playing for Bosnia and Herzegovina - Didi Haracic (was #15) is dropped, not moved to Consider.
# She was not in any later women's top 15 or Consider note. Supersedes the Dec 21, 2026 2018 Women override.
_w2018f_prev = ['Alyssa Naeher', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Aubrey Kingsbury', 'Abby Smith',
                'Michelle Betos', 'Katie Fraine', 'Bryane Heaberlin', 'Haley Kopmeyer', 'Lindsey Harris',
                'Britt Eckerstrom', 'Nicole Barnhart', 'Adelaide Gay', 'Didi Haracic']
_w2018f_new = ['Alyssa Naeher', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Aubrey Kingsbury', 'Abby Smith',
               'Michelle Betos', 'Katie Fraine', 'Bryane Heaberlin', 'Haley Kopmeyer', 'Lindsey Harris',
               'Britt Eckerstrom', 'Katelyn Rowland', 'Nicole Barnhart', 'Casey Murphy']
assert len(_w2018f_new) == 15 and len(set(_w2018f_new)) == 15
assert 2018 in won_recent, sorted(won_recent)
assert [s_[2] for s_ in won_recent[2018]] in (_w2018f_prev, _w2018f_new), won_recent[2018]
won_recent[2018] = [(None, None, n) for n in _w2018f_new]

# 1985 Men (Billy, Dec 28, 2026): final #1-#15 = Arnie Mausser, Winston DuBose, David Brcic, Jim Gorsek, Tim Harris,
# Jamie Swanner, Alan Mayer, Victor Nogueira, Keith Van Eron, Scott Manning, Ed Gettemeier, Jim Tietjens,
# Randy Phillips, Joe Papaleo, Jim May. All 15 cleared (15/15). #1-#8 unchanged.
# Keith Van Eron, Scott Manning, Jim Tietjens, Randy Phillips, Joe Papaleo and Jim May enter #9, #10, #12, #13, #14
# and #15; Ed Gettemeier moves from #10 to #11. Displaced P.J. Johns (was #9), Lou Cioffi (was #11), David Vanole
# (was #12), Jeff Duback (was #13), Dragan Radovich (was #14) and Mark Dodd (was #15) move to the front of the
# 1985 Men Consider note, followed by the remaining Consider keepers:
# P.J. Johns, Lou Cioffi, David Vanole, Jeff Duback, Dragan Radovich, Mark Dodd, Bob Rigby, Warren Lipka,
# Stephen Fuchs, Billy Phillips, Marine Cano, Pat Johnston (kept in checked.json notes -> men -> "1985").
# Supersedes the Dec 24, 2026 t223u 1985 Men override.
_m1985f_prev = ['Arnie Mausser', 'Winston DuBose', 'David Brcic', 'Jim Gorsek', 'Tim Harris', 'Jamie Swanner',
               'Alan Mayer', 'Victor Nogueira', 'P.J. Johns', 'Ed Gettemeier', 'Lou Cioffi', 'David Vanole',
               'Jeff Duback', 'Dragan Radovich', 'Mark Dodd']
_m1985f_new = ['Arnie Mausser', 'Winston DuBose', 'David Brcic', 'Jim Gorsek', 'Tim Harris', 'Jamie Swanner',
               'Alan Mayer', 'Victor Nogueira', 'Keith Van Eron', 'Scott Manning', 'Ed Gettemeier', 'Jim Tietjens',
               'Randy Phillips', 'Joe Papaleo', 'Jim May']
assert len(_m1985f_new) == 15 and len(set(_m1985f_new)) == 15
_idx1985f = [i for i, r in enumerate(men) if r['year'] == 1985]
assert len(_idx1985f) == 15 and _idx1985f == list(range(_idx1985f[0], _idx1985f[-1] + 1)), _idx1985f
_cur1985f = [men[i]['name'] for i in sorted(_idx1985f, key=lambda i: men[i]['rank'])]
assert _cur1985f in (_m1985f_prev, _m1985f_new), _cur1985f
by_year[1985] = [{'year': 1985, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1985f_new)]
men[_idx1985f[0]:_idx1985f[-1] + 1] = by_year[1985]

# 1967 Men (Billy, Dec 28, 2026): final #1-#15 = Paul Freitag, Mike Ivanow, Gary DeLong, Victor Gerley, Orest Banach,
# Sandy Feher, Dave Robben, Ford Brunner, Mario Jelencovich, Craig Hannas, Ted Isaacson, Rob Black, Jim Conley,
# Mickey Cohen, Joe Baum. All 15 cleared (15/15). #1-#6 unchanged.
# Dave Robben (#7), Ted Isaacson (#11), Rob Black (#12) and Jim Conley (#13) enter from the 1967 Men Consider note;
# Ford Brunner moves from #7 to #8, Mario Jelencovich stays at #9, Craig Hannas from #13 to #10, Mickey Cohen from
# #11 to #14 and Joe Baum from #8 to #15. Displaced Dan Bowler (was #12), Dave Jokerst (was #14) and Tony DiCicco
# (was #15) move to the front of the 1967 Men Consider note, followed by the remaining Consider keepers:
# Dan Bowler, Dave Jokerst, Tony DiCicco, Thomas Allen, Gerald Vredenburgh, Bill Nuttall, Dave Wilson, Ron Mella
# (kept in checked.json notes -> men -> "1967"). Joe Machnik (was #10) is dropped, not moved to Consider, because
# Billy said he was not active in 1967 (t134u). Supersedes the earlier 1967 Men override.
_m1967f_prev = ['Paul Freitag', 'Mike Ivanow', 'Gary DeLong', 'Victor Gerley', 'Orest Banach', 'Sandy Feher',
                'Ford Brunner', 'Joe Baum', 'Mario Jelencovich', 'Joe Machnik', 'Mickey Cohen', 'Dan Bowler',
                'Craig Hannas', 'Dave Jokerst', 'Tony DiCicco']
_m1967f_new = ['Paul Freitag', 'Mike Ivanow', 'Gary DeLong', 'Victor Gerley', 'Orest Banach', 'Sandy Feher',
               'Dave Robben', 'Ford Brunner', 'Mario Jelencovich', 'Craig Hannas', 'Ted Isaacson', 'Rob Black',
               'Jim Conley', 'Mickey Cohen', 'Joe Baum']
assert len(_m1967f_new) == 15 and len(set(_m1967f_new)) == 15
_idx1967f = [i for i, r in enumerate(men) if r['year'] == 1967]
assert len(_idx1967f) == 15 and _idx1967f == list(range(_idx1967f[0], _idx1967f[-1] + 1)), _idx1967f
_cur1967f = [men[i]['name'] for i in sorted(_idx1967f, key=lambda i: men[i]['rank'])]
assert _cur1967f in (_m1967f_prev, _m1967f_new), _cur1967f
by_year[1967] = [{'year': 1967, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1967f_new)]
men[_idx1967f[0]:_idx1967f[-1] + 1] = by_year[1967]

# 1975 Men (Billy, Dec 28, 2026): final #1-#15 = Bob Rigby, Arnie Mausser, Mike Ivanow, Shep Messing, Alan Mayer,
# Bill Nuttall, Gary Allison, Mike Winter, Jim May, Kurt Kuykendall, Norm Wingert, Dave Jokerst, Matt Weiss,
# Mickey Cohen, Tony DiCicco. All 15 cleared (15/15). #1-#14 unchanged.
# Tony DiCicco enters at #15 from the 1975 Men Consider candidates; displaced Pete Mannos (was #15) moves to the
# front of the 1975 Men Consider note, followed by the existing Consider keepers:
# Pete Mannos, Peter Arnautoff, Dragan Radovich, John Grasser, Bill Mishalow, Winston DuBose, Bob Stetler,
# Gene DuChateau, Bruce Arena, Bruce Brown (kept in checked.json notes -> men -> "1975").
_m1975f_prev = ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall',
               'Gary Allison', 'Mike Winter', 'Jim May', 'Kurt Kuykendall', 'Norm Wingert', 'Dave Jokerst',
               'Matt Weiss', 'Mickey Cohen', 'Pete Mannos']
_m1975f_new = ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall',
               'Gary Allison', 'Mike Winter', 'Jim May', 'Kurt Kuykendall', 'Norm Wingert', 'Dave Jokerst',
               'Matt Weiss', 'Mickey Cohen', 'Tony DiCicco']
assert len(_m1975f_new) == 15 and len(set(_m1975f_new)) == 15
_idx1975f = [i for i, r in enumerate(men) if r['year'] == 1975]
assert len(_idx1975f) == 15 and _idx1975f == list(range(_idx1975f[0], _idx1975f[-1] + 1)), _idx1975f
_cur1975f = [men[i]['name'] for i in sorted(_idx1975f, key=lambda i: men[i]['rank'])]
assert _cur1975f in (_m1975f_prev, _m1975f_new), _cur1975f
by_year[1975] = [{'year': 1975, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1975f_new)]
men[_idx1975f[0]:_idx1975f[-1] + 1] = by_year[1975]

# 1976 Men (Billy, Dec 28, 2026): reorder #5-#9 so Gene DuChateau drops a few spots.
# Final #1-#15 = Arnie Mausser, Alan Mayer, Shep Messing, Bob Rigby, Dave Jokerst, Mike Ivanow, Bill Nuttall,
# Bill Mishalow, Gene DuChateau, Norm Wingert, Gary Allison, Bob Stetler, Mickey Cohen, Kurt Kuykendall, Jim May.
# #1-#4 and #10-#15 unchanged. Dave Jokerst #6 -> #5, Mike Ivanow #9 -> #6, Bill Nuttall #8 -> #7,
# Bill Mishalow #7 -> #8, Gene DuChateau #5 -> #9. checked.json for 1976 Men unchanged (all five already cleared).
_m1976f_prev = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Gene DuChateau', 'Dave Jokerst',
                'Bill Mishalow', 'Bill Nuttall', 'Mike Ivanow', 'Norm Wingert', 'Gary Allison', 'Bob Stetler',
                'Mickey Cohen', 'Kurt Kuykendall', 'Jim May']
_m1976f_new = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst', 'Mike Ivanow',
               'Bill Nuttall', 'Bill Mishalow', 'Gene DuChateau', 'Norm Wingert', 'Gary Allison', 'Bob Stetler',
               'Mickey Cohen', 'Kurt Kuykendall', 'Jim May']
assert len(_m1976f_new) == 15 and len(set(_m1976f_new)) == 15
_idx1976f = [i for i, r in enumerate(men) if r['year'] == 1976]
assert len(_idx1976f) == 15 and _idx1976f == list(range(_idx1976f[0], _idx1976f[-1] + 1)), _idx1976f
_cur1976f = [men[i]['name'] for i in sorted(_idx1976f, key=lambda i: men[i]['rank'])]
assert _cur1976f in (_m1976f_prev, _m1976f_new), _cur1976f
by_year[1976] = [{'year': 1976, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1976f_new)]
men[_idx1976f[0]:_idx1976f[-1] + 1] = by_year[1976]


# 1944 Men (Billy, Dec 28, 2026): final #1-#15 = Gene Olaff, Joe Myshko, Gil Schuerholz, George Davis, Steve Rozbora,
# Joe Silovsky, Gene Raboy, Albert Di'Orio, Stanley Chesney, Walter Romanowicz, Chuck Tengler, Eugene Graebner,
# William Matchneer, John Joseph DeMayo Jr., Daniel Carroll. All 15 cleared (15/15).
# Joe Myshko (1944 Men Consider note), Gene Raboy, Eugene Graebner, William Matchneer, John Joseph DeMayo Jr. and
# Daniel Carroll (unlisted) enter the list. Billy said John Bryndza was in the military in 1944 (t139u) and dropped
# Tom Tyree from 1944 (t142u). Archie Strimel, Phil Newman and John Bryndza are recorded as military service in 1944
# (checked.json military -> men -> "1944"); the dropped inactive/military keepers (Archie Strimel, Phil Newman,
# John Bryndza, Stan Rogala, Tony Almeida, Bob Burkard, Tom Tyree) do not go to Consider. The 1944 Men Consider note
# keeps Bob Yingling and Frank Borghi (checked.json notes -> men -> "1944" = "Bob Yingling, Frank Borghi").
# The previous 1944 Men list had 14 keepers; the new list has 15.
_m1944f_prev = ['Joe Silovsky', 'Walter Romanowicz', 'Gil Schuerholz', 'Gene Olaff', 'Steve Rozbora', "Albert Di'Orio", 'Archie Strimel', 'John Bryndza', 'Stanley Chesney', 'Bob Burkard', 'George Davis', 'Chuck Tengler', 'Stan Rogala', 'Phil Newman']
_m1944f_new = ['Gene Olaff', 'Joe Myshko', 'Gil Schuerholz', 'George Davis', 'Steve Rozbora', 'Joe Silovsky', 'Gene Raboy', "Albert Di'Orio", 'Stanley Chesney', 'Walter Romanowicz', 'Chuck Tengler', 'Eugene Graebner', 'William Matchneer', 'John Joseph DeMayo Jr.', 'Daniel Carroll']
assert len(_m1944f_new) == 15 and len(set(_m1944f_new)) == 15
_idx1944f = [i for i, r in enumerate(men) if r['year'] == 1944]
assert _idx1944f and _idx1944f == list(range(_idx1944f[0], _idx1944f[-1] + 1)), _idx1944f
_cur1944f = [men[i]['name'] for i in sorted(_idx1944f, key=lambda i: men[i]['rank'])]
assert _cur1944f in (_m1944f_prev, _m1944f_new), _cur1944f
by_year[1944] = [{'year': 1944, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1944f_new)]
men[_idx1944f[0]:_idx1944f[-1] + 1] = by_year[1944]

# 1922-1928 Men (Billy, Dec 28, 2026): remove "John McClure" (no historical record of a 1920s U.S. goalkeeper
# by that name; distinct from the real ASL keeper Dave McClure, who is untouched). Keepers ranked below him shift up
# one place, and #15 is filled with the first keeper from that year's Men Consider note (checked.json notes -> men):
# 1922-1925 Bobby Geudert, 1926 Arthur Taylor, 1927 Johnny Reder, 1928 Peter Renzulli. The promoted keepers stay
# unchecked. "John McClure" is also removed from the 1929 Men Consider note, from age-team.json and from
# encyclopedia-extra.json (card rank 398).
_mcclure_fill = {1922: 'Bobby Geudert', 1923: 'Bobby Geudert', 1924: 'Bobby Geudert', 1925: 'Bobby Geudert',
                1926: 'Arthur Taylor', 1927: 'Johnny Reder', 1928: 'Peter Renzulli'}
for _y, _fill in _mcclure_fill.items():
    _idx = [i for i, r in enumerate(men) if r['year'] == _y]
    assert len(_idx) == 15 and _idx == list(range(_idx[0], _idx[-1] + 1)), (_y, _idx)
    _cur = [men[i]['name'] for i in sorted(_idx, key=lambda i: men[i]['rank'])]
    if 'John McClure' in _cur:
        _new = [n for n in _cur if n != 'John McClure']
        assert _fill not in _new, (_y, _new)
        _new.append(_fill)
    else:
        _new = _cur
        assert _cur[-1] == _fill and 'John McClure' not in _cur, (_y, _cur)
    assert len(_new) == 15 and len(set(_new)) == 15
    by_year[_y] = [{'year': _y, 'rank': i + 1, 'name': n} for i, n in enumerate(_new)]
    men[_idx[0]:_idx[-1] + 1] = by_year[_y]

# 1983 Men (Billy, Dec 28, 2026): final #1-#15 = Winston DuBose, Arnie Mausser, David Brcic, Victor Nogueira,
# Alan Mayer, Dragan Radovich, Jim Gorsek, Shep Messing, Tad DeLorm, Ed Gettemeier, Randy Phillips, Billy Phillips,
# Scott Manning, Keith Van Eron, Bob Rigby. All 15 cleared (15/15). #1-#3 unchanged.
# Victor Nogueira moves from #7 to #4 and Alan Mayer from #4 to #5 (Billy: "Victor Nogueira #4, Alan Mayer #5");
# Dragan Radovich #6 -> #6, Jim Gorsek #8 -> #7, Bob Rigby #5 -> #15. Shep Messing, Tad DeLorm and Billy Phillips
# (1983 Men Consider note) and Ed Gettemeier (#15), Randy Phillips, Scott Manning and Keith Van Eron (unlisted)
# enter the list. Displaced Lou Cioffi (was #9), Paul Coffee (was #10), David Vanole (was #11), Tim Harris
# (was #12), P.J. Johns (was #13) and Jim May (was #14) move to the 1983 Men Consider note, with #16 Joe Papaleo
# and the remaining Consider keepers:
# Joe Papaleo, Bill Mishalow, Tim Harris, Paul Coffee, Jamie Swanner, Lou Cioffi, P.J. Johns, David Vanole,
# Gary Allison, Skip Gilbert, Jim May (kept in checked.json notes -> men -> "1983").
# Jim Tietjens is recorded as injured in 1983 (February 1983 knee surgery; checked.json injured -> men -> "1983").
# Supersedes the Dec 18/Dec 24, 2026 t108u/t197u 1983 Men override.
_m1983f_prev = ['Winston DuBose', 'Arnie Mausser', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Dragan Radovich',
               'Victor Nogueira', 'Jim Gorsek', 'Lou Cioffi', 'Paul Coffee', 'David Vanole', 'Tim Harris',
               'P.J. Johns', 'Jim May', 'Ed Gettemeier']
_m1983f_new = ['Winston DuBose', 'Arnie Mausser', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Dragan Radovich',
               'Jim Gorsek', 'Shep Messing', 'Tad DeLorm', 'Ed Gettemeier', 'Randy Phillips', 'Billy Phillips',
               'Scott Manning', 'Keith Van Eron', 'Bob Rigby']
assert len(_m1983f_new) == 15 and len(set(_m1983f_new)) == 15
_idx1983f = [i for i, r in enumerate(men) if r['year'] == 1983]
assert len(_idx1983f) == 15 and _idx1983f == list(range(_idx1983f[0], _idx1983f[-1] + 1)), _idx1983f
_cur1983f = [men[i]['name'] for i in sorted(_idx1983f, key=lambda i: men[i]['rank'])]
assert _cur1983f in (_m1983f_prev, _m1983f_new), _cur1983f
by_year[1983] = [{'year': 1983, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1983f_new)]
men[_idx1983f[0]:_idx1983f[-1] + 1] = by_year[1983]

# 1985 Women (Billy, Dec 28, 2026): "monica hall should be bumped up to 7 for 1985".
# Monica Hall moves from #13 to #7. Monica Hall #13 -> #7; Kathleen O’Dell #7 -> #8; Barb Wickstrand #8 -> #9; Mary Harvey #9 -> #10; Lori Kats #10 -> #11; Lori Farber Taylor #11 -> #12; Joan Schockow #12 -> #13.
# No keeper leaves the top 15. Cleared statuses and the 1985 Women Consider note in checked.json are unchanged.
_w1985h2_prev = ['Kim Wyant', 'Ruth Harker', 'Janine Szpara', 'Gina Burrows', 'Tracee Whitley', 'Kim Maslin', 'Kathleen O’Dell', 'Barb Wickstrand', 'Mary Harvey', 'Lori Kats', 'Lori Farber Taylor', 'Joan Schockow', 'Monica Hall', 'Kathy Kostic', 'Jan Holland']
_w1985h2_new = ['Kim Wyant', 'Ruth Harker', 'Janine Szpara', 'Gina Burrows', 'Tracee Whitley', 'Kim Maslin', 'Monica Hall', 'Kathleen O’Dell', 'Barb Wickstrand', 'Mary Harvey', 'Lori Kats', 'Lori Farber Taylor', 'Joan Schockow', 'Kathy Kostic', 'Jan Holland']
assert len(_w1985h2_new) == 15 and len(set(_w1985h2_new)) == 15
assert 1985 in won_hist and 1985 not in won_recent
assert won_hist[1985] in (_w1985h2_prev, _w1985h2_new), won_hist[1985]
won_hist[1985] = list(_w1985h2_new)

# 1983 Women (Billy, Dec 28, 2026): "bump beth huber 1983 down to 6".
# Beth Huber moves from #3 to #6. Kim Wyant #4 -> #3; Lisa Frumhoff #5 -> #4; Ellen Corliss #6 -> #5; Beth Huber #3 -> #6.
# No keeper leaves the top 15. Cleared statuses and the 1983 Women Consider note in checked.json are unchanged.
_w1983h2_prev = ['Joan Schockow', 'Mary Lou Breen', 'Beth Huber', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss', 'Ruth Harker', 'Linda Hilberath', 'Jeanne Paul', "Sue O'Hare", 'Gina Burrows', 'Lori Farber Taylor', 'Monica Hall', 'Robyn Waltz', 'Mary Harvey']
_w1983h2_new = ['Joan Schockow', 'Mary Lou Breen', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss', 'Beth Huber', 'Ruth Harker', 'Linda Hilberath', 'Jeanne Paul', "Sue O'Hare", 'Gina Burrows', 'Lori Farber Taylor', 'Monica Hall', 'Robyn Waltz', 'Mary Harvey']
assert len(_w1983h2_new) == 15 and len(set(_w1983h2_new)) == 15
assert 1983 in won_hist and 1983 not in won_recent
assert won_hist[1983] in (_w1983h2_prev, _w1983h2_new), won_hist[1983]
won_hist[1983] = list(_w1983h2_new)

# 2012 Men (Billy, Dec 28, 2026): reordered through comparison batches; Bill Hamid moves from #5 to #13.
# Dan Kennedy #7 -> #5; Jon Busch #8 -> #6; Andy Gruenebaum #9 -> #7; Joe Cannon #10 -> #8; Kevin Hartman #11 -> #9; Matt Pickens #12 -> #10; Tally Hall #13 -> #11; Troy Perkins #14 -> #12; Bill Hamid #5 -> #13; Sean Johnson #6 -> #14.
# No keeper leaves the top 15. All 15 remain cleared; the 2012 Men Consider note in checked.json is unchanged.
# Supersedes the Dec 22, 2026 2012 Men override.
_m2012h_prev = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Bill Hamid', 'Sean Johnson', 'Dan Kennedy', 'Jon Busch', 'Andy Gruenebaum', 'Joe Cannon', 'Kevin Hartman', 'Matt Pickens', 'Tally Hall', 'Troy Perkins', 'Steve Clark']
_m2012h_new = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Dan Kennedy', 'Jon Busch', 'Andy Gruenebaum', 'Joe Cannon', 'Kevin Hartman', 'Matt Pickens', 'Tally Hall', 'Troy Perkins', 'Bill Hamid', 'Sean Johnson', 'Steve Clark']
assert len(_m2012h_new) == 15 and len(set(_m2012h_new)) == 15 and sorted(_m2012h_new) == sorted(_m2012h_prev)
_idx2012h = [i for i, r in enumerate(men) if r['year'] == 2012]
assert len(_idx2012h) == 15 and _idx2012h == list(range(_idx2012h[0], _idx2012h[-1] + 1)), _idx2012h
_cur2012h = [men[i]['name'] for i in sorted(_idx2012h, key=lambda i: men[i]['rank'])]
assert _cur2012h in (_m2012h_prev, _m2012h_new), _cur2012h
by_year[2012] = [{'year': 2012, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2012h_new)]
men[_idx2012h[0]:_idx2012h[-1] + 1] = by_year[2012]

# 1984 Women (Billy, Dec 28, 2026): final top 15 from comparison batches; Mary Harvey above Robyn Waltz.
# Lori Kats and Ellen Corliss enter the top 15; Kathleen O’Dell and Gretchen Zigante move to Consider.
# All 15 cleared. Lori Farber Taylor has a 1984 career break in checked.json.
# Supersedes earlier 1984 Women overrides.
_w1984final_prev = ['Kim Wyant', 'Ruth Harker', 'Monica Hall', 'Gina Burrows', 'Tracee Whitley', 'Mary Harvey', 'Kathleen O’Dell', 'Jeanne Paul', 'Robyn Waltz', 'Beth Huber', "Sue O'Hare", 'Gretchen Zigante', 'Linda Hilberath', 'Lisa Frumhoff', 'Joan Schockow']
_w1984final_new = ['Kim Wyant', 'Ruth Harker', 'Monica Hall', 'Gina Burrows', 'Tracee Whitley', 'Lori Kats', 'Joan Schockow', 'Beth Huber', 'Lisa Frumhoff', 'Ellen Corliss', "Sue O'Hare", 'Linda Hilberath', 'Mary Harvey', 'Robyn Waltz', 'Jeanne Paul']
assert len(_w1984final_new) == 15 and len(set(_w1984final_new)) == 15
assert 1984 in won_hist and 1984 not in won_recent
assert won_hist[1984] in (_w1984final_prev, _w1984final_new), won_hist[1984]
won_hist[1984] = list(_w1984final_new)

# Billy (Dec 29, 2026): 1992 Men Top 15; Nicky Broujos moves to #14 and Jeff Duback to #15, both uncleared.
# 1992 Men #1-#15 = Tony Meola, Kasey Keller, Mark Dodd, Brad Friedel, Juergen Sommer, Mark Dougherty,
# Ian Feuer, Victor Nogueira, Bill Andracki, Scott Garlick, Jamie Swanner, Jim St. Andre, P.J. Johns,
# Nicky Broujos, Jeff Duback. #1-#13 remain cleared (13/15).
# Mark Simpson and Kris Peat move to the 1992 Men Consider note; Nicky Broujos is removed from it and Kevin Hartman remains.
# Jeff Duback is removed from the 1992 career break in checked.json; Pat Johnston still has a 1992 career break.
# Supersedes earlier 1992 Men overrides.
# Placed after the 1989-1998 Keller-over-Friedel rule and every other men's step.
_set_men_b2(1992,
    ['Tony Meola', 'Kasey Keller', 'Mark Dodd', 'Brad Friedel', 'Juergen Sommer', 'Mark Dougherty', 'Ian Feuer',
     'Victor Nogueira', 'Bill Andracki', 'Scott Garlick', 'Jamie Swanner', 'Jim St. Andre', 'P.J. Johns',
     'Nicky Broujos', 'Jeff Duback'],
    ['Tony Meola', 'Kasey Keller', 'Mark Dodd', 'Brad Friedel', 'Juergen Sommer', 'Mark Dougherty', 'Ian Feuer',
     'Victor Nogueira', 'Nicky Broujos', 'Jeff Duback', 'Jamie Swanner', 'Pat Johnston', 'Mark Simpson',
     'Kevin Hartman', 'Scott Garlick'])

# Billy (Dec 28, 2026): Stanley Chesney has a 1948 career break in checked.json and is removed from 1948 Men (#6).
# Previous #7-#15 move up to #6-#14; Irving Seymour moves from the 1948 Men Consider note to #15 and stays uncleared.
# #1-#14 remain cleared (14/15). Supersedes earlier 1948 Men overrides.
_set_men_b2(1948,
    ['Frank Borghi', 'Walter Romanowicz', 'Archie Strimel', 'Gene Olaff', 'Joe Silovsky', 'Bob Burkard', 'John Bryndza', 'Gil Schuerholz', 'Bob Yingling', 'Chuck Tengler', 'Joe Myshko', 'Tony Almeida', 'Ted Bondi', 'Al Schaufelberger', 'Irving Seymour'],
    ['Frank Borghi', 'Walter Romanowicz', 'Archie Strimel', 'Gene Olaff', 'Joe Silovsky', 'Stanley Chesney', 'Bob Burkard', 'John Bryndza', 'Gil Schuerholz', 'Bob Yingling', 'Chuck Tengler', 'Joe Myshko', 'Tony Almeida', 'Ted Bondi', 'Al Schaufelberger'])

# 2019 Women (Billy, Dec 28, 2026): reordered #6-#10.
# Britt Eckerstrom #8 -> #6; Haley Kopmeyer #10 -> #7; Bryane Heaberlin stays #8; Nicole Barnhart #6 -> #9; Emily Boyd #9 -> #10.
# No keeper leaves the top 15. #1-#14 remain cleared; #15 Hannah Seabert remains uncleared; Consider remains Casey Murphy.
# Supersedes earlier 2019 Women overrides.
_w2019d_prev = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Nicole Barnhart', 'Bryane Heaberlin', 'Britt Eckerstrom', 'Emily Boyd', 'Haley Kopmeyer', 'Katelyn Rowland', 'Michelle Betos', 'Lindsey Harris', 'Kelsey Wys', 'Hannah Seabert']
_w2019d_new = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Britt Eckerstrom', 'Haley Kopmeyer', 'Bryane Heaberlin', 'Nicole Barnhart', 'Emily Boyd', 'Katelyn Rowland', 'Michelle Betos', 'Lindsey Harris', 'Kelsey Wys', 'Hannah Seabert']
assert len(_w2019d_new) == 15 and len(set(_w2019d_new)) == 15 and sorted(_w2019d_new) == sorted(_w2019d_prev)
assert 2019 in won_recent and 2019 not in won_hist
assert [s[2] for s in won_recent[2019]] in (_w2019d_prev, _w2019d_new), won_recent[2019]
won_recent[2019] = [(None, None, n) for n in _w2019d_new]

# 2007 Women (Billy, Dec 29, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 2007 Women #1-#15 = Hope Solo, Briana Scurry, Nicole Barnhart, Jenni Branam, Kristin Luckenbill,
# Valerie Henderson, Alyssa Naeher, Jillian Loyden, Kati Jo Spisak, Ashlyn Harris, Meghann Burke,
# Cori Alexander, Robyn Jones, Allison Whitworth, Brittany Cameron.
# Kati Jo Spisak moves up to #9 and Brittany Cameron enters from the 2007 Women Consider note at #15;
# displaced Katie Fraine (was #12) moves to the 2007 Women Consider note.
# 2007 Women Consider note: Katie Fraine, Anna Picarelli, Kelsey Davis, Kristin Olsen, Joanna Haig
# (kept in checked.json notes -> women -> "2007"). Supersedes earlier 2007 Women overrides.
_w2007final_prev = ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Valerie Henderson', 'Alyssa Naeher', 'Jillian Loyden', 'Ashlyn Harris', 'Meghann Burke', 'Kati Jo Spisak', 'Katie Fraine', 'Cori Alexander', 'Allison Whitworth', 'Robyn Jones']
_w2007final_new = ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Jenni Branam', 'Kristin Luckenbill', 'Valerie Henderson', 'Alyssa Naeher', 'Jillian Loyden', 'Kati Jo Spisak', 'Ashlyn Harris', 'Meghann Burke', 'Cori Alexander', 'Robyn Jones', 'Allison Whitworth', 'Brittany Cameron']
assert len(_w2007final_new) == 15 and len(set(_w2007final_new)) == 15
assert 2007 in won_recent and 2007 not in won_hist
assert [s[2] for s in won_recent[2007]] in (_w2007final_prev, _w2007final_new), won_recent[2007]
won_recent[2007] = [(None, None, n) for n in _w2007final_new]

# 1986 Men (Billy, Dec 29, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 1986 Men #1-#15 = David Vanole, David Brcic, Victor Nogueira, Alan Mayer, Jamie Swanner, Winston DuBose,
# Jim Gorsek, Arnie Mausser, Keith Van Eron, Tim Harris, Ed Gettemeier, Dragan Radovich, Marine Cano, Lou Cioffi,
# Jeff Duback. Keith Van Eron and Marine Cano enter from the 1986 Men Consider note; P.J. Johns (was #8) and
# Mark Dodd (was #15) move to the 1986 Men Consider note.
# 1986 Men Consider note: Stephen Fuchs, Mark Dodd, Joe Papaleo, P.J. Johns, Scott Manning, Bob Willen,
# Billy Phillips, Pat Johnston (kept in checked.json notes -> men -> "1986"). Supersedes earlier 1986 Men overrides.
# Placed after every other men's step.
_set_men_b2(1986,
    ['David Vanole', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jamie Swanner', 'Winston DuBose', 'Jim Gorsek',
     'Arnie Mausser', 'Keith Van Eron', 'Tim Harris', 'Ed Gettemeier', 'Dragan Radovich', 'Marine Cano', 'Lou Cioffi',
     'Jeff Duback'],
    ['David Vanole', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jamie Swanner', 'Winston DuBose', 'Jim Gorsek',
     'P.J. Johns', 'Arnie Mausser', 'Tim Harris', 'Ed Gettemeier', 'Lou Cioffi', 'Dragan Radovich', 'Jeff Duback',
     'Mark Dodd'])

# 1966 Men (Billy, Dec 29, 2026): "move dave robben up to ... 8 in 1966, leave him uncleared".
# Dave Robben (1966 Men Consider note) enters at #8; previous #8-#14 (John Garrison, Thomas Allen, Ford Brunner,
# Gerald Vredenburgh, Joe Baum, Mickey Cohen, Ted Isaacson) move down one to #9-#15; Jim Conley (was #15) moves to
# the front of the 1966 Men Consider note. Dave Robben stays uncleared; the cleared list is unchanged (7/15).
# 1966 Men Consider note: Jim Conley, Dave Wilson, Dave Jokerst, Rob Black, Mike Spinello, Ron Mella, Bill Nuttall,
# Gil Zamora* (kept in checked.json notes -> men -> "1966"). Supersedes earlier 1966 Men overrides.
_set_men_b2(1966,
    ['Victor Gerley', 'Paul Freitag', 'Gary DeLong', 'Mike Ivanow', 'Sandy Feher', 'Joe Machnik', 'Orest Banach',
     'Dave Robben', 'John Garrison', 'Thomas Allen', 'Ford Brunner', 'Gerald Vredenburgh', 'Joe Baum', 'Mickey Cohen',
     'Ted Isaacson'],
    ['Victor Gerley', 'Paul Freitag', 'Gary DeLong', 'Mike Ivanow', 'Sandy Feher', 'Joe Machnik', 'Orest Banach',
     'John Garrison', 'Thomas Allen', 'Ford Brunner', 'Gerald Vredenburgh', 'Joe Baum', 'Mickey Cohen',
     'Ted Isaacson', 'Jim Conley'])

# 1968 Men (Billy, Dec 29, 2026): "move dave robben up to 10 in 1968 ..., leave him uncleared".
# Dave Robben (1968 Men Consider note) enters at #10; previous #10-#14 (Shep Messing, Bill Nuttall, Craig Hannas,
# Ron Mella, Bruce Parkhill) move down one to #11-#15; Mickey Cohen (was #15) moves to the front of the 1968 Men
# Consider note. Dave Robben stays uncleared; the cleared list is unchanged (9/15).
# 1968 Men Consider note: Mickey Cohen, Ford Brunner, Joe Machnik, Horazio Valdez, Don Copple, Dave Wilson
# (kept in checked.json notes -> men -> "1968"). Supersedes earlier 1968 Men overrides.
_set_men_b2(1968,
    ['Gary DeLong', 'Sandy Feher', 'Victor Gerley', 'Paul Freitag', 'Orest Banach', 'Mario Jelencovich', 'Mike Ivanow',
     'Joe Baum', 'Dave Jokerst', 'Dave Robben', 'Shep Messing', 'Bill Nuttall', 'Craig Hannas', 'Ron Mella',
     'Bruce Parkhill'],
    ['Gary DeLong', 'Sandy Feher', 'Victor Gerley', 'Paul Freitag', 'Orest Banach', 'Mario Jelencovich', 'Mike Ivanow',
     'Joe Baum', 'Dave Jokerst', 'Shep Messing', 'Bill Nuttall', 'Craig Hannas', 'Ron Mella', 'Bruce Parkhill',
     'Mickey Cohen'])

# 1943 Men (Billy, Dec 29, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 1943 Men #1-#15 = Gene Olaff, Gene Raboy, Joe Myshko, Ray Voltz, Albert Di'Orio, Joe Silovsky, Steve Rozbora,
# Stanley Chesney, Gil Schuerholz, George Davis, John Bryndza, Chuck Tengler, Bob Yingling, Phil Newman, Charlie Bedogne.
# Gene Raboy, Joe Myshko, Ray Voltz and Bob Yingling enter from the 1943 Men Consider note; Charlie Bedogne (unlisted) enters at #15.
# Walter Romanowicz (was #3), Bob Burkard (was #12) and Stan Rogala (was #13) move to the 1943 Men Consider note.
# Billy said Archie Strimel was military in 1943 (t175u); he is recorded in checked.json military -> men -> "1943".
# Billy decided "Deyor" (Morgan Strasser GK in the 1943 press) is Albert Di'Orio.
# 1943 Men Consider note: Walter Romanowicz, Samuel Gorsline, Tony Almeida, Bob Burkard, Stan Rogala
# (kept in checked.json notes -> men -> "1943"). The previous 1943 Men list had 14 keepers; the new list has 15.
# Supersedes earlier 1943 Men overrides.
_m1943f_prev = ['Joe Silovsky', 'Gil Schuerholz', 'Walter Romanowicz', 'Gene Olaff', 'Stanley Chesney', 'Steve Rozbora',
               "Albert Di'Orio", 'George Davis', 'Chuck Tengler', 'Archie Strimel', 'John Bryndza', 'Bob Burkard',
               'Stan Rogala', 'Phil Newman']
_m1943f_new = ['Gene Olaff', 'Gene Raboy', 'Joe Myshko', 'Ray Voltz', "Albert Di'Orio", 'Joe Silovsky', 'Steve Rozbora',
               'Stanley Chesney', 'Gil Schuerholz', 'George Davis', 'John Bryndza', 'Chuck Tengler', 'Bob Yingling',
               'Phil Newman', 'Charlie Bedogne']
assert len(_m1943f_new) == 15 and len(set(_m1943f_new)) == 15
_idx1943f = [i for i, r in enumerate(men) if r['year'] == 1943]
assert _idx1943f and _idx1943f == list(range(_idx1943f[0], _idx1943f[-1] + 1)), _idx1943f
_cur1943f = [men[i]['name'] for i in sorted(_idx1943f, key=lambda i: men[i]['rank'])]
assert _cur1943f in (_m1943f_prev, _m1943f_new), _cur1943f
by_year[1943] = [{'year': 1943, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1943f_new)]
men[_idx1943f[0]:_idx1943f[-1] + 1] = by_year[1943]

# 2000 Women (Billy, Dec 29, 2026): new order #1-#8 = Siri Mullinix, Briana Scurry, LaKeysia Beene, Saskia Webber,
# Tracy Noonan, Jaime Pagliarulo, Hope Solo, Jenni Branam; #9-#15 unchanged (Jen Mead, Emily Oleksiuk,
# Kristin Luckenbill, Erin Fahey, Melissa Moore, Rebecca Hornbacher, Janine Szpara). All 15 stay cleared (15/15).
# Supersedes earlier 2000 Women overrides.
_w2000d29_prev = ["Siri Mullinix", "Briana Scurry", "LaKeysia Beene", "Hope Solo", "Jenni Branam", "Saskia Webber", "Tracy Noonan",
     "Jaime Pagliarulo", "Jen Mead", "Emily Oleksiuk", "Kristin Luckenbill", "Erin Fahey", "Melissa Moore", "Rebecca Hornbacher",
     "Janine Szpara"]
_w2000d29_new = ["Siri Mullinix", "Briana Scurry", "LaKeysia Beene", "Saskia Webber", "Tracy Noonan", "Jaime Pagliarulo", "Hope Solo",
     "Jenni Branam", "Jen Mead", "Emily Oleksiuk", "Kristin Luckenbill", "Erin Fahey", "Melissa Moore", "Rebecca Hornbacher",
     "Janine Szpara"]
assert len(_w2000d29_new) == 15 and len(set(_w2000d29_new)) == 15
assert 2000 in won_hist, sorted(won_hist)
assert won_hist[2000] in (_w2000d29_prev, _w2000d29_new), won_hist[2000]
won_hist[2000] = list(_w2000d29_new)

# 2024 Women (Billy, Dec 29, 2026): re-sorted by Billy; 15/15 cleared.
# Final 2024 Women #1-#15 = Aubrey Kingsbury, Mandy McGlynn, Jane Campbell, Alyssa Naeher, Casey Murphy, Katie Atkinson, Claudia Dickey, Katelyn Rowland, Adrianna Franch, Phallon Tullis-Joyce, Shelby Hogan, Samantha Murphy, Cassie Miller, Jordan Silkowitz, Laurel Ivory.
# Adrianna Franch and Laurel Ivory enter; displaced Jalen Tompkins and Halle Mackiewicz move to Consider.
# 2024 Women Consider note: Jalen Tompkins, Halle Mackiewicz, Hillary Beall, Kelsey Daugherty.
# Supersedes earlier 2024 Women overrides.
_w2024d29_prev = ['Aubrey Kingsbury', 'Jane Campbell', 'Casey Murphy', 'Phallon Tullis-Joyce', 'Mandy McGlynn', 'Alyssa Naeher', 'Katie Atkinson', 'Katelyn Rowland', 'Samantha Murphy', 'Cassie Miller', 'Shelby Hogan', 'Jordan Silkowitz', 'Jalen Tompkins', 'Halle Mackiewicz', 'Hillary Beall']
_w2024d29_mid = ['Aubrey Kingsbury', 'Jane Campbell', 'Casey Murphy', 'Mandy McGlynn', 'Alyssa Naeher', 'Katie Atkinson', 'Claudia Dickey', 'Phallon Tullis-Joyce', 'Katelyn Rowland', 'Samantha Murphy', 'Cassie Miller', 'Shelby Hogan', 'Jordan Silkowitz', 'Jalen Tompkins', 'Halle Mackiewicz']
_w2024d29_new = ['Aubrey Kingsbury', 'Mandy McGlynn', 'Jane Campbell', 'Alyssa Naeher', 'Casey Murphy', 'Katie Atkinson', 'Claudia Dickey', 'Katelyn Rowland', 'Adrianna Franch', 'Phallon Tullis-Joyce', 'Shelby Hogan', 'Samantha Murphy', 'Cassie Miller', 'Jordan Silkowitz', 'Laurel Ivory']
assert len(_w2024d29_new) == 15 and len(set(_w2024d29_new)) == 15
assert 2024 in won_recent and 2024 not in won_hist
assert [s[2] for s in won_recent[2024]] in (_w2024d29_prev, _w2024d29_mid, _w2024d29_new), won_recent[2024]
won_recent[2024] = [(None, None, n) for n in _w2024d29_new]
# Permanent values for src/by-year/real-src/age-team.json (women -> name -> year):
#   Katie Atkinson 2024 = [28, "Racing Louisville FC"]
#   Katelyn Rowland 2024 = [30, "Bay FC"]
#   Adrianna Franch 2024 = [34, "Kansas City Current"]
#   Shelby Hogan 2024 = [26, "Portland Thorns FC"]
#   Samantha Murphy 2024 = [27, "Piteå IF"]
#   Cassie Miller 2024 = [29, "Gotham FC"]
#   Laurel Ivory 2024 = [25, "Seattle Reign FC"]
#   Katie Atkinson 2023 = [27, "Racing Louisville FC"]
#   Katelyn Rowland 2023 = [29, "North Carolina Courage"]
#   Cassie Miller 2023 = [28, "Kansas City Current"]

# 1943 Men backfill (Billy, Dec 29, 2026): carry over facts identified in the 1943 Men research.
# Rankings and cleared status unchanged. Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Gene Raboy 1943 = [19, "Brooklyn Wanderers"]
#   Gene Raboy 1944 = [20, "Brooklyn Wanderers"]
#   John Bryndza 1943 = [26, "Brookhattan / Kearny Americans"]
#   John Bryndza 1946 = [29, null]
#   John Bryndza 1947 = [30, "Kearny Scots"]
#   John Bryndza 1948 = [31, "Kearny Scots"]
#   John Bryndza 1949 = [32, null]
#   John Bryndza 1950 = [33, "Kearny Scots"]
#   John Bryndza 1951 = [34, "Kearny Scots"]
#   John Bryndza 1952 = [35, "Kearny Scots"]
#   John Bryndza 1953 = [36, "Kearny Scots"]
#   Chuck Tengler 1943 = [26, "Cleveland"]
#   Chuck Tengler 1944 = [27, "Cleveland"]
#   Gil Schuerholz 1943 = [31, "Baltimore Americans / Baltimore Santa Maria"]
# Birth years: Gene Raboy 1924; John Bryndza 1917 (corrected from the previously implied 1918).

# Cecil Moore (Billy, Dec 29, 2026): Billy confirmed Moore played for Brooklyn Hispano in 1954 and 1955.
# Rankings and cleared status unchanged. Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Cecil Moore 1954 = [28, "Brooklyn Hispano"]
#   Cecil Moore 1955 = [29, "Brooklyn Hispano"]

# Backfill of previously identified facts (Billy, Dec 29, 2026): carry over ages, teams and hometowns already identified in research.
# Rankings and cleared status unchanged. Permanent values for src/by-year/real-src/age-team.json (division -> name -> year):
#   men Winston DuBose 1986 = [31, "Columbus Capitals (indoor)"]
#   men Dragan Radovich 1981 = [25, null]; 1986 = [30, "NY Greek-Americans"]; 1989 = [33, "NY Greek-Americans"]; 1990 = [34, "Brooklyn Italians"]
#   men Matt Pickens 2012 = [30, "Colorado Rapids"]
#   women Haley Kopmeyer 2019 = [29, "Orlando Pride"]
#   women Bryane Heaberlin 2019 = [26, "Frankfurt"]
# Birth year: Dragan Radovich 1956 (Wikipedia, nasljerseys); Robyn Jones 1985.

# 1942 Men (Billy, Dec 29, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 1942 Men #1-#15 = Ray Voltz, Joe Silovsky, Charlie Bedogne, Albert Di'Orio, Stanley Chesney, Gil Schuerholz,
# George Davis, Gene Olaff, Phil Newman, Stan Rogala, John Bryndza, Chuck Tengler, Bob Yingling, Steve Rozbora, Walter Romanowicz.
# Charlie Bedogne and Bob Yingling enter from the 1942 Men Consider note; Walter Romanowicz takes #15 over Bob Burkard.
# Archie Strimel (was #11) and Bob Burkard (was #13) leave the list; Billy gave Archie Strimel military service in 1942.
# Billy said Gene Raboy was in the military in 1942 and 1945 (t197u); Raboy was already military for 1945.
# Both are recorded in checked.json military -> men -> "1942".
# Billy said Joe Myshko was a field player for Delpark in 1942, so he leaves the 1942 Men Consider note.
# 1942 Men Consider note: Bob Burkard (kept in checked.json notes -> men -> "1942").
# Billy said Steve Rozbora played for Prague in 1942, and that Albert Di'Orio was with Morgan Strasser (Morgan) in 1942.
_m1942f_prev = ['Joe Silovsky', 'Ray Voltz', 'Gil Schuerholz', 'Stanley Chesney', 'Walter Romanowicz', 'Gene Olaff', 'Steve Rozbora',
               'George Davis', "Albert Di'Orio", 'Chuck Tengler', 'Archie Strimel', 'John Bryndza', 'Bob Burkard', 'Stan Rogala',
               'Phil Newman']
_m1942f_new = ['Ray Voltz', 'Joe Silovsky', 'Charlie Bedogne', "Albert Di'Orio", 'Stanley Chesney', 'Gil Schuerholz', 'George Davis',
              'Gene Olaff', 'Phil Newman', 'Stan Rogala', 'John Bryndza', 'Chuck Tengler', 'Bob Yingling', 'Steve Rozbora',
              'Walter Romanowicz']
assert len(_m1942f_new) == 15 and len(set(_m1942f_new)) == 15
_idx1942f = [i for i, r in enumerate(men) if r['year'] == 1942]
assert _idx1942f and _idx1942f == list(range(_idx1942f[0], _idx1942f[-1] + 1)), _idx1942f
_cur1942f = [men[i]['name'] for i in sorted(_idx1942f, key=lambda i: men[i]['rank'])]
assert _cur1942f in (_m1942f_prev, _m1942f_new), _cur1942f
by_year[1942] = [{'year': 1942, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1942f_new)]
men[_idx1942f[0]:_idx1942f[-1] + 1] = by_year[1942]
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Ray Voltz 1942 = [26, "Philadelphia Americans"]
#   Joe Silovsky 1942 = [27, "Sparta Garden City"]
#   Charlie Bedogne 1942 = [null, "Gallatin"]
#   Albert Di'Orio 1942 = [25, "Morgan Strasser"]
#   Stanley Chesney 1942 = [32, "New York Americans"]
#   Gil Schuerholz 1942 = [30, "Baltimore SC / Baltimore Americans"]
#   George Davis 1942 = [28, "Kearny Irish / Kearny Celtic"]
#   Gene Olaff 1942 = [22, "Brooklyn Hispano"]
#   Phil Newman 1942 = [null, "Brooklyn Wanderers"]
#   Stan Rogala 1942 = [24, "Pawtucket Rangers"]
#   John Bryndza 1942 = [25, "Brookhattan / Kearny Americans"]
#   Chuck Tengler 1942 = [25, "Cleveland Slavia"]
#   Bob Yingling 1942 = [22, "Kearny Scots / Brookhattan"]
#   Steve Rozbora 1942 = [23, "Prague"]
#   Walter Romanowicz 1942 = [24, "St. John's AC"]

# 1970 Men (Billy, Dec 29, 2026): Billy asked to put Bill Nuttall, Craig Hannas and Bruce Parkhill at #9-#11, uncleared.
# #1-#8 remain cleared unchanged; #9-#15 remain uncleared.
# Craig Hannas and Bruce Parkhill enter from the 1970 Men Consider note.
# Ron Mella, Cal Kern, Norm Wingert and Joe Baum move to #12-#15.
# Mickey Cohen (was #14) and Bob Rigby (was #15) move to the 1970 Men Consider note.
# 1970 Men Consider note: Don Copple, Dave Robben, Alan Mayer, Horazio Valdez, Dave Wilson, Mickey Cohen, Bob Rigby.
# Supersedes earlier 1970 Men overrides.
_m1970d29_prev = ['Orest Banach', 'Joe Right', 'Dave Jokerst', 'Sandy Feher', 'Mike Ivanow', 'Victor Gerley', 'Gary DeLong', 'Shep Messing', 'Ron Mella', 'Bill Nuttall', 'Cal Kern', 'Norm Wingert', 'Joe Baum', 'Mickey Cohen', 'Bob Rigby']
_m1970d29_new = ['Orest Banach', 'Joe Right', 'Dave Jokerst', 'Sandy Feher', 'Mike Ivanow', 'Victor Gerley', 'Gary DeLong', 'Shep Messing', 'Bill Nuttall', 'Craig Hannas', 'Bruce Parkhill', 'Ron Mella', 'Cal Kern', 'Norm Wingert', 'Joe Baum']
assert len(_m1970d29_new) == 15 and len(set(_m1970d29_new)) == 15
_idx1970d29 = [i for i, r in enumerate(men) if r['year'] == 1970]
assert _idx1970d29 and _idx1970d29 == list(range(_idx1970d29[0], _idx1970d29[-1] + 1)), _idx1970d29
_cur1970d29 = [men[i]['name'] for i in sorted(_idx1970d29, key=lambda i: men[i]['rank'])]
assert _cur1970d29 in (_m1970d29_prev, _m1970d29_new), _cur1970d29
by_year[1970] = [{'year': 1970, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1970d29_new)]
men[_idx1970d29[0]:_idx1970d29[-1] + 1] = by_year[1970]
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year), from existing encyclopedia cards:
#   Craig Hannas 1970 = [21, "St. Andrews Presbyterian"]
#   Bruce Parkhill 1970 = [20, null]

# 2019 Women (Billy, Dec 29, 2026, t203u): Abby Smith enters at #14 over Kelsey Wys, who moves from #14 to #15.
# Both Abby Smith and Kelsey Wys are uncleared; #1-#13 unchanged and remain cleared (13/15).
# Hannah Seabert (was #15) leaves the list and joins Casey Murphy in the 2019 Women Consider note.
# 2019 Women Consider note: Casey Murphy, Hannah Seabert (kept in checked.json notes -> women -> "2019").
# Abby Smith is in the top 15, so she has no 2019 injury listing. No age or team added for uncleared Abby Smith.
# Supersedes earlier 2019 Women overrides.
_w2019e_prev = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Britt Eckerstrom', 'Haley Kopmeyer', 'Bryane Heaberlin', 'Nicole Barnhart', 'Emily Boyd', 'Katelyn Rowland', 'Michelle Betos', 'Lindsey Harris', 'Kelsey Wys', 'Hannah Seabert']
_w2019e_new = ['Alyssa Naeher', 'Aubrey Kingsbury', 'Ashlyn Harris', 'Jane Campbell', 'Adrianna Franch', 'Britt Eckerstrom', 'Haley Kopmeyer', 'Bryane Heaberlin', 'Nicole Barnhart', 'Emily Boyd', 'Katelyn Rowland', 'Michelle Betos', 'Lindsey Harris', 'Abby Smith', 'Kelsey Wys']
assert len(_w2019e_new) == 15 and len(set(_w2019e_new)) == 15
assert 2019 in won_recent and 2019 not in won_hist
assert [s[2] for s in won_recent[2019]] in (_w2019e_prev, _w2019e_new), won_recent[2019]
won_recent[2019] = [(None, None, n) for n in _w2019e_new]

# 1995 Women (Billy, Dec 29, 2026, t204u): "put shelley finger at 10 for 1995".
# #1-#9 unchanged. Shelley Finger (cleared) enters at #10; Jen Grissinger through Jaime Pagliarulo move down one.
# Rebecca Hornbacher (was #15) leaves the list and becomes the 1995 Women Consider note; she is no longer cleared.
# Jaime Pagliarulo (#15) is uncleared because a keeper was added to Consider (14/15 cleared).
# 1995 Women Consider note: Rebecca Hornbacher (kept in checked.json notes -> women -> "1995").
# age-team.json:
#   Shelley Finger 1995 = [23, "Wacker München / TSV Fortuna Sachsenross"]
#   Erin Fahey 1995 = [22, "Portland"]
# Supersedes earlier 1995 Women overrides.
_w1995b_prev = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Karen Richter', 'Karen Romero', 'Jen Mead', 'Maja Hansen', 'Tracy Noonan', 'Jen Grissinger', 'Erin Fahey', 'Melissa Carr', 'Melissa Moore', 'Jaime Pagliarulo', 'Rebecca Hornbacher']
_w1995b_new = ['Briana Scurry', 'Saskia Webber', 'Mary Harvey', 'Kim Wyant', 'Karen Richter', 'Karen Romero', 'Jen Mead', 'Maja Hansen', 'Tracy Noonan', 'Shelley Finger', 'Jen Grissinger', 'Erin Fahey', 'Melissa Carr', 'Melissa Moore', 'Jaime Pagliarulo']
assert len(_w1995b_new) == 15 and len(set(_w1995b_new)) == 15
assert 1995 in won_hist and 1995 not in won_recent
assert list(won_hist[1995]) in (_w1995b_prev, _w1995b_new), won_hist[1995]
won_hist[1995] = list(_w1995b_new)

# 1977 Men (Billy, Dec 29, 2026, t207u): "move ivanow to 10 for 1977 but leave uncleared".
# #1-#9 unchanged and remain cleared (9/15). Mike Ivanow enters at #10, uncleared.
# Jim May, Peter Arnautoff, Gene DuChateau, Gary Allison and Kurt Kuykendall move to #11-#15, uncleared.
# Dragan Radovich (was #15) moves to the 1977 Men Consider note.
# 1977 Men Consider note: Mickey Cohen, George Taratsides, Paul Gizzi, Tad DeLorm, Marine Cano, Dragan Radovich.
# No new age or team data added for uncleared Mike Ivanow. Cleared list intentionally unchanged.
# Supersedes earlier 1977 Men overrides.
_m1977d29_prev = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst', 'Bill Mishalow', 'Winston DuBose', 'Bob Stetler', 'Jim Gorsek', 'Jim May', 'Peter Arnautoff', 'Gene DuChateau', 'Gary Allison', 'Kurt Kuykendall', 'Dragan Radovich']
_m1977d29_new = ['Arnie Mausser', 'Alan Mayer', 'Shep Messing', 'Bob Rigby', 'Dave Jokerst', 'Bill Mishalow', 'Winston DuBose', 'Bob Stetler', 'Jim Gorsek', 'Mike Ivanow', 'Jim May', 'Peter Arnautoff', 'Gene DuChateau', 'Gary Allison', 'Kurt Kuykendall']
assert len(_m1977d29_new) == 15 and len(set(_m1977d29_new)) == 15
_idx1977d29 = [i for i, r in enumerate(men) if r['year'] == 1977]
assert _idx1977d29 and _idx1977d29 == list(range(_idx1977d29[0], _idx1977d29[-1] + 1)), _idx1977d29
_cur1977d29 = [men[i]['name'] for i in sorted(_idx1977d29, key=lambda i: men[i]['rank'])]
assert _cur1977d29 in (_m1977d29_prev, _m1977d29_new), _cur1977d29
by_year[1977] = [{'year': 1977, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1977d29_new)]
men[_idx1977d29[0]:_idx1977d29[-1] + 1] = by_year[1977]

# 1983 Women (Billy, Dec 29, 2026, t206u): "put lori kats at 8 for 1983."
# Lori Kats enters from Consider at #8 and is cleared; former #8-#14 Linda Hilberath through Robyn Waltz move down one.
# Mary Harvey (was #15) leaves the top 15 and joins the 1983 Women Consider note.
# 1983 Women Consider note: Kelly O'Dell, Ann Diamond, Alex Smith, Janet Judge, Mary Harvey.
# Sue O'Hare (#11) is uncleared because Mary Harvey was added to Consider. #1-#10 are cleared (10/15).
# Lori Kats is in the top 15, so she has no 1983 injury listing.
# Supersedes earlier 1983 Women overrides.
_w1983kats_prev = ['Joan Schockow', 'Mary Lou Breen', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss', 'Beth Huber', 'Ruth Harker', 'Linda Hilberath', 'Jeanne Paul', "Sue O'Hare", 'Gina Burrows', 'Lori Farber Taylor', 'Monica Hall', 'Robyn Waltz', 'Mary Harvey']
_w1983kats_new = ['Joan Schockow', 'Mary Lou Breen', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss', 'Beth Huber', 'Ruth Harker', 'Lori Kats', 'Linda Hilberath', 'Jeanne Paul', "Sue O'Hare", 'Gina Burrows', 'Lori Farber Taylor', 'Monica Hall', 'Robyn Waltz']
assert len(_w1983kats_new) == 15 and len(set(_w1983kats_new)) == 15
assert 1983 in won_hist and 1983 not in won_recent
assert won_hist[1983] in (_w1983kats_prev, _w1983kats_new), won_hist[1983]
won_hist[1983] = list(_w1983kats_new)
# Permanent values for src/by-year/real-src/age-team.json (women -> name -> year):
#   Lori Kats 1983 = [20, null] (age from existing site ages and birth year 1963; 1983 team unconfirmed)
#   Mary Lou Breen 1983 = [24, "HIK FC"] (carried over from encyclopedia card)
#   Lisa Frumhoff 1983 = [22, "Missouri-Rolla"] (carried over from encyclopedia card)
#   Ellen Corliss 1983 = [22, "Tufts"] (carried over from encyclopedia card)
#   Beth Huber 1983 = [21, "University of North Carolina"] (carried over from encyclopedia card)
#   Linda Hilberath 1983 = [22, "George Mason"] (carried over from encyclopedia card)
#   Jeanne Paul 1983 = [21, "University of Massachusetts"] (carried over from encyclopedia card)

# 1943 Men (Billy, Dec 29, 2026): "move bedgone up to 13 in 1943".
# Charlie Bedogne moves from #15 to #13; Bob Yingling (#13) and Phil Newman (#14) move down one to #14 and #15.
# Everyone keeps their cleared status: all 15 remain cleared (15/15).
# 1943 Men Consider note unchanged: Walter Romanowicz, Samuel Gorsline, Tony Almeida, Bob Burkard, Stan Rogala.
# Supersedes earlier 1943 Men overrides.
_m1943bed_prev = ['Gene Olaff', 'Gene Raboy', 'Joe Myshko', 'Ray Voltz', "Albert Di'Orio", 'Joe Silovsky', 'Steve Rozbora',
                  'Stanley Chesney', 'Gil Schuerholz', 'George Davis', 'John Bryndza', 'Chuck Tengler', 'Bob Yingling',
                  'Phil Newman', 'Charlie Bedogne']
_m1943bed_new = ['Gene Olaff', 'Gene Raboy', 'Joe Myshko', 'Ray Voltz', "Albert Di'Orio", 'Joe Silovsky', 'Steve Rozbora',
                 'Stanley Chesney', 'Gil Schuerholz', 'George Davis', 'John Bryndza', 'Chuck Tengler', 'Charlie Bedogne',
                 'Bob Yingling', 'Phil Newman']
assert len(_m1943bed_new) == 15 and len(set(_m1943bed_new)) == 15
_idx1943bed = [i for i, r in enumerate(men) if r['year'] == 1943]
assert _idx1943bed and _idx1943bed == list(range(_idx1943bed[0], _idx1943bed[-1] + 1)), _idx1943bed
_cur1943bed = [men[i]['name'] for i in sorted(_idx1943bed, key=lambda i: men[i]['rank'])]
assert _cur1943bed in (_m1943bed_prev, _m1943bed_new), _cur1943bed
by_year[1943] = [{'year': 1943, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1943bed_new)]
men[_idx1943bed[0]:_idx1943bed[-1] + 1] = by_year[1943]

# 1944 Men (Billy, Dec 29, 2026): "add bedgone to 12 in 1944".
# Charlie Bedogne (unlisted in 1944) enters at #12, uncleared. Eugene Graebner (#12), William Matchneer (#13) and
# John Joseph DeMayo Jr. (#14) move down one to #13-#15. Daniel Carroll (was #15) moves to the 1944 Men Consider note.
# 1944 Men Consider note: Bob Yingling, Frank Borghi, Daniel Carroll (kept in checked.json notes -> men -> "1944").
# Because Daniel Carroll was added to Consider, John Joseph DeMayo Jr. (#15, the worst-ranked still-cleared keeper)
# is uncleared. #1-#11 and #13-#14 remain cleared (13/15).
# Supersedes earlier 1944 Men overrides.
_m1944bed_prev = ['Gene Olaff', 'Joe Myshko', 'Gil Schuerholz', 'George Davis', 'Steve Rozbora', 'Joe Silovsky', 'Gene Raboy',
                  "Albert Di'Orio", 'Stanley Chesney', 'Walter Romanowicz', 'Chuck Tengler', 'Eugene Graebner',
                  'William Matchneer', 'John Joseph DeMayo Jr.', 'Daniel Carroll']
_m1944bed_new = ['Gene Olaff', 'Joe Myshko', 'Gil Schuerholz', 'George Davis', 'Steve Rozbora', 'Joe Silovsky', 'Gene Raboy',
                 "Albert Di'Orio", 'Stanley Chesney', 'Walter Romanowicz', 'Chuck Tengler', 'Charlie Bedogne',
                 'Eugene Graebner', 'William Matchneer', 'John Joseph DeMayo Jr.']
assert len(_m1944bed_new) == 15 and len(set(_m1944bed_new)) == 15
_idx1944bed = [i for i, r in enumerate(men) if r['year'] == 1944]
assert _idx1944bed and _idx1944bed == list(range(_idx1944bed[0], _idx1944bed[-1] + 1)), _idx1944bed
_cur1944bed = [men[i]['name'] for i in sorted(_idx1944bed, key=lambda i: men[i]['rank'])]
assert _cur1944bed in (_m1944bed_prev, _m1944bed_new), _cur1944bed
by_year[1944] = [{'year': 1944, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1944bed_new)]
men[_idx1944bed[0]:_idx1944bed[-1] + 1] = by_year[1944]
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Charlie Bedogne 1944 = [null, "Gallatin"] (team carried over from his encyclopedia card, "Gallatin (1942-1944)",
#   which cites a Gallatin lineup of January 3, 1944; birth year unconfirmed, so age is null)

# 1945 Men (Billy, Dec 29, 2026): "add bedgone to 13 in 1945".
# Charlie Bedogne (unlisted in 1945) enters at #13, uncleared. Frank Borghi (#13) and Tom Tyree (#14) move down one
# to #14 and #15. Al Jackson (was #15) moves to the 1945 Men Consider note.
# 1945 Men Consider note: Al Jackson (kept in checked.json notes -> men -> "1945").
# Because Al Jackson was added to Consider, Tom Tyree (#15, the worst-ranked still-cleared keeper) is uncleared.
# #1-#12 and #14 remain cleared (13/15).
# No 1945 age or team added for Charlie Bedogne: birth year unconfirmed and 1945 team not confirmed.
# Supersedes earlier 1945 Men overrides.
_m1945bed_prev = ['Steve Rozbora', 'Joe Silovsky', 'Gil Schuerholz', 'Joe Myshko', 'George Davis', 'Stanley Chesney',
                  'Chuck Tengler', "Albert Di'Orio", 'Phil Newman', 'Walter Romanowicz', 'Tony Almeida', 'Bob Burkard',
                  'Frank Borghi', 'Tom Tyree', 'Al Jackson']
_m1945bed_new = ['Steve Rozbora', 'Joe Silovsky', 'Gil Schuerholz', 'Joe Myshko', 'George Davis', 'Stanley Chesney',
                 'Chuck Tengler', "Albert Di'Orio", 'Phil Newman', 'Walter Romanowicz', 'Tony Almeida', 'Bob Burkard',
                 'Charlie Bedogne', 'Frank Borghi', 'Tom Tyree']
assert len(_m1945bed_new) == 15 and len(set(_m1945bed_new)) == 15
_idx1945bed = [i for i, r in enumerate(men) if r['year'] == 1945]
assert _idx1945bed and _idx1945bed == list(range(_idx1945bed[0], _idx1945bed[-1] + 1)), _idx1945bed
_cur1945bed = [men[i]['name'] for i in sorted(_idx1945bed, key=lambda i: men[i]['rank'])]
assert _cur1945bed in (_m1945bed_prev, _m1945bed_new), _cur1945bed
by_year[1945] = [{'year': 1945, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1945bed_new)]
men[_idx1945bed[0]:_idx1945bed[-1] + 1] = by_year[1945]

# 1954 Men (Billy, Dec 29, 2026): "move cecil moore 1954 up to 9".
# Cecil Moore moves from #12 to #9; Hank Noga (#9), Bruce Newell (#10) and Juri Kulishenko (#11) move down one to #10-#12.
# Everyone keeps their cleared status (14/15; Kenneth Woods #15 uncleared).
# 1954 Men Consider note unchanged: Richard Stuebben, Vic Ottoboni, Charley Mottes*, Nick Riggio.
# Supersedes earlier 1954 Men overrides.
_m1954cm_prev = ['Don Malinowski', 'Frank Borghi', 'Bob Burkard', 'Mike McGrail', 'Gino Gardassanich', 'Bob Yingling',
                 'Louis Scott', 'Orlando Jorge', 'Hank Noga', 'Bruce Newell', 'Juri Kulishenko', 'Cecil Moore',
                 'Will Ferguson', 'Joseph Szymanski', 'Kenneth Woods']
_m1954cm_new = ['Don Malinowski', 'Frank Borghi', 'Bob Burkard', 'Mike McGrail', 'Gino Gardassanich', 'Bob Yingling',
                'Louis Scott', 'Orlando Jorge', 'Cecil Moore', 'Hank Noga', 'Bruce Newell', 'Juri Kulishenko',
                'Will Ferguson', 'Joseph Szymanski', 'Kenneth Woods']
assert len(_m1954cm_new) == 15 and len(set(_m1954cm_new)) == 15
_idx1954cm = [i for i, r in enumerate(men) if r['year'] == 1954]
assert _idx1954cm and _idx1954cm == list(range(_idx1954cm[0], _idx1954cm[-1] + 1)), _idx1954cm
_cur1954cm = [men[i]['name'] for i in sorted(_idx1954cm, key=lambda i: men[i]['rank'])]
assert _cur1954cm in (_m1954cm_prev, _m1954cm_new), _cur1954cm
by_year[1954] = [{'year': 1954, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1954cm_new)]
men[_idx1954cm[0]:_idx1954cm[-1] + 1] = by_year[1954]

# 1952 Men (Billy, Dec 29, 2026): "move cecil moore of new york americans in 1952 up to 8".
# Cecil Moore moves from #11 to #8; John Bryndza (#8), Mike McGrail (#9) and Hank Noga (#10) move down one to #9-#11.
# Everyone keeps their cleared status (14/15; William Cox #15 uncleared).
# 1952 Men Consider note unchanged: Archie Strimel, Joe Silovsky, Gil Schuerholz, Leo Radaiz*, Nick Riggio.
# Permanent value for src/by-year/real-src/age-team.json (men -> name -> year):
#   Cecil Moore 1952 = [26, "New York Americans"] (team was blank; Billy identified him as the New York Americans keeper)
# Supersedes earlier 1952 Men overrides.
_m1952cm_prev = ['Frank Borghi', 'Bob Burkard', 'Don Malinowski', 'Gene Olaff', 'Bob Yingling', 'Gino Gardassanich',
                 'Louis Scott', 'John Bryndza', 'Mike McGrail', 'Hank Noga', 'Cecil Moore', 'Ted Bondi', 'Will Ferguson',
                 'Robert Buck', 'William Cox']
_m1952cm_new = ['Frank Borghi', 'Bob Burkard', 'Don Malinowski', 'Gene Olaff', 'Bob Yingling', 'Gino Gardassanich',
                'Louis Scott', 'Cecil Moore', 'John Bryndza', 'Mike McGrail', 'Hank Noga', 'Ted Bondi', 'Will Ferguson',
                'Robert Buck', 'William Cox']
assert len(_m1952cm_new) == 15 and len(set(_m1952cm_new)) == 15
_idx1952cm = [i for i, r in enumerate(men) if r['year'] == 1952]
assert _idx1952cm and _idx1952cm == list(range(_idx1952cm[0], _idx1952cm[-1] + 1)), _idx1952cm
_cur1952cm = [men[i]['name'] for i in sorted(_idx1952cm, key=lambda i: men[i]['rank'])]
assert _cur1952cm in (_m1952cm_prev, _m1952cm_new), _cur1952cm
by_year[1952] = [{'year': 1952, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1952cm_new)]
men[_idx1952cm[0]:_idx1952cm[-1] + 1] = by_year[1952]

# 2001 Women (Billy, Dec 29, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 2001 Women #1-#15 = LaKeysia Beene, Siri Mullinix, Briana Scurry, Tracy Noonan, Jaime Pagliarulo,
# Kristin Luckenbill, Saskia Webber, Melissa Moore, Janine Szpara, Carly Smolak, Erin Fahey, Melanie Wilson,
# Emily Oleksiuk, Hope Solo, Jenni Branam.
# Janine Szpara (#9) and Carly Smolak (#10) enter the 2001 list; Erin Fahey (#11) comes in from the 2001 Women Consider note.
# Displaced Dawn Greathouse (was #15), Nicole Barnhart (was #11) and Shelley Finger (was #10) move to the 2001 Women Consider note.
# 2001 Women Consider note: Dawn Greathouse, Nicole Barnhart, Shelley Finger, Jen Mead (kept in checked.json notes -> women -> "2001").
# 2001 injuries (checked.json injured -> women -> "2001"): Nicole Barnhart, Jen Mead, Shelley Finger (already marked),
# plus Tracy Noonan (eye injury, August 2001), Hope Solo (torn adductor, Sept 2001), Jenni Branam (broken kneecap),
# Melissa Moore (sidelined part of the season).
# Permanent values for src/by-year/real-src/age-team.json (women -> name -> year):
#   LaKeysia Beene 2001 team "Bay Area CyberRays" (club name in 2001; renamed San Jose CyberRays in 2002)
#   Janine Szpara 2001 = [34, "Bay Area CyberRays"]; Carly Smolak 2001 = [22, "San Diego Spirit"] (born Aug 13, 1979)
#   Erin Fahey 2001 = [28, "Washington Freedom"]; Melanie Wilson 2001 = [23, "Atlanta Beat"]
#   Laurie Pells birth year 1975 (StatsCrew: June 20, 1975): 1999 = 24, 2001 = 26, 2002 = 27
# Supersedes earlier 2001 Women overrides.
_w2001final_prev = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Emily Oleksiuk', 'Jaime Pagliarulo',
                   'Saskia Webber', 'Melissa Moore', 'Hope Solo', 'Shelley Finger', 'Nicole Barnhart', 'Kristin Luckenbill',
                   'Jenni Branam', 'Melanie Wilson', 'Dawn Greathouse']
_w2001final_new = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Jaime Pagliarulo', 'Kristin Luckenbill',
                   'Saskia Webber', 'Melissa Moore', 'Janine Szpara', 'Carly Smolak', 'Erin Fahey', 'Melanie Wilson',
                   'Emily Oleksiuk', 'Hope Solo', 'Jenni Branam']
assert len(_w2001final_new) == 15 and len(set(_w2001final_new)) == 15
assert 2001 in won_hist, sorted(won_hist)
assert won_hist[2001] in (_w2001final_prev, _w2001final_new), won_hist[2001]
won_hist[2001] = list(_w2001final_new)

# 2006 Women (Billy, Dec 29, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 2006 Women #1-#15 = Hope Solo, Briana Scurry, Jenni Branam, Nicole Barnhart, Kristin Luckenbill,
# Jillian Loyden, Tyler Griffin, Valerie Henderson, Kati Jo Spisak, Meghann Burke, Kelsey Davis, Ashley Phillips,
# Anna Rodenbough, Joanna Haig, Lauren Karas.
# Tyler Griffin (#7), Kelsey Davis (#11), Ashley Phillips (#12), Anna Rodenbough (#13), Joanna Haig (#14) and
# Lauren Karas (#15) enter the 2006 list; displaced Cori Alexander, Alyssa Naeher, Allison Whitworth, Ashlyn Harris,
# Aly Winget and Katie Fraine leave it.
# 2006 Women Consider note: Cori Alexander, Alyssa Naeher, Allison Whitworth, Ali Mims, Brittany Cameron, Anna Picarelli,
# Michelle Betos, Robyn Jones, Katie Fraine, Ashlyn Harris (kept in checked.json notes -> women -> "2006").
# 2006 injuries (checked.json injured -> women -> "2006"): Ashlyn Harris (torn left ACL at a U-21 camp, June 2006),
# Katie Fraine (dislocated right little finger, Sept 21, 2006; medical hardship).
# Retirement (checked.json retiredAfter -> women): Aly Winget retired after 2005 (Billy, t117u).
# Permanent values for src/by-year/real-src/age-team.json (women -> name -> year):
#   Tyler Griffin 2006 = [23, "Vanderbilt University"]; Kelsey Davis 2006 = [19, "University of Portland"] (born May 14, 1987)
#   Ashley Phillips 2006 = [20, "Clemson University"]; Anna Rodenbough 2006 = [19, "University of North Carolina"]
#     (born Sept 8, 1987, per goheels.com; the dossier's 21 assumed birth year 1985)
#   Joanna Haig 2006 = [20, "University of Louisville"]; Lauren Karas 2006 = [20, "Notre Dame"] (born May 15, 1986)
#   Aly Winget 2006 age 22 -> 23 (born Oct 25, 1983)
# Supersedes earlier 2006 Women overrides.
_w2006final_prev = ['Hope Solo', 'Nicole Barnhart', 'Briana Scurry', 'Jenni Branam', 'Kristin Luckenbill', 'Valerie Henderson',
                   'Cori Alexander', 'Jillian Loyden', 'Meghann Burke', 'Ashlyn Harris', 'Alyssa Naeher', 'Aly Winget',
                   'Kati Jo Spisak', 'Allison Whitworth', 'Katie Fraine']
_w2006final_new = ['Hope Solo', 'Briana Scurry', 'Jenni Branam', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jillian Loyden',
                   'Tyler Griffin', 'Valerie Henderson', 'Kati Jo Spisak', 'Meghann Burke', 'Kelsey Davis', 'Ashley Phillips',
                   'Anna Rodenbough', 'Joanna Haig', 'Lauren Karas']
assert len(_w2006final_new) == 15 and len(set(_w2006final_new)) == 15
assert 2006 in won_hist, sorted(won_hist)
assert won_hist[2006] in (_w2006final_prev, _w2006final_new), won_hist[2006]
won_hist[2006] = list(_w2006final_new)

# 1983 Women (Billy, Dec 29, 2026): "put kelly o'dell at 11 but leave her uncleared", "for 1983".
# Kelly O'Dell (Princeton, 1980-1983; not Kathleen O'Dell of UNC) enters from Consider at #11 and remains uncleared.
# Former #11-#14 Sue O'Hare through Monica Hall move down one.
# Robyn Waltz (was #15) leaves the top 15 and joins the 1983 Women Consider note.
# 1983 Women Consider note: Ann Diamond, Alex Smith, Janet Judge, Mary Harvey, Robyn Waltz.
# Jeanne Paul (#10) is uncleared because Robyn Waltz was added to Consider.
# Supersedes earlier 1983 Women overrides.
_w1983odell_prev = ['Joan Schockow', 'Mary Lou Breen', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss', 'Beth Huber', 'Ruth Harker', 'Lori Kats', 'Linda Hilberath', 'Jeanne Paul', "Sue O'Hare", 'Gina Burrows', 'Lori Farber Taylor', 'Monica Hall', 'Robyn Waltz']
_w1983odell_new = ['Joan Schockow', 'Mary Lou Breen', 'Kim Wyant', 'Lisa Frumhoff', 'Ellen Corliss', 'Beth Huber', 'Ruth Harker', 'Lori Kats', 'Linda Hilberath', 'Jeanne Paul', "Kelly O'Dell", "Sue O'Hare", 'Gina Burrows', 'Lori Farber Taylor', 'Monica Hall']
assert len(_w1983odell_new) == 15 and len(set(_w1983odell_new)) == 15
assert 1983 in won_hist and 1983 not in won_recent
assert won_hist[1983] in (_w1983odell_prev, _w1983odell_new), won_hist[1983]
won_hist[1983] = list(_w1983odell_new)

# 2012 Men (Billy, Dec 29, 2026): "put david yelldell at 13 for 2012".
# David Yelldell enters at #13, uncleared.
# Bill Hamid moves from #13 to #14.
# Sean Johnson moves from #14 to #15.
# Steve Clark (was #15) moves to the 2012 Men Consider note.
# 2012 Men Consider note: Steve Clark (kept in checked.json notes -> men -> "2012").
# Because Steve Clark was added to Consider, Sean Johnson (#15, the worst-ranked still-cleared keeper) is uncleared.
# 13/15 cleared.
# Permanent value for src/by-year/real-src/age-team.json (men -> name -> year):
#   David Yelldell 2012 = [31, 'Bayer Leverkusen'] (born October 1, 1981; Bayer Leverkusen 2011-2016, per Wikipedia and his encyclopedia card)
# Supersedes earlier 2012 Men overrides.
_m2012yell_prev = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Dan Kennedy', 'Jon Busch', 'Andy Gruenebaum', 'Joe Cannon', 'Kevin Hartman', 'Matt Pickens', 'Tally Hall', 'Troy Perkins', 'Bill Hamid', 'Sean Johnson', 'Steve Clark']
_m2012yell_new = ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Dan Kennedy', 'Jon Busch', 'Andy Gruenebaum', 'Joe Cannon', 'Kevin Hartman', 'Matt Pickens', 'Tally Hall', 'Troy Perkins', 'David Yelldell', 'Bill Hamid', 'Sean Johnson']
assert len(_m2012yell_new) == 15 and len(set(_m2012yell_new)) == 15
_idx2012yell = [i for i, r in enumerate(men) if r['year'] == 2012]
assert len(_idx2012yell) == 15 and _idx2012yell == list(range(_idx2012yell[0], _idx2012yell[-1] + 1)), _idx2012yell
_cur2012yell = [men[i]['name'] for i in sorted(_idx2012yell, key=lambda i: men[i]['rank'])]
assert _cur2012yell in (_m2012yell_prev, _m2012yell_new), _cur2012yell
by_year[2012] = [{'year': 2012, 'rank': i + 1, 'name': n} for i, n in enumerate(_m2012yell_new)]
men[_idx2012yell[0]:_idx2012yell[-1] + 1] = by_year[2012]

# 1988 Women (Billy, Dec 29, 2026): "kim wyant 4 at 1988", corrected to #5; Janine Szpara must rank above Wyant.
# Kim Wyant moves from #8 to #5; retains cleared status: cleared. Others shift to fill the gap.
# 15/15 cleared.
# Supersedes earlier 1988 Women overrides.
_w1988wyant_prev = ['Amy Griffin', 'Kim Maslin', 'Mary Harvey', 'Janine Szpara', 'Carla DeSantis', 'Lindsay Brecher', 'Heather Taggart', 'Kim Wyant', 'Gretchen Zigante', 'Anne Sherow', 'Karen Richter', 'Kathy Carter', 'Melissa Gambrell', 'Jen Starr', 'Wendy Johanson']
_w1988wyant_new = ['Amy Griffin', 'Kim Maslin', 'Mary Harvey', 'Janine Szpara', 'Kim Wyant', 'Carla DeSantis', 'Lindsay Brecher', 'Heather Taggart', 'Gretchen Zigante', 'Anne Sherow', 'Karen Richter', 'Kathy Carter', 'Melissa Gambrell', 'Jen Starr', 'Wendy Johanson']
assert len(_w1988wyant_new) == 15 and len(set(_w1988wyant_new)) == 15
assert 1988 in won_hist and 1988 not in won_recent
assert won_hist[1988] in (_w1988wyant_prev, _w1988wyant_new), won_hist[1988]
won_hist[1988] = list(_w1988wyant_new)

# 1989 Women (Billy, Dec 29, 2026): "put carla desantis at 7 for 1989".
# Carla DeSantis enters at #7, uncleared. Former #7-#14 move down one.
# Deb Tripaldi (was #15) leaves the top 15 and joins the 1989 Women Consider note.
# Andrea Rippe (#15) is uncleared because Deb Tripaldi was added to Consider.
# 1989 Women Consider note: Deb Tripaldi (kept in checked.json notes -> women -> "1989").
# Permanent value for src/by-year/real-src/age-team.json (women -> name -> year):
#   Carla DeSantis 1989 = [22, null] (born 1967 per her existing encyclopedia card and consistent with her 1986-1988 ages; 1989 team unverified).
# 13/15 cleared.
# Supersedes earlier 1989 Women overrides.
_w1989desantis_prev = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Gretchen Zigante', 'Jen Starr', 'Karen Richter', 'Wendy Johanson', 'Heather Taggart', 'Kathy Carter', 'Barb Wickstrand', 'Melissa Gambrell', 'Andrea Rippe', 'Deb Tripaldi']
_w1989desantis_new = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Gretchen Zigante', 'Carla DeSantis', 'Jen Starr', 'Karen Richter', 'Wendy Johanson', 'Heather Taggart', 'Kathy Carter', 'Barb Wickstrand', 'Melissa Gambrell', 'Andrea Rippe']
assert len(_w1989desantis_new) == 15 and len(set(_w1989desantis_new)) == 15
assert 1989 in won_hist and 1989 not in won_recent
assert won_hist[1989] in (_w1989desantis_prev, _w1989desantis_new), won_hist[1989]
won_hist[1989] = list(_w1989desantis_new)

# 1990 Women (Billy, Dec 29, 2026): "move kim wyant to 5 for 1990", corrected to #6; Janine Szpara must rank above Wyant.
# Kim Wyant moves from #7 to #6; retains cleared status: cleared. Others shift to fill the gap.
# 15/15 cleared.
# Supersedes earlier 1990 Women overrides.
_w1990wyant_prev = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Gretchen Zigante', 'Janine Szpara', 'Heather Taggart', 'Kim Wyant', 'Karen Richter', 'Merridee Proost', 'Karen Romero', 'Wendy Logan', 'Saskia Webber', 'Andrea Rippe', 'Kathy Carter', 'Sue Wall']
_w1990wyant_new = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Gretchen Zigante', 'Janine Szpara', 'Kim Wyant', 'Heather Taggart', 'Karen Richter', 'Merridee Proost', 'Karen Romero', 'Wendy Logan', 'Saskia Webber', 'Andrea Rippe', 'Kathy Carter', 'Sue Wall']
assert len(_w1990wyant_new) == 15 and len(set(_w1990wyant_new)) == 15
assert 1990 in won_hist and 1990 not in won_recent
assert won_hist[1990] in (_w1990wyant_prev, _w1990wyant_new), won_hist[1990]
won_hist[1990] = list(_w1990wyant_new)

# 1991 Women (Billy, Dec 29, 2026): "sue wall 11 in 1991".
# Sue Wall enters at #11, uncleared. Former #11-#14 move down one.
# Maja Hansen (was #15) leaves the top 15 and joins the 1991 Women Consider note.
# 1991 Women Consider note: Maja Hansen (kept in checked.json notes -> women -> "1991").
# Jen Mead (#15) is uncleared because Maja Hansen was added to Consider.
# Permanent value for src/by-year/real-src/age-team.json (women -> name -> year):
#   Sue Wall 1991 = [20, 'Santa Clara Broncos'] (born 1971 per her existing encyclopedia card; Santa Clara all four years, 1989-1992, per Santa Clara Athletics Hall of Fame and her card).
# 13/15 cleared.
# Supersedes earlier 1991 Women overrides.
_w1991wall_prev = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Karen Richter', 'Heather Taggart', 'Saskia Webber', 'Briana Scurry', 'Shelley Finger', 'Lori Walker', 'Wendy Logan', 'Erin Fahey', 'Jen Mead', 'Maja Hansen']
_w1991wall_new = ['Mary Harvey', 'Kim Maslin', 'Amy Griffin', 'Janine Szpara', 'Kim Wyant', 'Karen Richter', 'Heather Taggart', 'Saskia Webber', 'Briana Scurry', 'Shelley Finger', 'Sue Wall', 'Lori Walker', 'Wendy Logan', 'Erin Fahey', 'Jen Mead']
assert len(_w1991wall_new) == 15 and len(set(_w1991wall_new)) == 15
assert 1991 in won_hist and 1991 not in won_recent
assert won_hist[1991] in (_w1991wall_prev, _w1991wall_new), won_hist[1991]
won_hist[1991] = list(_w1991wall_new)

# 2006 Women (Billy, Dec 29, 2026): "Cori Alexander should be 11 in 2006".
# Cori Alexander enters from Consider at #11, uncleared. Former #11-#14 Kelsey Davis through Joanna Haig move down one.
# Lauren Karas (was #15) leaves the top 15 and joins the 2006 Women Consider note.
# 2006 Women Consider note: Alyssa Naeher, Allison Whitworth, Ali Mims, Brittany Cameron, Anna Picarelli, Michelle Betos, Robyn Jones, Katie Fraine, Ashlyn Harris, Lauren Karas (kept in checked.json notes -> women -> "2006").
# Joanna Haig (#15) is uncleared because Lauren Karas was added to Consider.
# Permanent value for src/by-year/real-src/age-team.json (women -> name -> year):
#   Cori Alexander 2006 = [21, 'University of Portland']
# 13/15 cleared.
# Supersedes earlier 2006 Women overrides.
_w2006alex_prev = ['Hope Solo', 'Briana Scurry', 'Jenni Branam', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jillian Loyden', 'Tyler Griffin', 'Valerie Henderson', 'Kati Jo Spisak', 'Meghann Burke', 'Kelsey Davis', 'Ashley Phillips', 'Anna Rodenbough', 'Joanna Haig', 'Lauren Karas']
_w2006alex_new = ['Hope Solo', 'Briana Scurry', 'Jenni Branam', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jillian Loyden', 'Tyler Griffin', 'Valerie Henderson', 'Kati Jo Spisak', 'Meghann Burke', 'Cori Alexander', 'Kelsey Davis', 'Ashley Phillips', 'Anna Rodenbough', 'Joanna Haig']
assert len(_w2006alex_new) == 15 and len(set(_w2006alex_new)) == 15
assert 2006 in won_hist, sorted(won_hist)
assert won_hist[2006] in (_w2006alex_prev, _w2006alex_new), won_hist[2006]
won_hist[2006] = list(_w2006alex_new)

# 1951 Men (Billy, Dec 29, 2026): "put louis scott 1951 to 5".
# Louis Scott moves from #2 to #5; retains cleared status: cleared. Others shift to fill the gap.
# No keeper leaves the top 15; the 1951 Men Consider note and cleared flags are unchanged.
# 14/15 cleared.
# Existing value for src/by-year/real-src/age-team.json (men -> name -> year):
#   Louis Scott 1951 = [26, 'German-Hungarians']
# Supersedes earlier 1951 Men overrides.
_m1951scott_prev = ['Frank Borghi', 'Louis Scott', 'Gene Olaff', 'Joe Silovsky', 'Bob Burkard', 'John Bryndza', 'Gino Gardassanich', 'Gil Schuerholz', 'Bob Yingling', 'Don Malinowski', 'Hank Noga', 'Ted Bondi', 'Mike McGrail', 'Archie Strimel', 'Richard Miller']
_m1951scott_new = ['Frank Borghi', 'Gene Olaff', 'Joe Silovsky', 'Bob Burkard', 'Louis Scott', 'John Bryndza', 'Gino Gardassanich', 'Gil Schuerholz', 'Bob Yingling', 'Don Malinowski', 'Hank Noga', 'Ted Bondi', 'Mike McGrail', 'Archie Strimel', 'Richard Miller']
assert len(_m1951scott_new) == 15 and sorted(_m1951scott_new) == sorted(_m1951scott_prev)
_idx1951scott = [i for i, r in enumerate(men) if r['year'] == 1951]
assert len(_idx1951scott) == 15 and _idx1951scott == list(range(_idx1951scott[0], _idx1951scott[-1] + 1)), _idx1951scott
_cur1951scott = [men[i]['name'] for i in sorted(_idx1951scott, key=lambda i: men[i]['rank'])]
assert _cur1951scott in (_m1951scott_prev, _m1951scott_new), _cur1951scott
by_year[1951] = [{'year': 1951, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1951scott_new)]
men[_idx1951scott[0]:_idx1951scott[-1] + 1] = by_year[1951]

# 1991 Men (Billy via survey, Dec 29, 2026): move Nicky Broujos to #13 and Jeff Duback to #14;
# Broujos, Duback and Victor Nogueira (#15) set to uncleared in checked.json (men -> "1991"). 12/15 cleared.
# Supersedes earlier 1991 Men overrides.
_set_men_b2(1991,
    ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Pat Johnston', 'David Vanole',
     'Mark Dougherty', 'Steve Powers', 'Juergen Sommer', 'Mark White', 'Arnie Mausser', 'Winston DuBose',
     'Nicky Broujos', 'Jeff Duback', 'Victor Nogueira'],
    ['Tony Meola', 'Mark Dodd', 'Kasey Keller', 'Brad Friedel', 'Nicky Broujos', 'Jeff Duback',
     'Pat Johnston', 'David Vanole', 'Mark Dougherty', 'Steve Powers', 'Juergen Sommer', 'Mark White',
     'Arnie Mausser', 'Winston DuBose', 'Victor Nogueira'])

# 1941 Men (Billy, Dec 30, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 1941 Men #1-#15 = Ray Voltz, Stan Rogala, Joe Silovsky, Stanley Chesney, Gil Schuerholz, Charlie Bedogne, George Davis, Gene Olaff, Bob Yingling, John Bryndza, Chuck Tengler, Archie Strimel, Walter Romanowicz, Albert Di'Orio, Phil Newman.
# Bob Yingling and Phil Newman enter from the 1941 Men Consider note.
# Steve Rozbora (#8) and Bob Burkard (#15) leave the list.
# Billy said Steve Rozbora, Bob Burkard, Joe Myshko and Tony Almeida were not goalkeepers in 1941 (t146u); all four are dropped.
# The 1941 Men Consider note is removed (checked.json notes -> men -> "1941").
# Supersedes earlier 1941 Men overrides.
_m1941f_prev = ['Joe Silovsky', 'Ray Voltz', 'Stanley Chesney', 'Gil Schuerholz', 'Walter Romanowicz', 'George Davis', 'Gene Olaff', 'Steve Rozbora', "Albert Di'Orio", 'Charlie Bedogne', 'Chuck Tengler', 'Archie Strimel', 'John Bryndza', 'Stan Rogala', 'Bob Burkard']
_m1941f_new = ['Ray Voltz', 'Stan Rogala', 'Joe Silovsky', 'Stanley Chesney', 'Gil Schuerholz', 'Charlie Bedogne', 'George Davis', 'Gene Olaff', 'Bob Yingling', 'John Bryndza', 'Chuck Tengler', 'Archie Strimel', 'Walter Romanowicz', "Albert Di'Orio", 'Phil Newman']
assert len(_m1941f_new) == 15 and len(set(_m1941f_new)) == 15
_idx1941f = [i for i, r in enumerate(men) if r['year'] == 1941]
assert len(_idx1941f) == 15 and _idx1941f == list(range(_idx1941f[0], _idx1941f[-1] + 1)), _idx1941f
_cur1941f = [men[i]['name'] for i in sorted(_idx1941f, key=lambda i: men[i]['rank'])]
assert _cur1941f in (_m1941f_prev, _m1941f_new), _cur1941f
by_year[1941] = [{'year': 1941, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1941f_new)]
men[_idx1941f[0]:_idx1941f[-1] + 1] = by_year[1941]
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Archie Strimel 1941 = [23, "Morgan Strasser"]
#   Charlie Bedogne 1941 = [null, "Gallatin"]
#   George Davis 1941 = [27, "Kearny Irish"]
#   Stan Rogala 1941 = [23, "Pawtucket Rangers"]
#   Bob Yingling 1941 = [21, "Kearny Scots"]
#   Phil Newman 1941 = [null, "St. Mary's Celtic"]
#   Albert Di'Orio 1941 = [24, "Morgan Strasser"]
# John Bryndza born June 17, 1917; his recorded ages now equal year - 1917.
#   John Bryndza 1939 = [22, "Baltimore Germans / Brookhattan"]
#   John Bryndza 1940 = [23, "Brookhattan"]
#   John Bryndza 1941 = [24, "Brookhattan"]
#   John Bryndza 1944 = [27, "Kearny Americans"]
#   John Bryndza 1945 = [28, null]

# 1941 Men (Billy, Dec 30, 2026): "move stan rogala down to 5 for 1941". All 15 stay cleared.
# Supersedes earlier 1941 Men overrides.
_set_men_b2(1941,
    ['Ray Voltz', 'Joe Silovsky', 'Stanley Chesney', 'Gil Schuerholz', 'Stan Rogala', 'Charlie Bedogne', 'George Davis', 'Gene Olaff', 'Bob Yingling', 'John Bryndza', 'Chuck Tengler', 'Archie Strimel', 'Walter Romanowicz', "Albert Di'Orio", 'Phil Newman'],
    ['Ray Voltz', 'Stan Rogala', 'Joe Silovsky', 'Stanley Chesney', 'Gil Schuerholz', 'Charlie Bedogne', 'George Davis', 'Gene Olaff', 'Bob Yingling', 'John Bryndza', 'Chuck Tengler', 'Archie Strimel', 'Walter Romanowicz', "Albert Di'Orio", 'Phil Newman'])

# 2017 Women (Billy, Dec 30, 2026): Haley Kopmeyer drops from #4 to #7; #4-#8 = Barnhart, Campbell, Kingsbury, Kopmeyer, Rowland.
# All 15 stay cleared. Supersedes earlier 2017 Women overrides.
_w2017k_prev = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Haley Kopmeyer', 'Nicole Barnhart', 'Jane Campbell', 'Katelyn Rowland', 'Aubrey Kingsbury', 'Michelle Betos', 'Abby Smith', 'Alyssa Giannetti', 'Brittany Cameron', 'Katie Fraine', 'Bryane Heaberlin', 'Sammy Jo Prudhomme']
_w2017k_new = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Nicole Barnhart', 'Jane Campbell', 'Aubrey Kingsbury', 'Haley Kopmeyer', 'Katelyn Rowland', 'Michelle Betos', 'Abby Smith', 'Alyssa Giannetti', 'Brittany Cameron', 'Katie Fraine', 'Bryane Heaberlin', 'Sammy Jo Prudhomme']
assert sorted(_w2017k_new) == sorted(_w2017k_prev)
assert [s_[2] for s_ in won_recent[2017]] in (_w2017k_prev, _w2017k_new), won_recent[2017]
won_recent[2017] = [(None, None, n) for n in _w2017k_new]

# 1981 Men (Billy, Dec 30, 2026): "move gene duchateau to 10 for 1981 but leave uncleared".
# Gene DuChateau enters from Consider at #10, uncleared. Former #10-#14 move down one.
# Lou Cioffi (was #15) moves to the 1981 Men Consider note.
# 1981 Men Consider note: P.J. Johns, Peter Arnautoff, Victor Nogueira, Marine Cano, Randy Phillips, Lou Cioffi (kept in checked.json notes -> men -> "1981").
# Because Lou Cioffi was added to Consider, Bob Stetler (#9, the worst-ranked cleared keeper) is uncleared.
# 8/15 cleared.
# Permanent value for src/by-year/real-src/age-team.json (men -> name -> year):
#   Gene DuChateau 1981 = [27, 'Detroit Express (indoor)'] (born January 23, 1954; traded to Detroit Express December 22, 1980, per UPI; Detroit Express indoor 1980-81 per Wikipedia)
# Supersedes earlier 1981 Men overrides.
_set_men_b2(1981,
    ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Paul Coffee', 'Dragan Radovich', 'Bob Stetler', 'Gene DuChateau', 'Gary Allison', 'Jim Gorsek', 'Jim May', 'Tad DeLorm', 'Bill Mishalow'],
    ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Paul Coffee', 'Dragan Radovich', 'Bob Stetler', 'Gary Allison', 'Jim Gorsek', 'Jim May', 'Tad DeLorm', 'Bill Mishalow', 'Lou Cioffi'])

# 1940 Men (Billy, Dec 30, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Final 1940 Men #1-#15 = Joe Silovsky, Gil Schuerholz, Ray Voltz, Stanley Chesney, John Bryndza, Archie Strimel, Roy Damitz, George Davis, Stan Rogala, Phil Newman, Albert Di'Orio, Chuck Tengler, Bob Yingling, Gene Olaff, Walter Romanowicz.
# Roy Damitz, Bob Yingling and Phil Newman enter from the 1940 Men Consider note.
# Charlie Bedogne moves to the 1940 Men Consider note, which contains only Charlie Bedogne (checked.json notes -> men -> "1940").
# Billy dropped Steve Rozbora, Bob Burkard, Joe Myshko, Tony Almeida and Bob Denton from 1940 entirely.
# Supersedes earlier 1940 Men overrides.
_m1940f_prev = ['Joe Silovsky', 'Stanley Chesney', 'Gil Schuerholz', 'Ray Voltz', 'Walter Romanowicz', 'George Davis', 'Charlie Bedogne', 'Gene Olaff', 'Steve Rozbora', "Albert Di'Orio", 'Chuck Tengler', 'Archie Strimel', 'John Bryndza', 'Stan Rogala', 'Bob Burkard']
_m1940f_new = ['Joe Silovsky', 'Gil Schuerholz', 'Ray Voltz', 'Stanley Chesney', 'John Bryndza', 'Archie Strimel', 'Roy Damitz', 'George Davis', 'Stan Rogala', 'Phil Newman', "Albert Di'Orio", 'Chuck Tengler', 'Bob Yingling', 'Gene Olaff', 'Walter Romanowicz']
assert len(_m1940f_new) == 15 and len(set(_m1940f_new)) == 15
_idx1940f = [i for i, r in enumerate(men) if r['year'] == 1940]
assert len(_idx1940f) == 15 and _idx1940f == list(range(_idx1940f[0], _idx1940f[-1] + 1)), _idx1940f
_cur1940f = [men[i]['name'] for i in sorted(_idx1940f, key=lambda i: men[i]['rank'])]
assert _cur1940f in (_m1940f_prev, _m1940f_new), _cur1940f
by_year[1940] = [{'year': 1940, 'rank': i + 1, 'name': n} for i, n in enumerate(_m1940f_new)]
men[_idx1940f[0]:_idx1940f[-1] + 1] = by_year[1940]
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Archie Strimel 1940 = [22, "Morgan Strasser"]
#   Roy Damitz 1940 = [null, "Kearny Scots"]
#   George Davis 1940 = [26, "Kearny Irish"]
#   Phil Newman 1940 = [null, "St. Mary's Celtic"]
#   Albert Di'Orio 1940 = [23, "Morgan Strasser"]
#   Bob Yingling 1940 = [20, "Kearny Scots"]

# 2015 Women (Billy, Dec 30, 2026): "add caroline stanley to 2015 consider. remove her 2016 season from discon."
# 2015 Women Consider note: Ashley Thompson, Caroline Casey, Jami Kranich, Caroline Stanley (kept in checked.json notes -> women -> "2015").
# Because Caroline Stanley was added to Consider, Kelsey Wys (#12, the worst-ranked cleared keeper) is uncleared (checked.json women -> "2015").
# Ranking unchanged. 11/15 cleared.
# Caroline Stanley 2016 Women is dismissed from the Discontinuity table (checked.json discontinuityCleared -> women -> "2016").

# 2011 Men (Billy, Dec 30, 2026): "put joe cannon at 15 for 2011".
# Joe Cannon enters at #15, uncleared.
# Sean Johnson (was #15) leaves the top 15 for the 2011 Men Consider note.
# 2011 Men Consider note: Bill Hamid, Will Hesmer, Matt Reis, Steve Clark, Brad Knighton, Sean Johnson (kept in checked.json notes -> men -> "2011").
# Because a keeper was added to Consider, Luis Robles (#14, the worst-ranked remaining cleared keeper) is uncleared.
# 13/15 cleared.
# Permanent value for src/by-year/real-src/age-team.json (men -> name -> year):
#   Joe Cannon 2011 = [36,"Vancouver Whitecaps FC"] (born January 1, 1975; Vancouver Whitecaps FC 2011-2013, per his encyclopedia card and Wikipedia)
# Supersedes earlier 2011 Men overrides.
_set_men_b2(2011,
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Nick Rimando', 'David Yelldell', 'Marcus Hahnemann', 'Troy Perkins', 'Dan Kennedy', 'Matt Pickens', 'Jon Busch', 'Tally Hall', 'Kevin Hartman', 'Kasey Keller', 'Luis Robles', 'Joe Cannon'],
    ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Nick Rimando', 'David Yelldell', 'Marcus Hahnemann', 'Troy Perkins', 'Dan Kennedy', 'Matt Pickens', 'Jon Busch', 'Tally Hall', 'Kevin Hartman', 'Kasey Keller', 'Luis Robles', 'Sean Johnson'])

# 2013 Men (Billy, Dec 30, 2026): put Joe Cannon at #13.
# Joe Cannon enters at #13, uncleared.
# Zac MacMath moves from #13 to #14.
# Sean Johnson moves from #14 to #15.
# Bill Hamid (was #15) leaves the top 15 for the 2013 Men Consider note.
# 2013 Men Consider note: Bill Hamid (kept in checked.json notes -> men -> "2013").
# Because a keeper was added to Consider, Sean Johnson (#15, the worst-ranked remaining cleared keeper) is uncleared.
# 13/15 cleared.
# Permanent value for src/by-year/real-src/age-team.json (men -> name -> year):
#   Joe Cannon 2013 = [38,"Vancouver Whitecaps FC"] (born January 1, 1975; Vancouver Whitecaps FC 2011-2013, per his encyclopedia card and Wikipedia)
# Supersedes earlier 2013 Men overrides.
_set_men_b2(2013,
    ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Steve Clark', 'Luis Robles', 'Dan Kennedy', 'Tally Hall', 'Troy Perkins', 'Jon Busch', 'Joe Bendik', 'Bobby Shuttleworth', 'Joe Cannon', 'Zac MacMath', 'Sean Johnson'],
    ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Steve Clark', 'Luis Robles', 'Dan Kennedy', 'Tally Hall', 'Troy Perkins', 'Jon Busch', 'Joe Bendik', 'Bobby Shuttleworth', 'Zac MacMath', 'Sean Johnson', 'Bill Hamid'])

# 2013 Men (Billy, Dec 30, 2026): "drop steve clark 2013 to 10."
# Steve Clark moves from #5 to #10 and remains cleared.
# Luis Robles moves from #6 to #5.
# Dan Kennedy moves from #7 to #6.
# Tally Hall moves from #8 to #7.
# Troy Perkins moves from #9 to #8.
# Jon Busch moves from #10 to #9.
# Joe Cannon remains at #13, uncleared. All cleared statuses and the Consider note are unchanged.
# Supersedes earlier 2013 Men overrides.
_set_men_b2(2013,
    ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Luis Robles', 'Dan Kennedy', 'Tally Hall', 'Troy Perkins', 'Jon Busch', 'Steve Clark', 'Joe Bendik', 'Bobby Shuttleworth', 'Joe Cannon', 'Zac MacMath', 'Sean Johnson'],
    ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Steve Clark', 'Luis Robles', 'Dan Kennedy', 'Tally Hall', 'Troy Perkins', 'Jon Busch', 'Joe Bendik', 'Bobby Shuttleworth', 'Joe Cannon', 'Zac MacMath', 'Sean Johnson'])

# 2014 Men (Billy, Dec 30, 2026): "drop him to 8 in 2014".
# Steve Clark moves from #5 to #8 and remains cleared.
# William Yarbrough moves from #6 to #5.
# Luis Robles moves from #7 to #6.
# Sean Johnson moves from #8 to #7.
# All cleared statuses and the Consider note are unchanged.
# Supersedes earlier 2014 Men overrides.
_set_men_b2(2014,
    ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'William Yarbrough', 'Luis Robles', 'Sean Johnson', 'Steve Clark', 'Bobby Shuttleworth', 'Dan Kennedy', 'Jon Busch', 'Joe Bendik', 'Troy Perkins', 'Tally Hall', 'Chris Seitz'],
    ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando', 'Steve Clark', 'William Yarbrough', 'Luis Robles', 'Sean Johnson', 'Bobby Shuttleworth', 'Dan Kennedy', 'Jon Busch', 'Joe Bendik', 'Troy Perkins', 'Tally Hall', 'Chris Seitz'])

# 2000 and 2001 Men (Billy, Dec 30, 2026): "add mark dougherty to consider for 2000 and 2001".
# 2000 Men Consider note: Scott Garlick, Jon Conway, Adin Brown, Mark Dougherty (kept in checked.json notes -> men -> "2000").
# Because Mark Dougherty was added to Consider, Tom Presthus (#10, the worst-ranked cleared keeper) is uncleared (checked.json men -> "2000").
# 2000 Men ranking unchanged. 9/15 cleared.
# 2001 Men Consider note: Scott Garlick, Jon Conway, Dan Kennedy, Mark Dougherty (kept in checked.json notes -> men -> "2001").
# Because Mark Dougherty was added to Consider, Marcus Hahnemann (#11, the worst-ranked cleared keeper) is uncleared (checked.json men -> "2001").
# 2001 Men ranking unchanged. 10/15 cleared.

# 1998 Men (Billy, Dec 30, 2026): final list settled by comparison; all 15 cleared (15/15).
# #1-#7 unchanged; #8-#15 = Marcus Hahnemann, Mike Ammann, Scott Garlick, Ian Feuer, Mark Dougherty, Jeff Causey, Matt Reis, Tim Howard.
# Mark Dougherty enters at #12, cleared. Jon Busch (was #15) leaves the top 15.
# 1998 Men Consider note: Jon Busch (kept in checked.json notes -> men -> "1998").
# Permanent value for src/by-year/real-src/age-team.json (men -> name -> year):
#   Mark Dougherty 1998 = [31,"Columbus Crew"]
# Supersedes earlier 1998 Men overrides.
_set_men_b2(1998,
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Zach Thornton', 'Kevin Hartman', 'Mark Dodd', 'Marcus Hahnemann', 'Mike Ammann', 'Scott Garlick', 'Ian Feuer', 'Mark Dougherty', 'Jeff Causey', 'Matt Reis', 'Tim Howard'],
    ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Zach Thornton', 'Kevin Hartman', 'Mark Dodd', 'Scott Garlick', 'Marcus Hahnemann', 'Mike Ammann', 'Ian Feuer', 'Jeff Causey', 'Matt Reis', 'Tim Howard', 'Jon Busch'])

# 1940 Men (Billy, Dec 30, 2026): "move Charlie Bedogne to 13 for 1940".
# Charlie Bedogne enters from Consider at #13, uncleared. Bob Yingling and Gene Olaff move to #14 and #15.
# Walter Romanowicz (was #15) moves to the 1940 Men Consider note.
# 1940 Men Consider note: Walter Romanowicz (kept in checked.json notes -> men -> "1940").
# Because Walter Romanowicz was added to Consider, Gene Olaff (#15, the worst-ranked remaining cleared keeper) is uncleared.
# Charlie Bedogne 1940 team left blank: Gallatin is unconfirmed for 1940.
# 13/15 cleared.
# Supersedes earlier 1940 Men overrides.
_set_men_b2(1940,
    ['Joe Silovsky', 'Gil Schuerholz', 'Ray Voltz', 'Stanley Chesney', 'John Bryndza', 'Archie Strimel', 'Roy Damitz', 'George Davis', 'Stan Rogala', 'Phil Newman', "Albert Di'Orio", 'Chuck Tengler', 'Charlie Bedogne', 'Bob Yingling', 'Gene Olaff'],
    ['Joe Silovsky', 'Gil Schuerholz', 'Ray Voltz', 'Stanley Chesney', 'John Bryndza', 'Archie Strimel', 'Roy Damitz', 'George Davis', 'Stan Rogala', 'Phil Newman', "Albert Di'Orio", 'Chuck Tengler', 'Bob Yingling', 'Gene Olaff', 'Walter Romanowicz'])

# 1982 Men (Billy, Dec 30, 2026): final list settled by comparisons; all 15 cleared (15/15).
# Final 1982 Men #1-#15 = Winston DuBose, Arnie Mausser, David Brcic, Alan Mayer, Bob Rigby, Shep Messing, Dragan Radovich, Tad DeLorm, Jim Gorsek, Victor Nogueira, Keith Van Eron, Paul Coffee, Scott Manning, John Houska, Gary Allison.
# 1982 Men Consider note: Ed Gettemeier, Tim Harris, Jamie Swanner, Skip Gilbert, Billy Phillips, Peter Simonini, Jim May, Bill Mishalow, Lou Cioffi, P.J. Johns (kept in checked.json notes -> men -> "1982").
# Billy dropped Marine Cano from 1982 Men Consider.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Winston DuBose 1982 = [27,"Tulsa Roughnecks"]
#   Gary Allison 1982 = [30,"Pittsburgh Spirit (indoor) / Los Angeles Lazers (indoor)"]
#   Jim Gorsek 1982 = [27,"San Diego Sockers (indoor)"]
#   Tad DeLorm 1982 = [27,"Detroit Express"]
#   Dragan Radovich 1977 = [21,"St. Francis College"]
#   Dragan Radovich 1978 = [22,"St. Francis College"]
#   Dragan Radovich 1979 = [23,"Washington Diplomats"]
#   Dragan Radovich 1980 = [24,"Washington Diplomats"]
#   Dragan Radovich 1982 = [26,"Portland Timbers"]
#   Dragan Radovich 1984 = [28,null]
#   Dragan Radovich 1985 = [29,null]
#   Dragan Radovich 1987 = [31,"NY Greek-Americans"]
#   Dragan Radovich 1988 = [32,"NY Greek-Americans"]
#   Scott Manning 1982 = [25,"Phoenix Inferno (indoor) / Carolina Lightnin'"]
#   Keith Van Eron 1982 = [27,"Baltimore Blast (indoor)"]
#   John Houska 1982 = [26,"Cleveland Force (indoor)"]
# Supersedes earlier 1982 Men overrides.
_set_men_b2(1982,
    ['Winston DuBose', 'Arnie Mausser', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Shep Messing', 'Dragan Radovich', 'Tad DeLorm', 'Jim Gorsek', 'Victor Nogueira', 'Keith Van Eron', 'Paul Coffee', 'Scott Manning', 'John Houska', 'Gary Allison'],
    ['Winston DuBose', 'David Brcic', 'Arnie Mausser', 'Alan Mayer', 'Bob Rigby', 'Jim Gorsek', 'Victor Nogueira', 'Dragan Radovich', 'Shep Messing', 'Tad DeLorm', 'Lou Cioffi', 'Jim May', 'Paul Coffee', 'Bill Mishalow', 'P.J. Johns'])

# Men (Billy, Dec 31, 2026, t1302u): "remove charlie bedogne from all top 15/considers prior to 1939".
# Charlie Bedogne removed from the Men top 15 for every year up to and including 1938 (1929 #14, 1930 #10, 1931 #8,
# 1932-1937 #7, 1938 #6). Keepers ranked below him move up one place; nobody is promoted from Consider, so each of
# those years ends with 14 entries (ranks 1-14), as 1943 Men was represented while it had 14. He was not in any
# Men Consider note up to 1938, and no Men year up to 1938 has cleared entries in checked.json. His 1929-1938
# entries are removed from age-team.json. 1939 and later untouched.
for _yr in range(1920, 1939):
    _idxb = [i for i, r in enumerate(men) if r['year'] == _yr]
    if not _idxb:
        continue
    assert _idxb == list(range(_idxb[0], _idxb[-1] + 1)), (_yr, _idxb)
    _rowsb = sorted((men[i] for i in _idxb), key=lambda r: r['rank'])
    _keepb = [r['name'] for r in _rowsb if r['name'] != 'Charlie Bedogne']
    if len(_keepb) != len(_rowsb):
        by_year[_yr] = [{'year': _yr, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepb)]
        men[_idxb[0]:_idxb[-1] + 1] = by_year[_yr]

# 2015 Men (Billy, Dec 31, 2026): final list settled; all 15 cleared (15/15).
# Final 2015 Men #1-#15 = Brad Guzan, Tim Howard, Luis Robles, Nick Rimando, William Yarbrough, Brad Friedel, Stefan Frei, Tyler Deric, Tim Melia, Steve Clark, Bill Hamid, Evan Bush, Sean Johnson, David Bingham, Bobby Shuttleworth.
# Sean Johnson (2015 Men Consider note) enters at #13; Brian Rowe moves to 2015 Men Consider.
# 2015 Men Consider note: Clint Irwin, Tally Hall, Brian Rowe (kept in checked.json notes -> men -> "2015").
# Sean Johnson is in the top 15, so he has no 2015 injury listing despite missing part of the season injured.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Sean Johnson 2015 = [26, "Chicago Fire"]
#   Tyler Deric 2015 = [27, "Houston Dynamo"]
#   Evan Bush 2015 = [29, "Montreal Impact"]
#   Bobby Shuttleworth 2015 = [28, "New England Revolution"]
# Supersedes earlier 2015 Men overrides.
_set_men_b2(2015,
    ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Nick Rimando', 'William Yarbrough', 'Brad Friedel', 'Stefan Frei', 'Tyler Deric', 'Tim Melia', 'Steve Clark', 'Bill Hamid', 'Evan Bush', 'Sean Johnson', 'David Bingham', 'Bobby Shuttleworth'],
    ['Brad Guzan', 'Tim Howard', 'Luis Robles', 'Nick Rimando', 'William Yarbrough', 'Brad Friedel', 'Stefan Frei', 'Steve Clark', 'Tim Melia', 'Tyler Deric', 'Bill Hamid', 'Evan Bush', 'Brian Rowe', 'Bobby Shuttleworth', 'David Bingham'])

# 1939 Men (Billy, Dec 31, 2026): final list settled; all 15 cleared (15/15).
# Final 1939 Men #1-#15 = Stanley Chesney, Ray Voltz, Joe Silovsky, Les Griffith, Phil Newman, George Davis, Gil Schuerholz, Roy Damitz, John Bryndza, Bob Denton, Albert Di'Orio, Stan Rogala, Archie Strimel, Walter Romanowicz, Chuck Tengler.
# 1939 Men Consider note: Steve Rozbora, Bob Yingling, Frank Benick, Gene Olaff, Charlie Bedogne (kept in checked.json notes -> men -> "1939").
# Frank Bartkus removed from 1939 Men Consider: Billy says he was not playing in 1939.
# Roy Damitz nationality remains unconfirmed (formerly "Roy Damitz*" in the 1939 Men Consider note); ranked under his canonical name, as in 1940.
# Archie Strimel 1939 team left blank: his 1939 club role is unconfirmed.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   George Davis 1939 = [25, "Kearny Irish"]
#   Les Griffith 1939 = [25, "Chicago Manhattan Beer"]
#   Phil Newman 1939 = [null, "Brookhattan / St. Mary's Celtic"]
#   Roy Damitz 1939 = [null, "Kearny Scots"]
#   Albert Di'Orio 1939 = [22, "Morgan Strasser"]
#   Chuck Tengler 1939 = [22, "Cleveland Bartunek-Slavia"]
#   Stan Rogala 1939 = [21, "Fall River St. Michael's"]
# Supersedes earlier 1939 Men overrides.
_set_men_b2(1939,
    ['Stanley Chesney', 'Ray Voltz', 'Joe Silovsky', 'Les Griffith', 'Phil Newman', 'George Davis', 'Gil Schuerholz', 'Roy Damitz', 'John Bryndza', 'Bob Denton', "Albert Di'Orio", 'Stan Rogala', 'Archie Strimel', 'Walter Romanowicz', 'Chuck Tengler'],
    ['Stanley Chesney', 'Gil Schuerholz', 'Joe Silovsky', 'Ray Voltz', 'Walter Romanowicz', 'George Davis', 'Charlie Bedogne', 'Bob Denton', "Albert Di'Orio", 'Steve Rozbora', 'Gene Olaff', 'Chuck Tengler', 'Archie Strimel', 'John Bryndza', 'Stan Rogala'])

# 2002 Men (Billy, Dec 31, 2026): final list settled; all 15 cleared (15/15).
# Final 2002 Men #1-#15 = Brad Friedel, Kasey Keller, Tim Howard, Joe Cannon, Kevin Hartman, Marcus Hahnemann, Tony Meola, Nick Rimando, Zach Thornton, Jon Busch, Jonny Walker, Matt Jordan, Scott Garlick, Juergen Sommer, Tom Presthus.
# 2002 Men Consider note: Matt Reis, Adin Brown, David Kramer, Bo Oshoniyi, Brad Guzan (kept in checked.json notes -> men -> "2002").
# Matt Reis moved to 2002 Men Consider; Ian Feuer removed from 2002 Men Consider.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Matt Jordan 2002 = [27, "Dallas Burn"]
#   Juergen Sommer 2002 = [33, "New England Revolution"]
# Supersedes earlier 2002 Men overrides.
_set_men_b2(2002,
    ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Joe Cannon', 'Kevin Hartman', 'Marcus Hahnemann', 'Tony Meola', 'Nick Rimando', 'Zach Thornton', 'Jon Busch', 'Jonny Walker', 'Matt Jordan', 'Scott Garlick', 'Juergen Sommer', 'Tom Presthus'],
    ['Brad Friedel', 'Kasey Keller', 'Tim Howard', 'Joe Cannon', 'Kevin Hartman', 'Marcus Hahnemann', 'Tony Meola', 'Nick Rimando', 'Jon Busch', 'Scott Garlick', 'Zach Thornton', 'Jonny Walker', 'Juergen Sommer', 'Tom Presthus', 'Matt Reis'])

# 1994 Men (Billy, Dec 31, 2026): Zach Thornton (was #8) moves to #15 and is unchecked; former #9-#15 move up one place each, keeping their relative order. Other keepers retain their cleared status.
# Supersedes earlier 1994 Men overrides.
_set_men_b2(1994,
    ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mark Dodd', 'Ian Feuer', 'Marcus Hahnemann', 'Mike Ammann', 'Kyle Krpata', 'Jeff Duback', 'Mark Dougherty', 'Mark Simpson', 'Bill Andracki', 'Mike Littman', 'Zach Thornton'],
    ['Tony Meola', 'Brad Friedel', 'Juergen Sommer', 'Kasey Keller', 'Mark Dodd', 'Ian Feuer', 'Marcus Hahnemann', 'Zach Thornton', 'Mike Ammann', 'Kyle Krpata', 'Jeff Duback', 'Mark Dougherty', 'Mark Simpson', 'Bill Andracki', 'Mike Littman'])

# 1938 Men (Billy, Dec 31, 2026): final list settled; all 15 cleared (15/15).
# Final 1938 Men #1-#15 = Ray Voltz, Stanley Chesney, Joe Silovsky, John Bryndza, Phil Newman, Bob Denton, Frank Bartkus, Les Griffith, Gil Schuerholz, George Davis, Steve Rozbora, Frank Benick, Gene Olaff, Walter Romanowicz, Chuck Tengler.
# 1938 Men Consider note: Roy Damitz, Albert Di'Orio, Archie Strimel, Johnny Hamm, Stan Rogala (kept in checked.json notes -> men -> "1938").
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   John Bryndza 1938 = [21, 'Kearny Scots']
#   Phil Newman 1938 = [None, 'Brookhattan']
#   Frank Bartkus 1938 = [22, 'Brooklyn Germans']
#   Les Griffith 1938 = [24, 'Chicago Maccabees']
#   George Davis 1938 = [24, 'Kearny Irish']
#   Steve Rozbora 1938 = [19, 'Prague']
#   Frank Benick 1938 = [None, 'Castle Shannon*']
#   Chuck Tengler 1938 = [21, 'Cleveland Slavias']
# Frank Benick and Phil Newman 1938 ages left blank: unknown.
# Supersedes earlier 1938 Men overrides.
_new1938 = ['Ray Voltz', 'Stanley Chesney', 'Joe Silovsky', 'John Bryndza', 'Phil Newman', 'Bob Denton', 'Frank Bartkus', 'Les Griffith', 'Gil Schuerholz', 'George Davis', 'Steve Rozbora', 'Frank Benick', 'Gene Olaff', 'Walter Romanowicz', 'Chuck Tengler']
_idx1938 = [i for i, r in enumerate(men) if r['year'] == 1938]
assert _idx1938 == list(range(_idx1938[0], _idx1938[-1] + 1)), _idx1938
_cur1938 = [men[i]['name'] for i in sorted(_idx1938, key=lambda i: men[i]['rank'])]
assert _cur1938 in (['Stanley Chesney', 'Gil Schuerholz', 'Joe Silovsky', 'Ray Voltz', 'Bob Denton', 'George Davis', 'Walter Romanowicz', 'Frank Bartkus', "Albert Di'Orio", 'Les Griffith', 'Chuck Tengler', 'Steve Rozbora', 'Frank Benick', 'Gene Olaff'], _new1938), (1938, _cur1938)
by_year[1938] = [{'year': 1938, 'rank': i + 1, 'name': n} for i, n in enumerate(_new1938)]
men[_idx1938[0]:_idx1938[-1] + 1] = by_year[1938]

# 1931 Men (Billy, Dec 31, 2026): "put jimmy douglas at 1 for 1931, leave unclear. retire him after 1931."
# Jimmy Douglas enters from Consider at #1, uncleared. Everyone else moves down one place; nobody is displaced
# because 1931 previously had 14 keepers. Retired after 1931 (already recorded in checked.json).
# 1931 Men Consider note: Johnny Pentland, Bob "Ted" McKune, George Seewagen, Robert Hughes, Earl Perloff, Peter Renzulli (kept in checked.json notes -> men -> "1931").
# Supersedes earlier 1931 Men overrides.
_new1931 = ['Jimmy Douglas', 'Julius Hjulian', 'Stanley Chesney', 'Johnny Reder', 'Johnny Hamm', 'Bob Denton', 'Charley LaBarge', 'Gil Schuerholz', 'George Davis', 'Joe Silovsky', 'Les Griffith', 'Frank Benick', 'Albert Zintl', 'Ted Elliott', 'John Richard Dillon']
_idx1931 = [i for i, r in enumerate(men) if r['year'] == 1931]
assert _idx1931 == list(range(_idx1931[0], _idx1931[-1] + 1)), _idx1931
_cur1931 = [men[i]['name'] for i in sorted(_idx1931, key=lambda i: men[i]['rank'])]
assert _cur1931 in (['Julius Hjulian', 'Stanley Chesney', 'Johnny Reder', 'Johnny Hamm', 'Bob Denton', 'Charley LaBarge', 'Gil Schuerholz', 'George Davis', 'Joe Silovsky', 'Les Griffith', 'Frank Benick', 'Albert Zintl', 'Ted Elliott', 'John Richard Dillon'], _new1931), (1931, _cur1931)
by_year[1931] = [{'year': 1931, 'rank': i + 1, 'name': n} for i, n in enumerate(_new1931)]
men[_idx1931[0]:_idx1931[-1] + 1] = by_year[1931]

# 1935 Men (Billy, Dec 31, 2026): "put Julius Hjulian at number one for 1935, leave uncleared. retire him after 1935."
# Julius Hjulian enters from Consider at #1, uncleared. Everyone else moves down one place; nobody is displaced
# because 1935 previously had 14 keepers. Retired after 1935 (recorded in checked.json).
# 1935 Men Consider note: Gene Olaff, John Bryndza, Stan Rogala, Phil Newman, Ray Bell, Johnny Conroy* (kept in checked.json notes -> men -> "1935").
# Supersedes earlier 1935 Men overrides.
_new1935 = ['Julius Hjulian', 'Stanley Chesney', 'Johnny Hamm', 'Gil Schuerholz', 'Bob Denton', 'Joe Silovsky', 'Ray Voltz', 'George Davis', 'Les Griffith', 'Frank Benick', 'Frank Bartkus', "Albert Di'Orio", 'Walter Romanowicz', 'Chuck Tengler', 'Archie Strimel']
_idx1935 = [i for i, r in enumerate(men) if r['year'] == 1935]
assert _idx1935 == list(range(_idx1935[0], _idx1935[-1] + 1)), _idx1935
_cur1935 = [men[i]['name'] for i in sorted(_idx1935, key=lambda i: men[i]['rank'])]
assert _cur1935 in (['Stanley Chesney', 'Johnny Hamm', 'Gil Schuerholz', 'Bob Denton', 'Joe Silovsky', 'Ray Voltz', 'George Davis', 'Les Griffith', 'Frank Benick', 'Frank Bartkus', "Albert Di'Orio", 'Walter Romanowicz', 'Chuck Tengler', 'Archie Strimel'], _new1935), (1935, _cur1935)
by_year[1935] = [{'year': 1935, 'rank': i + 1, 'name': n} for i, n in enumerate(_new1935)]
men[_idx1935[0]:_idx1935[-1] + 1] = by_year[1935]

# 1986 Men (Billy, Dec 31, 2026): final list settled; all 15 cleared (15/15).
# Final 1986 Men #1-#15 = Keith Van Eron, David Brcic, David Vanole, Alan Mayer, Jamie Swanner, Victor Nogueira, Winston DuBose, Jim Gorsek, Arnie Mausser, Tim Harris, Ed Gettemeier, Dragan Radovich, Marine Cano, Lou Cioffi, Jeff Duback.
# 1986 Men Consider note unchanged: Stephen Fuchs, Mark Dodd, Joe Papaleo, P.J. Johns, Scott Manning, Bob Willen, Billy Phillips, Pat Johnston (kept in checked.json notes -> men -> "1986"). All Consider keepers uncleared.
# Supersedes earlier 1986 Men overrides.
_set_men_b2(1986,
    ['Keith Van Eron', 'David Brcic', 'David Vanole', 'Alan Mayer', 'Jamie Swanner', 'Victor Nogueira', 'Winston DuBose', 'Jim Gorsek', 'Arnie Mausser', 'Tim Harris', 'Ed Gettemeier', 'Dragan Radovich', 'Marine Cano', 'Lou Cioffi', 'Jeff Duback'],
    ['David Vanole', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jamie Swanner', 'Winston DuBose', 'Jim Gorsek', 'Arnie Mausser', 'Keith Van Eron', 'Tim Harris', 'Ed Gettemeier', 'Dragan Radovich', 'Marine Cano', 'Lou Cioffi', 'Jeff Duback'])


# 1940 Men (Billy, Dec 31, 2026): Les Griffith placed at #10 by comparison.
# Final 1940 Men #1-#15 = Joe Silovsky, Gil Schuerholz, Ray Voltz, Stanley Chesney, John Bryndza, Archie Strimel, Roy Damitz, George Davis, Phil Newman, Les Griffith, Stan Rogala, Albert Di'Orio, Chuck Tengler, Charlie Bedogne, Bob Yingling.
# Gene Olaff (was #15) moves to the 1940 Men Consider note, uncleared.
# 1940 Men Consider note: Gene Olaff, Walter Romanowicz (kept in checked.json notes -> men -> "1940").
# Les Griffith is cleared for 1940. Every previously cleared keeper stays cleared. Charlie Bedogne and Bob Yingling stay uncleared.
# 13/15 cleared.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> year):
#   Les Griffith 1940 = [26, "Chicago Manhattan Beer"]
# Supersedes earlier 1940 Men overrides.
_set_men_b2(1940,
    ['Joe Silovsky', 'Gil Schuerholz', 'Ray Voltz', 'Stanley Chesney', 'John Bryndza', 'Archie Strimel', 'Roy Damitz', 'George Davis', 'Phil Newman', 'Les Griffith', 'Stan Rogala', "Albert Di'Orio", 'Chuck Tengler', 'Charlie Bedogne', 'Bob Yingling'],
    ['Joe Silovsky', 'Gil Schuerholz', 'Ray Voltz', 'Stanley Chesney', 'John Bryndza', 'Archie Strimel', 'Roy Damitz', 'George Davis', 'Stan Rogala', 'Phil Newman', "Albert Di'Orio", 'Chuck Tengler', 'Charlie Bedogne', 'Bob Yingling', 'Gene Olaff'])

# 2019 Men (Billy, Dec 31, 2026): final list settled; all 15 cleared (15/15).
# Final 2019 Men #1-#15 = Zack Steffen, Brad Guzan, Tim Melia, Ethan Horvath, Stefan Frei, Tyler Miller, Bill Hamid, Sean Johnson, David Bingham, Luis Robles, Steve Clark, Matt Turner, Jeff Attinella, Jimmy Maurer, Quentin Westberg.
# 2019 Men Consider note: Tim Howard (kept in checked.json notes -> men -> "2019").
# Permanent value for src/by-year/real-src/age-team.json (men -> Matt Turner -> 2019): [25, 'New England Revolution'].
# No 2019 injury flag for Jeff Attinella.
_set_men_b2(2019,
    ['Zack Steffen', 'Brad Guzan', 'Tim Melia', 'Ethan Horvath', 'Stefan Frei', 'Tyler Miller', 'Bill Hamid', 'Sean Johnson', 'David Bingham', 'Luis Robles', 'Steve Clark', 'Matt Turner', 'Jeff Attinella', 'Jimmy Maurer', 'Quentin Westberg'],
    ['Zack Steffen', 'Brad Guzan', 'Tim Melia', 'Ethan Horvath', 'Stefan Frei', 'Tyler Miller', 'Bill Hamid', 'Jeff Attinella', 'Luis Robles', 'Jimmy Maurer', 'Steve Clark', 'Sean Johnson', 'David Bingham', 'Tim Howard', 'Quentin Westberg'])

# 1975 Men (Billy, Dec 31, 2026): final list settled; Bruce Brown placed at #13 by comparison; all 15 cleared (15/15).
# Final 1975 Men #1-#15 = Bob Rigby, Arnie Mausser, Mike Ivanow, Shep Messing, Alan Mayer, Bill Nuttall, Gary Allison, Mike Winter, Jim May, Kurt Kuykendall, Norm Wingert, Dave Jokerst, Bruce Brown, Matt Weiss, Mickey Cohen.
# Tony DiCicco (was #15) moves to the front of the 1975 Men Consider note, uncleared. Bruce Brown comes off Consider.
# 1975 Men Consider note: Tony DiCicco, Pete Mannos, Peter Arnautoff, Dragan Radovich, John Grasser, Bill Mishalow, Winston DuBose, Bob Stetler, Gene DuChateau, Bruce Arena (kept in checked.json notes -> men -> "1975").
# Permanent value for src/by-year/real-src/age-team.json (men -> Bruce Brown -> 1975): [23, 'Denver Dynamos']; age estimated from birth year 1952*.
# Supersedes earlier 1975 Men overrides.
_set_men_b2(1975,
    ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall', 'Gary Allison', 'Mike Winter', 'Jim May', 'Kurt Kuykendall', 'Norm Wingert', 'Dave Jokerst', 'Bruce Brown', 'Matt Weiss', 'Mickey Cohen'],
    ['Bob Rigby', 'Arnie Mausser', 'Mike Ivanow', 'Shep Messing', 'Alan Mayer', 'Bill Nuttall', 'Gary Allison', 'Mike Winter', 'Jim May', 'Kurt Kuykendall', 'Norm Wingert', 'Dave Jokerst', 'Matt Weiss', 'Mickey Cohen', 'Tony DiCicco'])

# 1987 Men (Billy, Dec 31, 2026): final list settled; Keith Van Eron placed at #3; 10/15 cleared.
# Final 1987 Men #1-#15 = David Vanole, Jeff Duback, Keith Van Eron, David Brcic, Victor Nogueira, Alan Mayer, Jim Gorsek, Jamie Swanner, Ed Gettemeier, Joe Papaleo, Winston DuBose, Arnie Mausser, P.J. Johns, Tim Harris, Lou Cioffi.
# Dragan Radovich (was #15) moves to the front of the 1987 Men Consider note, uncleared.
# 1987 Men Consider note: Dragan Radovich, Scott Manning, Juergen Sommer, Kasey Keller, Stephen Fuchs, Tony Meola, Pat Johnston (kept in checked.json notes -> men -> "1987").
# Permanent value for src/by-year/real-src/age-team.json (men -> Keith Van Eron -> 1987): [32, 'Baltimore Blast (indoor)'].
# Supersedes earlier 1987 Men overrides.
_set_men_b2(1987,
    ['David Vanole', 'Jeff Duback', 'Keith Van Eron', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jim Gorsek', 'Jamie Swanner', 'Ed Gettemeier', 'Joe Papaleo', 'Winston DuBose', 'Arnie Mausser', 'P.J. Johns', 'Tim Harris', 'Lou Cioffi'],
    ['David Vanole', 'Jeff Duback', 'David Brcic', 'Victor Nogueira', 'Alan Mayer', 'Jim Gorsek', 'Jamie Swanner', 'Ed Gettemeier', 'Joe Papaleo', 'Winston DuBose', 'Arnie Mausser', 'P.J. Johns', 'Tim Harris', 'Lou Cioffi', 'Dragan Radovich'])

# 1988 Men (Billy, Dec 31, 2026): final list settled; Keith Van Eron placed at #12; 15/15 cleared.
# Final 1988 Men #1-#15 = David Vanole, Tony Meola, Jeff Duback, Winston DuBose, Mark Dodd, Stephen Fuchs, Jamie Swanner, Arnie Mausser, David Brcic, Victor Nogueira, Tim Harris, Keith Van Eron, Dale Caya, Alan Mayer, Jim Gorsek.
# Joe Papaleo (was #15) moves to the front of the 1988 Men Consider note, uncleared.
# 1988 Men Consider note: Joe Papaleo, P.J. Johns, Scott Manning, Charles Arndt, Kasey Keller, Juergen Sommer, Pat Johnston, Dragan Radovich, Ed Gettemeier, Lou Cioffi, Ian Feuer, Brad Friedel (kept in checked.json notes -> men -> "1988").
# Permanent value for src/by-year/real-src/age-team.json (men -> Keith Van Eron -> 1988): [33, 'Baltimore Blast (indoor)'].
# Supersedes earlier 1988 Men overrides.
_set_men_b2(1988,
    ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Mark Dodd', 'Stephen Fuchs', 'Jamie Swanner', 'Arnie Mausser', 'David Brcic', 'Victor Nogueira', 'Tim Harris', 'Keith Van Eron', 'Dale Caya', 'Alan Mayer', 'Jim Gorsek'],
    ['David Vanole', 'Tony Meola', 'Jeff Duback', 'Winston DuBose', 'Jamie Swanner', 'Arnie Mausser', 'David Brcic', 'Victor Nogueira', 'Mark Dodd', 'Stephen Fuchs', 'Tim Harris', 'Dale Caya', 'Alan Mayer', 'Jim Gorsek', 'Joe Papaleo'])

# 2001 Women (Billy, Dec 31, 2026): final top 15 from comparison batches, all 15 cleared (15/15).
# Hope Solo moves from #14 to #9. Consider unchanged. No 2001 top-15 keeper carries an injury flag.
# Final 2001 Women #1-#15 = LaKeysia Beene, Siri Mullinix, Briana Scurry, Tracy Noonan, Jaime Pagliarulo, Kristin Luckenbill, Saskia Webber, Melissa Moore, Hope Solo, Janine Szpara, Carly Smolak, Erin Fahey, Melanie Wilson, Emily Oleksiuk, Jenni Branam.
# Supersedes earlier 2001 Women overrides.
_w2001_dec31_prev = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Jaime Pagliarulo', 'Kristin Luckenbill', 'Saskia Webber', 'Melissa Moore', 'Janine Szpara', 'Carly Smolak', 'Erin Fahey', 'Melanie Wilson', 'Emily Oleksiuk', 'Hope Solo', 'Jenni Branam']
_w2001_dec31_new = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Jaime Pagliarulo', 'Kristin Luckenbill', 'Saskia Webber', 'Melissa Moore', 'Hope Solo', 'Janine Szpara', 'Carly Smolak', 'Erin Fahey', 'Melanie Wilson', 'Emily Oleksiuk', 'Jenni Branam']
assert len(_w2001_dec31_new) == 15 and len(set(_w2001_dec31_new)) == 15
assert won_hist[2001] in (_w2001_dec31_prev, _w2001_dec31_new), won_hist[2001]
won_hist[2001] = list(_w2001_dec31_new)

# 2001 Women (Billy, Dec 31, 2026): revised final top 15, all 15 cleared (15/15).
# Consider unchanged. No 2001 top-15 keeper carries an injury flag.
# Final 2001 Women #1-#15 = LaKeysia Beene, Siri Mullinix, Briana Scurry, Tracy Noonan, Jaime Pagliarulo, Kristin Luckenbill, Saskia Webber, Melissa Moore, Emily Oleksiuk, Hope Solo, Jenni Branam, Janine Szpara, Carly Smolak, Erin Fahey, Melanie Wilson.
# Supersedes earlier 2001 Women overrides.
_w2001_dec31_v2_prev = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Jaime Pagliarulo', 'Kristin Luckenbill', 'Saskia Webber', 'Melissa Moore', 'Hope Solo', 'Janine Szpara', 'Carly Smolak', 'Erin Fahey', 'Melanie Wilson', 'Emily Oleksiuk', 'Jenni Branam']
_w2001_dec31_v2_new = ['LaKeysia Beene', 'Siri Mullinix', 'Briana Scurry', 'Tracy Noonan', 'Jaime Pagliarulo', 'Kristin Luckenbill', 'Saskia Webber', 'Melissa Moore', 'Emily Oleksiuk', 'Hope Solo', 'Jenni Branam', 'Janine Szpara', 'Carly Smolak', 'Erin Fahey', 'Melanie Wilson']
assert len(_w2001_dec31_v2_new) == 15 and len(set(_w2001_dec31_v2_new)) == 15
assert won_hist[2001] in (_w2001_dec31_v2_prev, _w2001_dec31_v2_new), won_hist[2001]
won_hist[2001] = list(_w2001_dec31_v2_new)

# 1995 Men (Billy, Dec 31, 2026): drop Pat Johnston from 1995 and every later year.
# Justin Bryant, Jeff Causey and Bill Andracki move up one; Tom Liner comes in from Consider at #15, uncleared.
# 13/15 cleared. 1995 Men Consider note: Paul Grafer. Supersedes earlier 1995 Men overrides.
_set_men_b2(1995, ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd', 'Mark Dougherty', 'Marcus Hahnemann', 'Ian Feuer', 'Mark Simpson', 'Mike Ammann', 'Jeff Duback', 'Justin Bryant', 'Jeff Causey', 'Bill Andracki', 'Tom Liner'], ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd', 'Mark Dougherty', 'Marcus Hahnemann', 'Ian Feuer', 'Mark Simpson', 'Mike Ammann', 'Jeff Duback', 'Pat Johnston', 'Justin Bryant', 'Jeff Causey', 'Bill Andracki'])

# 1995 Men (Billy, Dec 31, 2026): final top 15, all 15 cleared (15/15).
# Final 1995 Men #1-#15 = Kasey Keller, Brad Friedel, Juergen Sommer, Tony Meola, Mark Dodd, Mark Dougherty, Marcus Hahnemann, Ian Feuer, Mike Ammann, Jeff Causey, Jeff Duback, Mark Simpson, Justin Bryant, Bill Andracki, Zach Thornton.
# Zach Thornton enters at #15; Tom Liner moves to the 1995 Men Consider note: Paul Grafer, Tom Liner.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1995):
# Zach Thornton [22, 'United States U-23']; Bill Andracki [26, 'Atlanta Ruckus'].
# Supersedes earlier 1995 Men overrides.
_set_men_b2(1995, ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd', 'Mark Dougherty', 'Marcus Hahnemann', 'Ian Feuer', 'Mike Ammann', 'Jeff Causey', 'Jeff Duback', 'Mark Simpson', 'Justin Bryant', 'Bill Andracki', 'Zach Thornton'], ['Kasey Keller', 'Brad Friedel', 'Juergen Sommer', 'Tony Meola', 'Mark Dodd', 'Mark Dougherty', 'Marcus Hahnemann', 'Ian Feuer', 'Mark Simpson', 'Mike Ammann', 'Jeff Duback', 'Justin Bryant', 'Jeff Causey', 'Bill Andracki', 'Tom Liner'])

# 1981 Men (Billy, Dec 31, 2026): final top 15, all 15 cleared (15/15).
# Final 1981 Men #1-#15 = Arnie Mausser, Winston DuBose, Alan Mayer, Bob Rigby, Shep Messing, Dragan Radovich, Paul Coffee, Bob Stetler, David Brcic, Gene DuChateau, Gary Allison, Jim Gorsek, Jim May, Tad DeLorm, Bill Mishalow.
# 1981 Men Consider note: George Taratsides, Scott Manning, Tom Reynolds, Keith Van Eron, P.J. Johns, Peter Arnautoff, Victor Nogueira, Marine Cano, Randy Phillips, Lou Cioffi.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1981):
# Jim May [28, 'Buffalo Stallions (indoor)']; Tad DeLorm [26, 'Detroit Express']; Bill Mishalow [29, 'Memphis Americans (indoor)'].
# Supersedes earlier 1981 Men overrides.
_set_men_b2(1981, ['Arnie Mausser', 'Winston DuBose', 'Alan Mayer', 'Bob Rigby', 'Shep Messing', 'Dragan Radovich', 'Paul Coffee', 'Bob Stetler', 'David Brcic', 'Gene DuChateau', 'Gary Allison', 'Jim Gorsek', 'Jim May', 'Tad DeLorm', 'Bill Mishalow'], ['Arnie Mausser', 'Winston DuBose', 'Shep Messing', 'David Brcic', 'Alan Mayer', 'Bob Rigby', 'Paul Coffee', 'Dragan Radovich', 'Bob Stetler', 'Gene DuChateau', 'Gary Allison', 'Jim Gorsek', 'Jim May', 'Tad DeLorm', 'Bill Mishalow'])

# 1937 Men audit (Billy, Dec 31, 2026): final top 15, all 15 cleared (15/15).
# Final 1937 Men #1-#15 = Ray Voltz, Stanley Chesney, Johnny Hamm, Bob Denton, George Davis, Phil Newman, John Bryndza, Gil Schuerholz, Les Griffith, Frank Benick, Joe Silovsky, Walter Romanowicz, Chuck Tengler, Lou Fisher, Albert Cooper.
# 1937 Men Consider note: Frank Bartkus, Richard Brunhouse, Wilson Bieber, Johnny Zimmerman, Archie Strimel, Stan Rogala (kept in checked.json notes -> men -> "1937").
# Frank Bartkus injured 1937 (checked.json injured -> men -> "1937"); he is out of the 1937 top 15.
# Billy's removals: Albert Di'Orio, Steve Rozbora and Gene Olaff dropped from 1937 and every earlier year (top 15 and Consider).
#   Di'Orio removed from the top 15 in 1933 #12, 1934 #12, 1935 #12, 1936 #12 (and 1937 #11). Rozbora removed from 1936 Consider and 1937 #14.
#   Olaff removed from Consider 1933-1937. Keepers ranked below a removed keeper move up one place; nobody is promoted from Consider.
#   Their removed years are deleted from age-team.json. 1938 and later untouched.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1937):
#   George Davis [23, 'Kearny Scots / Kearny Irish']; Phil Newman [null, 'Brookhattan']; John Bryndza [20, 'Kearny Scots'];
#   Les Griffith [23, 'Wilsons / Chicago Maccabees']; Frank Benick [null, 'Castle Shannon'];
#   Lou Fisher [null, 'Chicago Maccabees'] (age unknown); Albert Cooper [33, 'Trenton Highlanders'].
# Lou Fisher added to encyclopedia-extra.json as rank 580.
for _yr in range(1920, 1937):
    _idxb = [i for i, r in enumerate(men) if r['year'] == _yr]
    if not _idxb:
        continue
    assert _idxb == list(range(_idxb[0], _idxb[-1] + 1)), (_yr, _idxb)
    _rowsb = sorted((men[i] for i in _idxb), key=lambda r: r['rank'])
    _keepb = [r['name'] for r in _rowsb if r['name'] not in ("Albert Di'Orio", 'Steve Rozbora', 'Gene Olaff')]
    if len(_keepb) != len(_rowsb):
        by_year[_yr] = [{'year': _yr, 'rank': i + 1, 'name': n} for i, n in enumerate(_keepb)]
        men[_idxb[0]:_idxb[-1] + 1] = by_year[_yr]
_new1937 = ['Ray Voltz', 'Stanley Chesney', 'Johnny Hamm', 'Bob Denton', 'George Davis', 'Phil Newman', 'John Bryndza', 'Gil Schuerholz', 'Les Griffith', 'Frank Benick', 'Joe Silovsky', 'Walter Romanowicz', 'Chuck Tengler', 'Lou Fisher', 'Albert Cooper']
_idx1937 = [i for i, r in enumerate(men) if r['year'] == 1937]
assert _idx1937 == list(range(_idx1937[0], _idx1937[-1] + 1)), _idx1937
_cur1937 = [men[i]['name'] for i in sorted(_idx1937, key=lambda i: men[i]['rank'])]
assert _cur1937 in (['Ray Voltz', 'Stanley Chesney', 'Gil Schuerholz', 'Joe Silovsky', 'Johnny Hamm', 'Bob Denton', 'George Davis', 'Walter Romanowicz', 'Frank Bartkus', 'Les Griffith', "Albert Di'Orio", 'Frank Benick', 'Chuck Tengler', 'Steve Rozbora'], _new1937), (1937, _cur1937)
by_year[1937] = [{'year': 1937, 'rank': i + 1, 'name': n} for i, n in enumerate(_new1937)]
men[_idx1937[0]:_idx1937[-1] + 1] = by_year[1937]

# 1973 Men (Billy, Dec 31, 2026): final top 15, all 15 cleared (15/15).
# Final 1973 Men #1-#15 = Bob Rigby, Mike Winter, Mike Ivanow, Norm Wingert, Shep Messing, Tony DiCicco, Dave Jokerst, Gary Allison, Mickey Cohen, Bill Nuttall, Orest Banach, Frank Tusinski, Charles Weisberg, George Taratsides, Kurt Kuykendall.
# Alan Mayer (was #13) and Pete Mannos (was #14) move to the front of the 1973 Men Consider note, uncleared; Orest Banach comes off Consider.
# 1973 Men Consider note: Alan Mayer, Pete Mannos, Van Taylor, Chuck Zorumski, Bruce Arena, Jim May, Gene DuChateau, Arnie Mausser, Bill Mishalow, Bob Stetler, Matt Weiss, John Grasser (kept in checked.json notes -> men -> "1973").
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1973):
#   Orest Banach [25, 'Chicago Ukrainian Lions*']; Charles Weisberg [null, 'Eastern Illinois'] (age unknown);
#   Mike Ivanow [25, 'Greek Americans'].
# Charles Weisberg added to encyclopedia-extra.json as rank 581.
# Supersedes earlier 1973 Men overrides.
_set_men_b2(1973,
    ['Bob Rigby', 'Mike Winter', 'Mike Ivanow', 'Norm Wingert', 'Shep Messing', 'Tony DiCicco', 'Dave Jokerst', 'Gary Allison', 'Mickey Cohen', 'Bill Nuttall', 'Orest Banach', 'Frank Tusinski', 'Charles Weisberg', 'George Taratsides', 'Kurt Kuykendall'],
    ['Bob Rigby', 'Mike Winter', 'Mike Ivanow', 'Norm Wingert', 'Shep Messing', 'Tony DiCicco', 'Dave Jokerst', 'Mickey Cohen', 'Bill Nuttall', 'Frank Tusinski', 'Kurt Kuykendall', 'George Taratsides', 'Alan Mayer', 'Pete Mannos', 'Gary Allison'])

# 1963 Men (Billy, Dec 31, 2026): final top 15, all 15 cleared (15/15).
# Final 1963 Men #1-#15 = Uwe Schwart, Helmut Michel, Hank Noga, Leroy Franks, Heinz Grett, Nick Riggio, Don Malinowski, Dave Robben, Sandy Feher, Dave Wilson, Stephen Daar, Roger Curylo, Gary DeLong, Dan Bell, Victor Gerley.
# Victor Gerley enters at #15 from Consider; Roger Rupp (was #15) moves to the front of the 1963 Men Consider note, uncleared.
# 1963 Men Consider note: Roger Rupp, Kevin O'Connell, Paul Freitag, Joe Machnik, Bob Johnson, Walter Kopczuk, Richard Trout, Ken Eklund, Timothy Tarpley, David Meyers, Vic Ottoboni (kept in checked.json notes -> men -> "1963").
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1963):
#   Victor Gerley [20, 'New York Hungarians']; Leroy Franks [27, 'German Sports Club*']; Dave Wilson age unknown.
# Supersedes earlier 1963 Men overrides.
_set_men_b2(1963,
    ['Uwe Schwart', 'Helmut Michel', 'Hank Noga', 'Leroy Franks', 'Heinz Grett', 'Nick Riggio', 'Don Malinowski', 'Dave Robben', 'Sandy Feher', 'Dave Wilson', 'Stephen Daar', 'Roger Curylo', 'Gary DeLong', 'Dan Bell', 'Victor Gerley'],
    ['Uwe Schwart', 'Helmut Michel', 'Hank Noga', 'Leroy Franks', 'Heinz Grett', 'Dan Bell', 'Dave Wilson', 'Stephen Daar', 'Dave Robben', 'Roger Curylo', 'Don Malinowski', 'Nick Riggio', 'Sandy Feher', 'Gary DeLong', 'Roger Rupp'])

# 1961 Men (Billy, Jan 1, 2027): final top 15, all 15 cleared (15/15).
# Final 1961 Men #1-#15 = Helmut Michel, Hank Noga, Juri Kulishenko, Vic Ottoboni, Leroy Franks, Don Malinowski, Uwe Schwart, Bob Burkard, Frank Borghi, Heinz Grett, Stephen Daar, Frank Alameda, Andre Houtkruyer, Norman Knoerlein, John Juenger.
# Vic Ottoboni enters at #4 from Consider; Coles Hough (was #15) moves to the front of the 1961 Men Consider note, uncleared.
# 1961 Men Consider note: Coles Hough, Nick Riggio (kept in checked.json notes -> men -> "1961").
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1961):
#   Vic Ottoboni [27, 'San Francisco Vikings*']; Leroy Franks [25, 'St. Louis Kutis']; Heinz Grett [22, 'NY Hota*'].
#   Juri Kulishenko, Frank Borghi and Frank Alameda: 1961 team unknown (null).
# Permanent birth-year corrections (obituary birth dates override site data):
#   Don Malinowski born Nov. 19, 1928 (2015 obituary); Vic Ottoboni born April 5, 1934 (2014 San Francisco Chronicle obituary).
#   Every age in age-team.json for these keepers = year minus birth year.
#   Don Malinowski: 1950=22, 1951=23, 1952=24, 1953=25, 1954=26, 1955=27, 1956=28, 1957=29, 1958=30, 1959=31, 1960=32, 1961=33, 1962=34, 1963=35
#   Vic Ottoboni: 1955=21, 1956=22, 1957=23, 1958=24, 1959=25, 1960=26, 1961=27
# Supersedes earlier 1961 Men overrides.
_set_men_b2(1961,
    ['Helmut Michel', 'Hank Noga', 'Juri Kulishenko', 'Vic Ottoboni', 'Leroy Franks', 'Don Malinowski', 'Uwe Schwart', 'Bob Burkard', 'Frank Borghi', 'Heinz Grett', 'Stephen Daar', 'Frank Alameda', 'Andre Houtkruyer', 'Norman Knoerlein', 'John Juenger'],
    ['Helmut Michel', 'Hank Noga', 'Don Malinowski', 'Leroy Franks', 'Juri Kulishenko', 'Bob Burkard', 'Frank Borghi', 'Uwe Schwart', 'Stephen Daar', 'Frank Alameda', 'Heinz Grett', 'Andre Houtkruyer', 'Norman Knoerlein', 'John Juenger', 'Coles Hough'])


# 2017 Women (Billy, Dec 31, 2026): final top 15, all 15 cleared (15/15).
# Final 2017 Women #1-#15 = Alyssa Naeher, Ashlyn Harris, Adrianna Franch, Nicole Barnhart, Jane Campbell, Aubrey Kingsbury, Haley Kopmeyer, Katelyn Rowland, Michelle Betos, Abby Smith, Alyssa Giannetti, Katie Fraine, Brittany Cameron, Britt Eckerstrom, Sammy Jo Prudhomme.
# Britt Eckerstrom enters at #14; Bryane Heaberlin (was #14) moves to the front of the 2017 Women Consider note, uncleared.
# 2017 Women Consider note: Bryane Heaberlin, Libby Stout, Didi Haracic, Adelaide Gay, Lindsey Harris, Rebecca Ritchie, Audrey Baldwin, Brett Maron, Megan Dorsey, Kelsey Wys, Christina Dineson, Michele Dalton, Caroline Casey, Cat Parkhill, Ashley Thompson, Megan Kufeld, Emily Armstrong, Emily Boyd (kept in checked.json notes -> women -> "2017").
# Permanent value for src/by-year/real-src/age-team.json (women -> name -> 2017):
#   Britt Eckerstrom [24, 'Portland Thorns FC (loan: Newcastle Jets)'].
# Supersedes earlier 2017 Women overrides.
_w2017_dec31_prev = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Nicole Barnhart', 'Jane Campbell', 'Aubrey Kingsbury', 'Haley Kopmeyer', 'Katelyn Rowland', 'Michelle Betos', 'Abby Smith', 'Alyssa Giannetti', 'Brittany Cameron', 'Katie Fraine', 'Bryane Heaberlin', 'Sammy Jo Prudhomme']
_w2017_dec31_new = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch', 'Nicole Barnhart', 'Jane Campbell', 'Aubrey Kingsbury', 'Haley Kopmeyer', 'Katelyn Rowland', 'Michelle Betos', 'Abby Smith', 'Alyssa Giannetti', 'Katie Fraine', 'Brittany Cameron', 'Britt Eckerstrom', 'Sammy Jo Prudhomme']
assert len(_w2017_dec31_new) == 15 and len(set(_w2017_dec31_new)) == 15
assert [s_[2] for s_ in won_recent[2017]] in (_w2017_dec31_prev, _w2017_dec31_new), won_recent[2017]
won_recent[2017] = [(None, None, n) for n in _w2017_dec31_new]

# 1966 Men (Billy, Jan 1, 2027): final top 15, all 15 cleared (15/15).
# Final 1966 Men #1-#15 = Victor Gerley, Paul Freitag, Gary DeLong, Mike Ivanow, Orest Banach, Sandy Feher, Dave Robben, Dave Wilson, Joe Machnik, John Garrison, Thomas Allen, Ford Brunner, Joseph Memoli, Joe Baum, Don Brennan.
# Dave Wilson enters at #8 from Consider; Joseph Memoli enters at #13; Don Brennan enters at #15.
# Ted Isaacson (was #15), Mickey Cohen (was #14) and Gerald Vredenburgh (was #12) move to the front of the 1966 Men Consider note, uncleared.
# 1966 Men Consider note: Ted Isaacson, Mickey Cohen, Gerald Vredenburgh, Jim Conley, Dave Jokerst, Rob Black, Mike Spinello, Ron Mella, Bill Nuttall, Gil Zamora*, Vic Ottoboni (kept in checked.json notes -> men -> "1966").
# John Garrison remains retiredAfter 1966.
# Permanent values for src/by-year/real-src/age-team.json (men -> name -> 1966):
#   Paul Freitag [26, 'New York Hota'].
#   Gary DeLong [24, 'San Francisco Greek American AC'].
#   Orest Banach [18, 'Chicago Ukrainian Lions / Toronto Roma'].
#   Sandy Feher [23, 'Long Beach Pirates'].
#   Dave Robben [24, 'St. Louis Kutis*'].
#   Dave Wilson [None, 'Philadelphia United German-Hungarians*'].
#   Joe Machnik [23, 'LIU (coach) / Newark Ukrainian Sitch'].
#   Thomas Allen [20, 'Buffalo State'].
#   Ford Brunner [22, 'Akron'].
#   Joseph Memoli [None, 'Philadelphia Textile'].
#   Joe Baum [18, 'Michigan State'].
#   Don Brennan [21, 'Saint Louis University'].
# Joseph Memoli added to encyclopedia-extra.json as rank 582 (age unknown); John Garrison added as rank 583 (age unknown).
# Supersedes earlier 1966 Men overrides.
_set_men_b2(1966,
    ['Victor Gerley', 'Paul Freitag', 'Gary DeLong', 'Mike Ivanow', 'Orest Banach', 'Sandy Feher', 'Dave Robben', 'Dave Wilson', 'Joe Machnik', 'John Garrison', 'Thomas Allen', 'Ford Brunner', 'Joseph Memoli', 'Joe Baum', 'Don Brennan'],
    ['Victor Gerley', 'Paul Freitag', 'Gary DeLong', 'Mike Ivanow', 'Sandy Feher', 'Joe Machnik', 'Orest Banach', 'Dave Robben', 'John Garrison', 'Thomas Allen', 'Ford Brunner', 'Gerald Vredenburgh', 'Joe Baum', 'Mickey Cohen', 'Ted Isaacson'])

for y in sorted(won_hist):
    women += [{'year': y, 'rank': i + 1, 'name': n} for i, n in enumerate(won_hist[y])]
for y in sorted(won_recent):
    women += [{'year': y, 'rank': i + 1, 'name': s[2]} for i, s in enumerate(won_recent[y])]

def block(lst):
    return '[\n' + ',\n'.join(json.dumps(r, ensure_ascii=False) for r in lst) + '\n]'
data_block = ('{\n"men": ' + block(men) + ',\n"women": ' + block(women) + '\n}')
open(os.path.join(HERE, 'data-block-real.weighted.txt'), 'w').write(data_block)
json.loads(data_block)
print('excel entries', len(excel), 'men entries', len(men), 'women entries', len(women))
