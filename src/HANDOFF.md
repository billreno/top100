# Handoff: Everybody Soccer, "America's 100 Greatest Goalkeepers" + Year-by-Year

Written Dec 16, 2026 (ET). This covers everything needed to keep building the page. You only need
Billy's Mac and GitHub.

## 1. Goal and live URLs

- The project is Billy V's (William Reno's) Everybody Soccer page "America's 100 Greatest Goalkeepers".
  It has a **Year-by-Year** view, opened from the page's **More** menu, that shows the top 15 American
  goalkeepers for each year: men 1920–2026, women 2015–2026. The view has two sub-tabs:
  **Yearbook** and **Rank River** (the Records tab was removed in Round 6).
- GitHub Pages (public repo `billreno/top100`, deployed from `main`, folder `/`):
  **https://billreno.github.io/top100/**
- The Squarespace post where Billy embeds it:
  **https://everybodysoccer.com/even-the-goalkeepers-like-to/2026/1/26/americas-100-greatest-goalkeepers**
- Current live commit: see section 14 (it supersedes older sections). Before Round 6, the repo history was
  scrubbed on Dec 16, 2026 (see Round 6, "History scrub").

## 2. Billy's rules (please follow them)

1. **Only Billy edits Squarespace.** Never edit or publish anything on Squarespace or
   everybodysoccer.com. Give Billy the finished code and he pastes it himself.
2. **Never touch the `ncaaHistory` folder on the Mac.**
3. **Never edit the original** `100-best-goalkeepers.txt`. The reference copy is
   `reference/100-best-goalkeepers.txt` (md5 `0b706717e2736118e974ad511e67444e`).
4. **Never invent ages or teams.** When a value is unknown, the card shows `n/a`.
5. The repo `billreno/top100-goalkeepers` was an extra repo created by mistake. Billy deleted it.
   Don't recreate it.
6. **Keep the Excel files out of the public repo.** They are on Billy's Mac (see section 4).

## 3. How the Squarespace embed works (`top100-github-embed.txt`)

- The snippet is an `<iframe>` pointing at `https://billreno.github.io/top100/`, plus a small script.
  Billy pastes the whole snippet into the post's code block, replacing what is there now.
- **Auto-height.** The page inside the iframe posts `{type:"top100-gk-height", height}` to the parent,
  and the parent sets the iframe height. The page therefore has no inner scrollbar. The iframe also
  sends `top100-gk-hello` when it loads.
- **Deep links.** On first load, the parent passes its own `#hash` into the iframe
  (`frame.src = BASE + hash`). Later parent hash changes (back/forward, typed links) are sent as
  `top100-gk-sethash`. The iframe reports its own hash back as `top100-gk-hash`, and the parent puts
  that in the address bar with `replaceState`.
- **Fixed overlays and scrolling.** The parent tells the iframe where it sits in the visible window
  (`top100-gk-parent`), so modals appear in view. Scroll requests come back as `top100-gk-scroll`.
- The helper code that does the iframe side lives only in `index.html`, wrapped around the Squarespace
  block. It is kept in `by-year/real-src/index-prefix.txt` and `index-suffix.txt`.
- **Gotcha:** if you write the helper, build its closing `</script>` tag by concatenation
  (`"</" + "script>"`). In one earlier build the tag came out escaped as `<\/script>`, which broke
  height, hash and modal behaviour. That was fixed in commit `2abd8b2`.
- The alternative Squarespace block is `100-best-goalkeepers-with-year-by-year.txt`. It is the full
  self-contained code (top 100 plus Year-by-Year) and needs no iframe.
- Hash formats: `#gk-year-by-year`, `#yearbook/1974`, `#river/Tim%20Howard`, `#river/1970`,
  `#women/yearbook/2020`, `#men/yearbook/1958`. Old `#records`, `#men/records` and `#women/records` links still open
  Year-by-Year, on the Yearbook (Round 6). Navigation inside the page uses
  `history.replaceState`, which does **not** fire `hashchange`.

## 4. Data sources

Published Google Sheet, monthly rankings. Columns run newest first. Headers look like `Sep.26`, and
each cell holds that keeper's rank for the month.

- Men (gid 0):
  `https://docs.google.com/spreadsheets/d/e/2PACX-1vS-OrvLV6H-UAItT_ABqu7E7RShHaLzjHqwGGhTx-prTY2Pt8BjzyM4X0IdUoYZCnWQt6CtWgSXKbZC/pub?gid=0&single=true&output=csv`
- Women (gid 838428733):
  `https://docs.google.com/spreadsheets/d/e/2PACX-1vS-OrvLV6H-UAItT_ABqu7E7RShHaLzjHqwGGhTx-prTY2Pt8BjzyM4X0IdUoYZCnWQt6CtWgSXKbZC/pub?gid=838428733&single=true&output=csv`

Saved copies are in `by-year/data/pub/`:
- `gid0.csv` and `gid838428733.csv` were fetched Dec 16, 2026.
- `USMNT_gid0.csv` and `USWNT_gid838428733.csv` are identical copies and are what `build_data.py` reads.

Excel files (**not in the GitHub repo; they are on Billy's Mac**, and in this bundle under `by-year/data/`):
- `alltimegkrank.xlsx`
  - Sheet `m.yearly` (called `yearly` before Dec 17, 2026) holds the men's yearly rankings for 1920–2012.
  - Sheet `w.historic.rank` holds the women's December ranks for 1982–2015 (used for women 1982–2014).
  - Sheets `m.historic.rank` (`b.year`) and `top100` (`born`) are birth-year sources.
- `goalkeepers.xlsx`: sheets `men.us` and `women.us` hold birth years.

Other data files:
- `by-year/data/yearly.json`: the Excel `yearly` sheet converted to JSON.
- `by-year/data/2013-present.csv` and `women-2015-present.csv`: the computed yearly lists.
- `by-year/real-src/portraits-compact.json`: keeper portraits and silhouette placeholders, as data URIs.
- The top-100 player data embedded in the original page (`birthDate`, `teams`) is used for ages and teams.

## 5. Ranking method

- **Men 1920–2012** come straight from the Excel `yearly` sheet.
- **Men 2013 onward and women 2015 onward** are computed from the monthly rankings:
  - Each year's score is a **weighted average of the monthly ranks**. **Oct, Nov and Dec count 2x**,
    and the other months count 1x.
  - A keeper needs **at least 3 ranked months** in the year.
  - These count as unranked for that month: **`n/a`, `inj`, `c.b.`, `x`** and blanks.
  - Sort order: lowest weighted average first. **Tie-break:** more ranked months first, then name
    (A–Z). See `annual.py`: `elig.sort(key=lambda s: (s[0], -s[1], s[2]))`.
- **15 keepers every year**, men and women. Billy decided this on Dec 16; earlier scaling was dropped.
- **Women start in 1982** (Dec 17, 2026): 1982–2014 come from `w.historic.rank` (December rank, top 15); 2015+ unchanged.
- **2026 only, men and women:** the yearbook uses the **latest populated monthly column** of the
  published sheet, not the weighted average. That was `Sep.26` for men and `Nov.26` for women on
  Dec 16. It takes the top 15 in that column's order, skipping the unranked tokens, and the
  3-month minimum does not apply. `apply-2026-latest.py` does this.
  - If the page ever describes how 2026 is computed, the wording should be
    "latest monthly ranking (Mon YYYY)". The page doesn't say it anywhere today.
  - Rank River and Records are built from the yearly lists, so they use the new 2026 lists too.
- 2026 lists after the change:
  - Men: Diego Kochen, Ethan Horvath, Matt Turner, Brian Schwake, Roman Celentano, JT Marcinkowski,
    Chris Brady, Matt Freese, Drake Callender, Andrew Thomas, Patrick Schulte, Brad Stuver,
    John Pulskamp, Josh Cohen, John McCarthy.
  - Women: Mandy McGlynn, Jane Campbell, Claudia Dickey, Angelina Anderson, Phallon Tullis-Joyce,
    Jordan Silkowitz, Jordyn Bloomer, Casey Murphy, Katie Atkinson, Abby Smith, Laurel Ivory,
    Cassie Miller, Shelby Hogan, Bridgette Skiba, Samantha Murphy.

## 6. Age and team on the Yearbook cards (ranks 2–15)

Built by `build_age_team.py` into `age-team.json`, shaped `{gender: {name: {year: [age|null, team|null]}}}`.

- **Age = year − birth year.** Each birth-year source gets one vote:
  1. the top-100 `birthDate` in the page;
  2. `alltimegkrank.xlsx` sheet `m.historic.rank`, column `b.year`;
  3. `alltimegkrank.xlsx` sheet `top100`, column `born`;
  4. `goalkeepers.xlsx` sheets `men.us` / `women.us`, birth year.

  A majority wins. An even split, or one source giving conflicting years, gives `n/a`. An age outside
  14–50 is also `n/a`.
- **Team** comes only from dated entries in the top-100 `teams` lists, for example
  "Blackburn Rovers (2000-2008)". Loans are shown after the main club, and indoor teams only if there
  is nothing else. Keepers who are not in the top 100 have no team source, so their team is `n/a`.
- Coverage of ranks 2–15:
  - Men: 1396 of 1498 have an age, 728 have a team.
  - Women: 151 of 168 have an age, 81 have a team.

## 7. Design changes Billy asked for (don't revert these)

Year-by-Year in general:
- It is integrated into the top-100 page and opens from **More → Year-by-Year**, with a **← Back** button.
- It is styled to match the top-100 page (`top100-theme.css`).
- It has a Men/Women switch and the Yearbook / Rank River / Records sub-tabs.
- The three More-menu items (Tournaments, Year-by-Year, Encyclopedia) share the same style and alignment.

Round 2 (commit `cdda653`):
- Removed the coverage note ("Rankings currently cover…").
- Removed the "Men/Women · years" label.
- Removed the intro sentence under the title.
- On the #1 card, removed the "Ranked … · best #" line and the "seasons ranked #1" line.
- Ranks 2–15 show **"Age: N"** and the team on separate lines, with `n/a` when unknown.
- Names are never cut off with "…". They wrap instead.

Round 3 (commit `8a73bb9`):
- **Random button** (🎲 Random) in the yearbook controls, after the next-year arrow.
  - It picks a random year within the current gender's range and never the year already showing.
  - It updates the hash, e.g. `#yearbook/1958` or `#women/yearbook/2019`.
  - On screens 380px wide and below, only the dice shows. The tap target is 44px on mobile.
  - It sits inside the Yearbook panel, so it is **not visible on the Rank River or Records sub-tabs**.
- **2026 uses the latest monthly ranking** (see section 5).
- Deleted **"Women's rankings currently start in 2015."** next to the Men/Women switch. The footer
  line was left as is at the time; it was removed in Round 6.
- The **Men/Women toggle and the Yearbook / Rank River / Records sub-tabs share one control row**
  (`.tg-controls-row`). On mobile the sub-tabs wrap onto their own line, with nothing overlapping.
- Deleted the per-year count line ("15 keepers ranked in 2015") for every year, men and women.
- Deleted the **"Ranks 2–15"** heading above the card grid.
- On screens 600px wide and below, the year slider moves to its own full-width row under the arrows
  and Random, so its year labels don't collide. The Random button added this problem on mobile.
- **Opening Year-by-Year without a year in the URL** (More menu, plain `#gk-year-by-year`, or no hash)
  opens the yearbook on a **random gender (50/50)** and a **random year** in that gender's range:
  men 1920–2026, women 2015–2026. It used to always open men 1990.
  - Each More-menu open picks again.
  - Deep links with a year (`#yearbook/1974`, `#women/yearbook/2020`) still open exactly that year.
  - The random pick does not write a year into the hash, so the hash stays `#gk-year-by-year`.

Round 4 (Dec 16, later):
- **Removed the vertical divider line** between the #1 column and the ranks 2–15 grid in the Yearbook
  (the `.yb-page::before` line, previously at about x=350 on desktop). The grid's own outer border and
  cell borders are unchanged. Mobile was already hiding this line, and mobile is pixel-identical.

Round 5 (Dec 16, later):
- **Removed the dice icon from the Random button**, leaving just the text "Random".
  - The text is centered in the button.
  - The button keeps its previous size: 110×40 on desktop and 106×44 on mobile, set with `min-width`.
  - At 380px wide and below, the button used to hide the "Random" text and show only the dice (47×44).
    It now shows "Random" there too, at 106×44, because otherwise the button would be blank.

Round 6 (Dec 16, later):
- **History scrub (Dec 16, 2026):** with Billy's approval, the repo history was rewritten with
  `git filter-repo` and force-pushed to remove the two Excel files
  (`src/by-year/data/alltimegkrank.xlsx`, `src/by-year/data/goalkeepers.xlsx`) and the build
  intermediates that had been committed by accident. The rewritten commits are `1b3c93d`
  (was `7a07178`, dice removal) and `6b2fb2a` (was `53219e0`, Excel/intermediate removal).
  All earlier commits kept their SHAs. The file tree did not change.
- **Removed the "#1 in <year>" line** (e.g. "#1 in 1974") under the #1 keeper's name on the Yearbook
  #1 card, for men and women. The `.rank1` CSS was removed too.
- **Back button moved into the control row.** The Year-by-Year "← Back" button used to sit above the
  section title. It now sits at the start of the control row, before the Men/Women switch and the
  Yearbook / Rank River tabs. It is styled like the Random button (white, 2px #222 border, 4px
  corners; 40px tall on desktop, 44px on mobile).
  - It is the same button (`#gk-yearbyyear-back`). `patch-nav.py` now creates it inside the
    template's slot (`[data-tg="back-slot"]`) instead of above the section, and it runs the same
    `ybClose()`, which returns to the main all-time Top 100 list and clears the yearbook hash.
    The page reports the cleared hash to the parent frame (`top100-gk-hash`), so the parent
    page's deep link drops the yearbook hash too.
  - Mobile: at 360–390px, Back and Men/Women share the first line and the tabs go on the second.
    At 320–340px they also share the first line, now that the "Show" label is gone.
- **Rank River: hovering no longer changes the highlight.** The `mouseenter` handlers on lines and
  dots and the `mouseleave` handler on the chart were removed. Only a click (or tap) selects a
  line; clicking the selected line again clears it. A selected line stays highlighted while the
  mouse moves over other lines. The dot tooltips stay, because they don't change the highlight.
- **Removed the Records tab**: its button, panel, `renderRecords()`/`topList()`, and its CSS.
  Old `#records`, `#men/records`, `#women/records` links fall back to the Yearbook.
- **Removed the footer** under Year-by-Year ("Everybody Soccer · Top American Goalkeepers by Year"
  and "Men's/Women's rankings, … (… in progress)"). The whole `.tg-foot` element, its CSS and the
  code that filled it were removed, so no gap is left.
- **Removed the "Keeper spotlight"** side panel from the Rank River: the panel, `renderSide()`,
  `miniChart()`, its CSS, and its "Clear highlight" / "Open in Yearbook" buttons. The chart now
  uses the full width. Clicking a line still highlights it.
- **Search bar** just below the control row ("Search goalkeepers").
  - Type-ahead over every keeper in the current gender's data; case- and accent-insensitive
    (Unicode NFD, diacritics stripped); matches any part of the name. Names that start with the
    query come first. Up to 8 matches, each with "Ranked 1988–2015 · best #1".
  - Choosing a keeper shows a compact result with one chip per ranked year ("1988 #2"). Clicking a
    chip opens that year's Yearbook page.
  - If the Rank River is showing, choosing a keeper also highlights that keeper's line (same
    `state.keeper` as a click).
  - Keyboard: Up/Down move through matches, Enter chooses, Esc closes the list (or clears the
    search). There is a × clear button.
  - Full width on mobile. Switching Men/Women hides a result from the other gender.
- **Removed the Rank River hint text** ("Hover a line (tap on touch screens)…" / later "Click (or tap)
  a line…") and its element.
- **Removed the Rank River legend** ("Highlighted keeper", "Other keepers ranked in this window",
  "Dashed = not ranked that year") and its CSS. The dashed and faded line styling is unchanged.
- **Removed the "← 5 yrs" / "5 yrs →" buttons**, the "Jump to" decade buttons and the old single
  "Scroll" slider, replaced by the range slider below.
- **Dual-handle range slider** above the Rank River chart sets which years the chart shows.
  - Left handle = first year, right handle = last year. Dragging the filled band slides the whole
    window. Tapping the track moves the nearer handle.
  - Bounds: men 1920–2026, women 2015–2026. Minimum span 3 years.
  - Default window: 20 years (the old span) ending at the current Yearbook year, shifted to stay
    inside the bounds. `#river/1970` links start the window at that year with the current span.
    Clicking a keeper in the Yearbook ("View career in Rank River") centers the window on that
    career, keeping the span.
  - The selected range is shown as text (e.g. "1970 – 1989") next to the slider. The chart updates
    live while dragging. Year labels thin out for wide windows (every 2 years up to 24 years,
    every 5 up to 48, then every 10).
  - Handles are 30px (32px on mobile), touch-friendly. Keyboard: arrow keys move the focused
    handle by one year, Home/End move it to the bound.
  - Switching Men/Women resets the window to the default for that gender.
  - The chart's horizontal scroll (and the "swipe the chart sideways" hint) was removed; the chart
    always fits the width. On narrow charts the SVG uses a narrower coordinate space so text stays
    readable.
- **Removed the "Show" label** in front of the Men/Women switch (it was only a label, not a button).
- **Removed the "Everybody Soccer" kicker** above the "Top American Goalkeepers, Year by Year" title.
  It was only in the Year-by-Year section; the main Top 100 page was not changed.

Round 7 (Dec 16, later): hidden **Check** tab for verifying every year's ranking.
- **Reveal:** type exactly `xcheckx` (any case) in the Year-by-Year search box. A **Check** tab
  appears in the control row after Rank River, and the view switches to it. The input is cleared and
  no search results are shown for that string. The reveal is saved in `localStorage` under the key
  `top100-gk-check-revealed` (works inside the github.io iframe, per browser). Typing `xcheckx` again
  hides the tab and clears the flag; if the Check view is open, it goes back to the Yearbook.
  Normal visitors never see the tab.
- **Hash:** `#check` opens the Check view only if it is revealed; otherwise it falls back to the
  Yearbook. The outer page's hash check in `patch-nav.py` also accepts `check`.
- **Score:** each (gender, year) is one entry: men 1920–2026, women 2015–2026.
  - tally = sum of (16 − rank) over that year's ranks 1–15 whose keeper is **not** checked off.
    With nothing checked off, every tally is 120 (15 + 14 + … + 1).
  - score = tally × (year − 1919) / 10.
- **View:** the top 5 entries by score across both genders, as 5 side-by-side columns, highest first.
  Ties go to the later year, then men before women. With nothing checked off, the top 5 are
  2026 Men, 2026 Women, 2025 Men, 2025 Women, 2024 Men.
  - Column header: "2026 · Men", the score to 1 decimal, and "tally × factor". Clicking a header
    opens that year in the Yearbook (switching gender if needed).
  - Under it, ranks 1–15 as a compact vertical list. Checked-off keepers stay in the list, faded and
    struck through, with a ✓.
  - On screens 820px and narrower the columns are at least 150px wide and the row scrolls sideways.
- **Checked-off data:** `data/checked.json` (bundle root; in the repo it is `src/data/checked.json`):
  `{"men": {"1974": ["Name A"]}, "women": {}}`. Names are the exact display names from the
  year-by-year data. It starts empty.
  - It is **embedded at build time**: `rebuild.sh` runs `by-year/real-src/embed-checked.py`, which
    writes the JSON into `<script type="application/json" id="es-topgk-checked">` in the template.
    So the page stays a single file and the Squarespace block keeps working. Billy only needs to
    paste a new block if he wants Squarespace updated.
- **CLI:** `check.py` in the bundle root (repo: `src/check.py`). It validates the name against that
  year's top 15 (case and accents ignored; otherwise it lists the year's keepers and suggests close
  spellings), stores the exact display name, writes `data/checked.json` and runs `rebuild.sh`.
  - `python3 check.py --men 1974 "Mike Ivanow"`
  - `python3 check.py --women 2019 "Alyssa Naeher"`
  - add `--uncheck` to undo, `--no-rebuild` to skip the rebuild
  - `python3 check.py --list` (all checked-off keepers), `python3 check.py --list --men 1974` (one year)
Round 8 (Dec 16, later): **notes under the Check tab columns.**
- Billy asked for a very brief take under each of the 5 columns on the ordering of that column's
  3 highest **unchecked** ranks: "All good." if the order looks fair, otherwise 1-2 short sentences
  with the case for a different order.
- **Storage:** data/checked.json has a third top-level key, "notes":
  {"men": {...checked...}, "women": {...checked...}, "notes": {"men": {"2025": "..."}, "women": {"2025": "..."}}}.
  check.py keeps "notes" when keepers are checked or unchecked.
- **Display:** the note sits at the bottom of its column card, under rank 15, with a small label
  naming that column's 3 highest unchecked ranks (RANKS 1-3, RANKS 7-9, or RANKS 7, 9, 10 when they
  are not consecutive). The label is computed by the page, so it follows check-offs. A column with no
  note shows nothing extra. Notes are static text per year/gender, so **rewrite a column's note after
  its top unchecked ranks change** (e.g. once ranks 1-3 are cleared, the note should be about ranks 4-6).
- **CLI:**
  - python3 check.py --men 2025 --note "All good."   (sets or replaces the note)
  - python3 check.py --women 2025 --clear-note      (removes it)
  - python3 check.py --notes                        (lists all notes)
  - add --no-rebuild to skip rebuild.sh, as with check-offs.
- embed-checked.py now embeds "notes" too (and escapes < so note text can never close the script tag).

- **When Billy says "check X from 1974 men":** run `python3 check.py --men 1974 "X"` in the bundle
  (on the box: `/workspace/mac-staging/handoff-bundle`), confirm with `--list`, copy the changed
  files into the repo (`index.html`, `src/`), then commit and push `main` normally (never force-push).
  Squarespace changes only if Billy wants the Squarespace copy updated, and he pastes it himself.

## 8. File map

Bundle on the box: `/workspace/mac-staging/handoff-bundle/`. It mirrors `/Users/williamreno/grok/top100/`.

| Bundle path | What it is |
|---|---|
| `HANDOFF.md` | This file |
| `rebuild.sh` | Rebuilds every output (see section 9) |
| `index.html` | GitHub Pages page (live site) |
| `100-best-goalkeepers-with-year-by-year.txt` | Squarespace single block: top 100 + Year-by-Year, self-contained |
| `top100-github-embed.txt` | Squarespace iframe snippet that loads the GitHub Pages site |
| `data/checked.json` | Round 7: keepers checked off for the hidden Check tab (starts empty); Round 8: plus `notes` per year/gender |
| `check.py` | Round 7: CLI to check/uncheck keepers and rebuild; Round 8: `--note`, `--clear-note`, `--notes` |
| `reference/100-best-goalkeepers.txt` | Original top-100 code block, never edited (md5 0b706717…) |
| `by-year/top-us-gk-tabs-real.html` / `.txt` | Yearly-only embed (same content, two names) |
| `by-year/real-src/template-real.html` | Year-by-Year template: HTML, CSS, JS, and the embedded age/team JSON |
| `by-year/real-src/data-block-real.txt` | Yearly ranking data that goes into the template (`__DATA__`) |
| `by-year/real-src/data-block-real.pre-2026latest.txt` | The same data before the 2026 change (reference only) |
| `by-year/real-src/portraits-compact.json` | Portraits (`__PORTRAITS__`) |
| `by-year/real-src/age-team.json` | Age/team lookup |
| `by-year/real-src/top100-theme.css` | Theme reference |
| `by-year/real-src/annual.py`, `build_data.py`, `apply-2026-latest.py` | Ranking data build |
| `by-year/real-src/build-real.py` | Builds the yearly-only embed |
| `by-year/real-src/patch-nav.py` | Builds the Squarespace block from the original + yearly embed |
| `by-year/real-src/build_age_team.py`, `embed-age-team.py` | Age/team lookup, and embedding it in the template |
| `by-year/real-src/build-index.py`, `index-prefix.txt`, `index-suffix.txt` | Builds `index.html` |
| `by-year/real-src/history-patches/` | One-off patches that produced the current template. Kept for history; **don't rerun them**, because the template already contains their changes and they use old box paths |
| `by-year/data/` | CSVs, `yearly.json`, and the Excel files `alltimegkrank.xlsx` and `goalkeepers.xlsx` |

In GitHub (`billreno/top100`):
- `index.html`, `.nojekyll`, `README.md`.
- `src/HANDOFF.md`: this file.
- `src/squarespace-code-block.txt`: same as the Squarespace single block.
- `src/` mirrors this bundle exactly, minus the Excel files and the outputs at the bundle root:
  `src/rebuild.sh`, `src/reference/`, `src/by-year/data/`, `src/by-year/real-src/`,
  `src/by-year/top-us-gk-tabs-real.html`/`.txt`, and `src/top100-github-embed.txt`.
  Running `bash rebuild.sh` inside `src/` writes `src/index.html` and
  `src/100-best-goalkeepers-with-year-by-year.txt` as well.
- **The Excel files are not in the repo.** They are on Billy's Mac. Put them in `src/by-year/data/` before
  rebuilding from the repo, or copy them from this bundle.

## 9. Build / rebuild

Requirements: `python3` with `openpyxl`, `node`, and `bash`.

From the bundle root (on the Mac, `/Users/williamreno/grok/top100/`):

    bash rebuild.sh            # uses the saved CSVs in by-year/data/pub
    bash rebuild.sh --fetch    # first re-downloads the published Google Sheet CSVs (use this when months are added)

From a repo clone, the same files are under `src/`:

    cd src && cp <Mac alltimegkrank.xlsx> <Mac goalkeepers.xlsx> by-year/data/ && bash rebuild.sh

What the script does:
1. `build_data.py` writes `data-block-real.weighted.txt`, the weighted yearly rankings.
2. `apply-2026-latest.py` replaces 2026 with the latest monthly column and writes `data-block-real.txt`.
3. `build-real.py` writes `by-year/top-us-gk-tabs-real.html` and `.txt`.
4. `patch-nav.py reference/100-best-goalkeepers.txt 100-best-goalkeepers-with-year-by-year.txt integrate`
   writes the Squarespace block.
5. `build_age_team.py` writes `age-team.json`. `embed-age-team.py` puts it into the template.
   Steps 3 and 4 then run again.
6. `build-index.py` writes `index.html` = prefix + Squarespace block + suffix.

All paths in the scripts are relative to the project folder.

**Clean rebuild test (Dec 16, 2026):** a fresh copy of this bundle, with the generated outputs deleted,
was rebuilt with `bash rebuild.sh`. `index.html`, `100-best-goalkeepers-with-year-by-year.txt`,
`by-year/top-us-gk-tabs-real.html`/`.txt`, `data-block-real.txt`, `age-team.json` and
`template-real.html` all came out **byte-for-byte identical** to the current outputs.

To change the design, edit `by-year/real-src/template-real.html`, then run `bash rebuild.sh`.
Don't hand-edit the outputs.

## 10. Push and deploy

- The repo is public: `billreno/top100`. Pages serves `main`, folder `/`.
- Copy the rebuilt `index.html` into the clone, and the Squarespace block into
  `src/squarespace-code-block.txt`. Commit and push to `main`. Pages redeploys within a few minutes.
- Commits so far used the author `billreno <364224573+billreno@users.noreply.github.com>`.
- Check the deploy with `curl -s https://billreno.github.io/top100/ | cmp - index.html`.
- Give Billy the Squarespace files to paste. Never paste them into Squarespace yourself.

## 11. Known flags

- **Burkard / Burkhardt, 1945–51.** The men's yearly lists contain both **Bob Burkard** (1940–1960)
  and **Robert Burkhardt** (1945 #15, 1946 #13, 1947 #11, 1948 #10, 1949 #9, 1950 #5, 1951 #5).
  They may be the same keeper spelled two ways, which would mean duplicates in those years. This has
  not been resolved. Ask Billy before merging them. "Robert Burkhardt" also has no age/team entry.
- **Birth-year conflicts.** Where the sources disagree without a majority, the age shows `n/a`.
  These conflicts have not been reviewed one by one.
- **Low team coverage.** Only about half of men's ranks 2–15 (728/1498) and about half of women's
  (81/168) have a team, because teams come only from dated top-100 team lists.
- **Random button visibility.** It only appears on the Yearbook sub-tab (see section 7).

## 12. Open issues

- **Hash sync edge case (not fixed; live left as is).**
  - Symptom: when Year-by-Year is showing **women**, for example after a random open on
    `#gk-year-by-year`, and the address then changes to a **men's deep link without a gender prefix**,
    such as `#yearbook/1974`, the hash updates to `#yearbook/1974` but the view stays on the women's year.
  - This happens both inside the Squarespace iframe (parent address changed to `#yearbook/1974`) and
    on the standalone page (go to `#women/yearbook/2020`, then change the hash to `#yearbook/1974`).
  - Loading `#yearbook/1974` fresh works, and so does `#men/yearbook/1974`.
  - Cause: it predates this round. It reproduces on the previous commit `cdda653`. In `readHash()`,
    the gender only changes when the hash starts with `men/` or `women/`. A hash with no prefix keeps
    the current gender instead of meaning men. It became easier to hit once a no-year open could land on women.
  - Likely fix, not applied: in `readHash()`, treat a missing prefix on `yearbook`/`river`/`records`
    as men. Then rebuild, test and push.
  - What was tried: logging `replaceState`, `hashchange` and `postMessage` inside the iframe. The
    `top100-gk-sethash` message arrives and `hashchange` fires, but the view doesn't change when the
    current gender is women. When the random open landed on men, the same step switched to men 1974
    correctly. The parent embed script is not the cause.
  - Separately, the parent address bar follows iframe hash changes with up to about 500 ms delay,
    because the helper polls. It always caught up within 1 second in testing.
- The Random button is not shown on the Rank River or Records sub-tabs.

## 13. Open ideas

- The **footer date line** (e.g. "Men's rankings, 1920–2026 (2026 in progress)"): Billy decided to
  remove it, and it was removed in Round 6, together with the "Everybody Soccer · Top American
  Goalkeepers by Year" footer text.


## 61. Handoff to the next bot: Dec 17, 2026, ~11:40 PM ET (supersedes sections 14-60 where they differ)

### Live state: commit `1ffcb8a` (Dec 17, 2026, 10:14 PM ET)
All 8 updates from t96u-t103u are applied and live on https://billreno.github.io/top100/ (details in section 60):
- **1989 Men:** cleared Meola (#1) and Vanole (#2).
- **2011 Men:** cleared Guzan (#3).
- **2002 Women:** cleared Beene (#2).
- **2011 Women:** Loyden moved to #3 (Harris #4, Naeher #5), saved permanently, and cleared.
- **1998 Men:** cleared Friedel (#2).
- **1998 Women:** Noonan moved to #2 (Webber #3, Mead #4), saved permanently, and cleared.
- **2010 Men:** Guzan #3 and Hartman #4 (Rimando #5, Busch #6), saved permanently, and both cleared.
- **2010 Women:** Jenni Branam removed, Loyden moved to #3 (Harris #4, Naeher #5), saved permanently, and cleared;
  Kristin Luckenbill added at #15 (age 31, Sky Blue FC; the highest-ranked American in the Excel 2010 column not already in the top 15).

### Check tab columns now (8 columns, 2 rows of 4)
1. **1988 Men (828.0)**
2. **1988 Women (828.0)**
3. **2025 Women (826.8)**
4. **2024 Men (819.0)**
5. **2024 Women (819.0)**
6. **2009 Men (819.0)**
7. **2009 Women (819.0)**
8. **1997 Men (819.0)**

All 8 have fresh notes in `data/checked.json`. Next in line: 1997 Women (819.0, no note yet).

### Paused UI task (ready for the next bot): Rank River / Yearbook clicks (t95u, paused by t105u)
- Clicking anywhere on Rank River (a keeper line, dot, label, or an already-selected keeper) must NEVER switch to Yearbook.
- Clicking the **Yearbook** tab/button while a goalkeeper is selected in Rank River should open Yearbook at that keeper's
  **best year** (lowest numerical rank; if several years tie, choose one of the tied best years at random), with that keeper
  selected in the left profile panel.
- A WIP patch of `src/by-year/real-src/template-real.html` from the earlier paused attempt is on the box at
  `/workspace/rank-river-wip.patch`. It was made against template blob `16b2b4c`; `1ffcb8a` only changed the embedded
  checked JSON line, and on Dec 17 the patch applied cleanly to a copy of the `1ffcb8a` template (`git apply --check`).
  It has not been built, browser-tested, or committed. Inspect and verify it carefully before applying: today, dots, the
  year labels and the year hit areas in `drawRiver()` still call `goToYear()`; the patch removes those and makes dot
  clicks select the keeper, and makes the Yearbook tab call `openYearbookAtBest(state.keeper)` when coming from Rank River
  with a keeper selected. Rebuild without Excel (below), test in a browser, then commit.

### Build note (`alltimegkrank.xlsx` November headers)
`rebuild.sh`'s Excel step (`build_data.py`) currently fails on Billy's updated `alltimegkrank.xlsx`, because the women's
1982-2014 sheet header dates are November rather than December (`assert sorted(won_hist) == list(range(1982, 2015))` gets `[]`).
Until `build_data.py` is updated to accept November dates too, either fix that date parser first, or patch
`build_data.py` + `data-block-real.txt` + `data/checked.json` directly and run the non-Excel HTML/embed assembly
(see section 59 for the commands; also run `embed-age-team.py` if `age-team.json` changed). Always check `git diff`
afterwards so no historical data is lost.

### Guardrails
Never touch Squarespace, `ncaahistory`, `/workspace/top100-gh`, or `reference/100-best-goalkeepers.txt`
(md5 `0b706717e2736118e974ad511e67444e`). Never commit Excel files to `billreno/top100` (`*.xlsx` is gitignored).

## 60. Update: Dec 17, 2026, ~10:30 PM ET (supersedes sections 14-59 where they differ)

Billy's changes in this batch (t96u-t103u):
- **1989 Men:** checked #1 Tony Meola and #2 David Vanole ("clear meola/vanole 1989"). Old note removed.
- **2011 Men:** checked #3 Brad Guzan.
- **2002 Women:** checked #2 LaKeysia Beene.
- **2011 Women:** REORDER `('women', 2011): ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden']` (Loyden #3, Harris #4,
  Naeher #5); checked Loyden.
- **1998 Men:** checked #2 Brad Friedel.
- **1998 Women:** REORDER `('women', 1998): ['Briana Scurry', 'Tracy Noonan']` (Noonan #2, Webber #3, Mead #4); checked Noonan.
- **2010 Men:** REORDER `('men', 2010): ['Tim Howard', 'Brad Friedel', 'Brad Guzan', 'Kevin Hartman']` (Guzan #3, Hartman #4,
  Rimando #5, Busch #6, ...); checked Guzan and Hartman.
- **2010 Women:** Jenni Branam (then #5) removed completely; Kristin Luckenbill added at #15; Jillian Loyden moved to #3
  (Harris #4, Naeher #5). Saved in `build_data.py` (block just before `women = []`) and in `data-block-real.txt`. Checked Loyden.
  Luckenbill was picked because she is the highest-ranked American in the Excel 2010 column not already in the top 15 (Excel #8,
  ahead of Meghann Burke #9), was #6 in 2009 Women, and played 5 WPS games for Sky Blue FC in 2010 before retiring in July 2010.
  `age-team.json`: added Luckenbill 2010 = [31, "Sky Blue FC"].
- All 8 previous Check tab columns dropped out. No auto-clears.
- Check tab now (8 columns): 1988M, 1988W, 2025W, 2024M, 2024W, 2009M, 2009W, 1997M. Notes written for all 8.
- Rank River / Yearbook click behavior (t95u) is paused for later (t105u); not changed here.
- Built without Excel, as in section 59 (embed-age-team.py run as well because age-team.json changed).

## 59. Update: Dec 17, 2026, ~10:00 PM ET (supersedes sections 14-58 where they differ)

Billy's changes in this batch:
- **2002 Women:** checked #1 Kristin Luckenbill ("clear Kristin Luckenbill from 2002"). Note rewritten for #2-#4 Beene, Mullinix, Moore.
- **2000 Women:** checked #2 Briana Scurry and #3 Saskia Webber.
- **1990 Women:** checked #1 Mary Harvey.
- **2012 Men:** REORDER `('men', 2012): ['Tim Howard', 'Brad Guzan', 'Brad Friedel', 'Nick Rimando']` (Friedel #3 over Rimando #4);
  checked Friedel and Rimando.
- **1999 Men:** checked #2 Brad Friedel.
- **1999 Women:** REORDER `('women', 1999): ['Briana Scurry', 'Saskia Webber', 'Tracy Noonan']` (Webber #2, Noonan #3, Jen Mead #4);
  checked Webber and Noonan.
- **1989 Men:** `REORDER[('men', 1989)] = ['Tony Meola', 'David Vanole']`, placed after the 1989-1998 Keller-over-Friedel rule.
  Now Meola #1, Vanole #2, Keller #3, Friedel #4. Not cleared (Billy did not ask). Note updated for #1-#3.
- **2001 Women:** Scurry stays #2 and is checked. 2001 Women dropped off the Check tab.
- **Auto-clear:** 1989 Women #1 Mary Harvey. The USWNT played one match in 1989 (0-0 vs Poland, June 21), and Harvey started it
  (2020 USWNT Media Guide); Wyant and Maslin had no 1989 caps. 1989 Women then dropped off the Check tab.
- Notes added for newly shown columns: 2011 Men, 2011 Women, 1998 Men, 1998 Women, 2010 Men, 2010 Women.
- Check tab now (8 columns): 2002W, 1989M, 2011M, 2011W, 1998M, 1998W, 2010M, 2010W.
- **Build caution:** `bash rebuild.sh` currently fails in `build_data.py` (`assert sorted(won_hist) == list(range(1982, 2015))`, got `[]`)
  with the Dec 17 `alltimegkrank.xlsx` from Billy's Mac, because the `w.historic.rank` header dates are November, not December.
  For check-off/note/rank-patch updates, rebuild without Excel instead:
  `cd by-year/real-src && python3 embed-checked.py && python3 build-real.py && python3 patch-nav.py ../../reference/100-best-goalkeepers.txt ../../squarespace-code-block.txt integrate && cp ../../squarespace-code-block.txt ../../100-best-goalkeepers-with-year-by-year.txt && python3 build-index.py`
  (in the repo the integrated output is `src/squarespace-code-block.txt`; remove the temporary `100-best-goalkeepers-with-year-by-year.txt` afterwards).
  If a rank changes, patch `data-block-real.txt` by hand to match the REORDER. Verified this assembly reproduces eb439ac byte-for-byte before changes.
- Box bundle `/workspace/mac-staging/handoff-bundle/` synced to repo sources; its `alltimegkrank.xlsx` refreshed from Billy's Mac.

## 58. Update: Dec 17, 2026, ~8:45 PM ET (supersedes sections 14–57 where they differ)

Billy (t206u): "reorganize 2002 women to what you think would be best but don't clear anyone". Billy (t207u): "1990 men meola should be 1 and clear him. vanole 2 and clear him. keller 3 and clear him".

- **2002 Women:** REORDER now Luckenbill, Beene, Mullinix, Moore, Scurry, Pagliarulo, Greathouse, Noonan, Wilson, Solo, Barnhart,
  Branam (#13-#15 Pells, Carson, Slater unchanged). Nothing checked (0 clears).
  Before: Solo, Mullinix, Pagliarulo, Noonan, Scurry, Beene, Moore, Barnhart, Luckenbill, Branam, ...
  Note rewritten for #1-#3.
- **1990 Men:** REORDER override after the 1989-1998 Keller-over-Friedel rule: Meola, Vanole, Keller. All three were already listed.
  Before: Keller, Friedel, Meola, Dodd, Vanole. After: Meola, Vanole, Keller, Friedel, Dodd, Duback, ...
  Checked #1-#3.
- **1989 Men** surfaced on the Check tab; note added for #1-#3: Meola, Vanole, Keller. No auto-clears.

## 57. Update: Dec 17, 2026, ~8:40 PM ET (supersedes sections 14–56 where they differ)

Billy (t203u): "yeah beene at 1 and then clear her" (2001 Women). Billy (t204u): "clear 3-5 for men 2013".

- **2001 Women:** LaKeysia Beene moved from #6 to #1 via REORDER `('women', 2001): ['LaKeysia Beene']`; the rest keep relative order
  (2 Scurry, 3 Noonan, 4 Mullinix, 5 Pagliarulo, 6 Solo). Beene checked at #1.
  Note rewritten for #2-#4: Briana Scurry, Jaime Pagliarulo, Siri Mullinix (2001 WUSA stats from StatsCrew).
- **2013 Men:** checked #3 Brad Friedel, #4 Nick Rimando, #5 Steve Clark. 2013 Men drops off the Check tab.
- **1999 Women** surfaced on the Check tab (8th); note added for #2-#4: Saskia Webber, Tracy Noonan, Jen Mead.
- No auto-clears.

## 56. Update: Dec 17, 2026, ~8:30 PM ET (supersedes sections 14–55 where they differ)

Billy (t202u): "unclear scurry for 2001. number one should probably be mullinix or beene? what do you think?"

- **2001 Women:** unchecked #1 Briana Scurry. No reorder (Billy is deciding between Mullinix and Beene for #1).
  Note rewritten: case for #1-#3 LaKeysia Beene, Briana Scurry, Siri Mullinix.

## 55. Update: Dec 17, 2026, ~8:30 PM ET (supersedes sections 14–54 where they differ)

Billy: t200u "1991 top 3 should be meola/dodd/keller and clear them"; t201u "1991 should be harvey / maslin / griffin
for top 3 and clear them".

- **1991 Men:** override added after the 1992/1993 overrides: `REORDER[('men', 1991)] = ['Tony Meola', 'Mark Dodd', 'Kasey Keller']`.
  Before: 1 Kasey Keller, 2 Brad Friedel, 3 Tony Meola, 4 Mark Dodd, 5 Jeff Duback.
  After: 1 Tony Meola, 2 Mark Dodd, 3 Kasey Keller, 4 Brad Friedel, 5 Jeff Duback. #6-#15 unchanged. Meola, Dodd, Keller checked off.
- **1991 Women:** Harvey, Maslin and Griffin were all on the list. The normal REORDER runs before the 1991 slot step that
  adds Kim Maslin, so the top-3 reorder is applied after SLOT_WOMEN_2 instead.
  Before: 1 Mary Harvey, 2 Kim Wyant, 3 Kim Maslin, 4 Janine Szpara, 5 Amy Griffin.
  After: 1 Mary Harvey, 2 Kim Maslin, 3 Amy Griffin, 4 Kim Wyant, 5 Janine Szpara. #6-#15 unchanged. Harvey, Maslin, Griffin checked off.
- **Check tab (8 shown):** 2002 Women, 2001 Women, 2013 Men, 1990 Men, 1990 Women, 2000 Women, 2012 Men, 1999 Men.
  Wrote next-three notes for newly surfaced 2012 Men and 1999 Men; the other six shown notes were still accurate. No auto-clears.

## 54. Update: Dec 17, 2026, ~8:25 PM ET (supersedes sections 14–53 where they differ)

Billy (t199u): "clear 3-5 for 2014 men".

- **2014 Men:** checked off #3 Brad Friedel, #4 Nick Rimando, #5 Steve Clark (Howard and Guzan stay checked).
- **Check tab (8 shown):** 2002 Women, 1991 Men, 1991 Women, 2001 Women, 2013 Men, 1990 Men, 1990 Women, 2000 Women.
  2014 Men dropped out. 2000 Women rolled in; its old note still listed Mullinix (#1, now checked), so it was
  rewritten for #2-#4 Scurry, Webber, Mead. The other six shown notes were still accurate. No auto-clears.

## 53. Update: Dec 17, 2026, ~8:25 PM ET (supersedes sections 14–52 where they differ)

Billy (t198u), replying to t197u: "i meant 2002".

- **1992 Women:** undid the Scurry move. `REORDER` back to ['Mary Harvey', 'Amy Griffin'].
  Top 5: 1 Mary Harvey (checked), 2 Amy Griffin (checked), 3 Briana Scurry, 4 Kim Wyant, 5 Janine Szpara. #6-#15 unchanged.
- **2002 Women:** unchecked Briana Scurry and moved her from #1 to #5.
  Before: 1 Briana Scurry (checked), 2 Hope Solo, 3 Siri Mullinix, 4 Jaime Pagliarulo, 5 Tracy Noonan.
  After: 1 Hope Solo, 2 Siri Mullinix, 3 Jaime Pagliarulo, 4 Tracy Noonan, 5 Briana Scurry. #6-#15 unchanged.
  2002 Women now has no check-offs.
- **Check tab (8 shown):** 2002 Women, 2014 Men, 1991 Men, 1991 Women, 2001 Women, 2013 Men, 1990 Men, 1990 Women.
  2002 Women note rewritten for #1-#3 Solo, Mullinix, Pagliarulo; the other seven shown notes were still accurate.
  No auto-clears.

## 52. Update: Dec 17, 2026, ~8:20 PM ET (supersedes sections 14–51 where they differ)

Billy: t195u "clear 2/3 for 2003 women"; t196u "clear 1/2 for 1992 men"; t197u "unclear scurry for 1992 and move her to 5".

- **2003 Women:** checked off #2 Siri Mullinix and #3 LaKeysia Beene (Scurry stays checked).
- **1992 Men:** checked off #1 Tony Meola and #2 Mark Dodd.
- **1992 Women:** `REORDER` now ['Mary Harvey', 'Amy Griffin', 'Kim Wyant', 'Janine Szpara', 'Briana Scurry'].
  Before: 1 Mary Harvey, 2 Amy Griffin, 3 Briana Scurry, 4 Kim Wyant, 5 Janine Szpara.
  After: 1 Mary Harvey, 2 Amy Griffin, 3 Kim Wyant, 4 Janine Szpara, 5 Briana Scurry. #6-#15 unchanged.
  Scurry was not checked off for 1992 Women, so nothing to uncheck; Harvey and Griffin stay checked.
- **Check tab (8 shown):** 2002 Women, 2014 Men, 1991 Men, 1991 Women, 2001 Women, 2013 Men, 1990 Men, 1990 Women.
  Wrote next-three notes for newly surfaced 1990 Men and 1990 Women; the other six shown notes were still accurate.
  No auto-clears.

## 51. Update: Dec 17, 2026, ~8:20 PM ET (supersedes sections 14–50 where they differ)

Billy (t194u): "92 women should be harvey / griffin 1/2 and clear them".

- **1992 Women:** `REORDER` ('women', 1992) = ['Mary Harvey', 'Amy Griffin']. Both were already on the list.
  Before: 1 Mary Harvey, 2 Briana Scurry, 3 Kim Wyant, 4 Janine Szpara, 5 Amy Griffin.
  After: 1 Mary Harvey, 2 Amy Griffin, 3 Briana Scurry, 4 Kim Wyant, 5 Janine Szpara. #6-#15 unchanged.
  Harvey and Griffin checked off.
- **Check tab (8 shown):** 2003 Women, 1992 Men, 2002 Women, 2014 Men, 1991 Men, 1991 Women, 2001 Women, 2013 Men.
  1992 Women dropped out. Wrote a next-three note for newly surfaced 2013 Men; the other seven shown notes were
  still accurate. No auto-clears.

## 50. Update: Dec 17, 2026, ~8:15 PM ET (supersedes sections 14–49 where they differ)

Billy (t190u-t193u): 2003 Women top 4 = Scurry, Mullinix, Beene, Solo ("solo at 4").

- **2003 Women:** LaKeysia Beene was not in the 2003 top 15; added her and dropped #15 Allison Whitworth.
  Then set top 4 (code right after REPLACE_WOMEN in `build_data.py`).
  Before: 1 Briana Scurry, 2 Hope Solo, 3 Siri Mullinix, 4 Nicole Barnhart, 5 Jenni Branam, ... 15 Allison Whitworth.
  After: 1 Briana Scurry, 2 Siri Mullinix, 3 LaKeysia Beene, 4 Hope Solo, 5 Nicole Barnhart, ... 15 Cori Alexander.
  Check-offs unchanged (Scurry only); #2-#4 not cleared.
- **Check tab (8 shown):** 2003 Women, 1992 Men, 1992 Women, 2002 Women, 2014 Men, 1991 Men, 1991 Women, 2001 Women.
  2003 Women note rewritten for #2-#4 Mullinix, Beene, Solo; the other seven shown notes were still accurate. No auto-clears.

## 49. Update: Dec 17, 2026, ~8:10 PM ET (supersedes sections 14–48 where they differ)

Billy (t189u): "1992 should be meola / dodd. keller should be below friedel".

- **1992 Men:** override added right after the 1989-1998 Keller-over-Friedel loop (like 1993):
  `REORDER[('men', 1992)] = ['Tony Meola', 'Mark Dodd', 'Brad Friedel', 'Kasey Keller']`.
  Before: 1 Kasey Keller, 2 Brad Friedel, 3 Tony Meola, 4 Mark Dodd.
  After: 1 Tony Meola, 2 Mark Dodd, 3 Brad Friedel, 4 Kasey Keller. #5-#15 unchanged. No check-offs (Billy did not ask).
- **Check tab (8 shown):** 2003 Women, 1992 Men, 1992 Women, 2002 Women, 2014 Men, 1991 Men, 1991 Women, 2001 Women.
  1992 Men note rewritten for the new order; the other seven shown notes were still accurate. No auto-clears.

## 48. Update: Dec 17, 2026, ~8:10 PM ET (supersedes sections 14–47 where they differ)

Billy (t188u): "put betos at 3 for 2016 and clear".

- **2016 Women:** `REORDER` ('women', 2016) = ['Alyssa Naeher', 'Ashlyn Harris', 'Michelle Betos'].
  Before: 1 Alyssa Naeher, 2 Ashlyn Harris, 3 Brittany Cameron, 4 Libby Stout, 5 Michele Dalton, 6 Michelle Betos.
  After: 1 Alyssa Naeher, 2 Ashlyn Harris, 3 Michelle Betos, 4 Brittany Cameron, 5 Libby Stout, 6 Michele Dalton.
  #7-#15 unchanged. Betos checked off (Naeher and Harris stay checked).
- **Check tab (8 shown):** 2003 Women, 1992 Men, 1992 Women, 2002 Women, 2014 Men, 1991 Men, 1991 Women, 2001 Women.
  2016 Women dropped out. Wrote a next-three note for newly surfaced 2001 Women; the other seven shown notes were
  still accurate. No auto-clears.

## 47. Update: Dec 17, 2026, ~8:15 PM ET (supersedes sections 14–46 where they differ)

Billy (t187u): "1993 women should be webber first then harvey. clear those two".

- **1993 Women:** `REORDER` ('women', 1993) = ['Saskia Webber', 'Mary Harvey']. Webber was already on the list (#5).
  Before: 1 Briana Scurry, 2 Mary Harvey, 3 Janine Szpara, 4 Kim Wyant, 5 Saskia Webber.
  After: 1 Saskia Webber, 2 Mary Harvey, 3 Briana Scurry, 4 Janine Szpara, 5 Kim Wyant. #6-#15 unchanged.
  Webber and Harvey checked off.
- **Check tab (8 shown):** 2016 Women, 2003 Women, 1992 Men, 1992 Women, 2002 Women, 2014 Men, 1991 Men, 1991 Women.
  1993 Women dropped out. Wrote a next-three note for newly surfaced 1991 Women; the other seven shown notes were
  still accurate. No auto-clears.

## 46. Update: Dec 17, 2026, ~8:10 PM ET (supersedes sections 14–45 where they differ)

Billy (t186u): "1993 should be meola then friedel for 1/2. clear them".

- **1993 Men:** the 1989-1998 loop sets `REORDER` ('men', y) = ['Kasey Keller', 'Brad Friedel']; a line right after it
  now overrides 1993 only: `REORDER[('men', 1993)] = ['Tony Meola', 'Brad Friedel', 'Kasey Keller']`.
  Before: 1 Kasey Keller, 2 Brad Friedel, 3 Tony Meola. After: 1 Tony Meola, 2 Brad Friedel, 3 Kasey Keller.
  #4-#15 unchanged. Meola and Friedel checked off. Other 1989-1998 Men years unchanged.
- **Check tab (8 shown):** 1993 Women, 2016 Women, 2003 Women, 1992 Men, 1992 Women, 2002 Women, 2014 Men, 1991 Men.
  1993 Men dropped out. Wrote a next-three note for newly surfaced 1991 Men; the other seven shown notes were still
  accurate. No auto-clears.

## 45. Update: Dec 17, 2026, ~8:05 PM ET (supersedes sections 14–44 where they differ)

Billy (t185u): "put harris over franch for the number two spot and clear her (2018)".

- **2018 Women:** `REORDER` ('women', 2018) = ['Alyssa Naeher', 'Ashlyn Harris', 'Adrianna Franch'].
  Before: 1 Alyssa Naeher, 2 Adrianna Franch, 3 Katie Fraine, 4 Haley Kopmeyer, 5 Ashlyn Harris.
  After: 1 Alyssa Naeher, 2 Ashlyn Harris, 3 Adrianna Franch, 4 Katie Fraine, 5 Haley Kopmeyer, 6 Aubrey Kingsbury.
  #7-#15 unchanged. Harris checked off (Naeher and Franch stay checked).
- **Check tab (8 shown):** 1993 Men, 1993 Women, 2016 Women, 2003 Women, 1992 Men, 1992 Women, 2002 Women, 2014 Men.
  2018 Women dropped out. Wrote a next-three note for newly surfaced 2014 Men; the other seven shown notes were
  still accurate. No auto-clears.

## 44. Update: Dec 17, 2026, ~8:00 PM ET (supersedes sections 14–43 where they differ)

Billy: t180u "clear 2-4 for 2012 women"; t181u "2000 women should have mullinix number one and clear that.";
t182u "clear barnhart for 2009 women"; t183u "scurry should be number 2 for 2007. clear her after that";
t184u "clear top 3 for 1995 women".

- **2012 Women:** checked off #2 Nicole Barnhart, #3 Jillian Loyden, #4 Alyssa Naeher (Solo stays checked).
- **2000 Women:** `REORDER` ('women', 2000) = ['Siri Mullinix']; Billy's Webber slot moved from #2 to #3 so the
  keepers above Mullinix shift down one; Fahey stays #8.
  Before: 1 Scurry, 2 Webber, 3 Mead, 4 Noonan, 5 Pagliarulo, 6 Mullinix. After: 1 Siri Mullinix, 2 Briana Scurry,
  3 Saskia Webber, 4 Jen Mead, 5 Tracy Noonan, 6 Jaime Pagliarulo, 7 Shelley Finger, 8 Erin Fahey. All 15 kept.
  Mullinix checked off.
- **2009 Women:** checked off #2 Nicole Barnhart (Solo stays checked).
- **2007 Women:** `REORDER` now ['Hope Solo', 'Briana Scurry', 'Nicole Barnhart', 'Jenni Branam']. Scurry checked off.
- **1995 Women:** checked off #1-#3 Briana Scurry, Saskia Webber, Mary Harvey.
- **Check tab (8 shown):** 2018 Women, 1993 Men, 1993 Women, 2016 Women, 2003 Women, 1992 Men, 1992 Women, 2002 Women.
  2012, 2000, 2009, 2007 and 1995 Women dropped out. Wrote next-three notes for the newly surfaced 1992 Men,
  1992 Women and 2002 Women; the other five shown notes were still accurate. No auto-clears.

## 43. Update: Dec 17, 2026, ~7:50 PM ET (supersedes sections 14–42 where they differ)

Billy (t171u, follow-up t179u "think you missed this?"): "i am looking at 2012 women and naeher and harris should be beneath
barnhart/loyden".

- **2012 Women:** `REORDER` entry added: ['Hope Solo', 'Nicole Barnhart', 'Jillian Loyden', 'Alyssa Naeher', 'Ashlyn Harris'].
  Before: 1 Hope Solo, 2 Alyssa Naeher, 3 Ashlyn Harris, 4 Nicole Barnhart, 5 Jillian Loyden.
  After: 1 Hope Solo, 2 Nicole Barnhart, 3 Jillian Loyden, 4 Alyssa Naeher, 5 Ashlyn Harris. #6–#15 unchanged.
- Check tab note for 2012 Women updated to say the current order holds; check-offs unchanged (Solo only).

## 42. Update: Dec 17, 2026, ~7:40 PM ET (supersedes sections 14–41 where they differ)

Billy (t173u): "just show me the top 8 years that need to be checked, not 10".

- **Check tab:** now shows the top 8 year/gender lists (2 rows of 4) instead of 10 (2 rows of 5).
  `template-real.html`: `.ck-cols` grid `repeat(5,…)` -> `repeat(4,…)` (desktop and both 820px rules);
  `checkEntries().slice(0, 10)` -> `slice(0, 8)`. 14.3 (2c) updated to 8 shown columns.
- No check-offs or Check tab notes changed; all notes from 6a7769b and the 2013 Women #2 Barnhart change (02fe8e3) kept.

## 41. Update: Dec 17, 2026, ~6:45 PM ET (supersedes sections 14–40 where they differ)

Billy (t172u): "nicole barnhart should be number two for 2013".

- **2013 Women:** @@REORDER@@ entry changed to ['Hope Solo', 'Nicole Barnhart', 'Alyssa Naeher'].
  Before: 1 Hope Solo, 2 Alyssa Naeher, 3 Nicole Barnhart, 4 Ashlyn Harris. After: 1 Hope Solo, 2 Nicole Barnhart,
  3 Alyssa Naeher, 4 Ashlyn Harris. #4–#15 unchanged; all 15 kept.
- Check-offs for 2013 Women (Solo, Naeher, Barnhart) are by name, so they stay correct with Barnhart at #2. No check-off or
  Check tab note changes.

## 40. Update: Dec 17, 2026, ~6:45 PM ET (supersedes sections 14–39 where they differ)

Billy (t171u): "how about when giving a reasoning for the next ranks, you make a case for what you think should be the next
three, considering all the gks listed (or even ones not). i am looking at 2012 women and naeher and harris should be beneath
barnhart/loyden"

### New Check tab note standard (add to 14.3)
- Each Check tab note makes a case for **the next three unchecked slots**, considering every unchecked goalkeeper in that
  year's top 15 and any strong unlisted candidate, not just the keepers currently in those slots.
- Format: lead with "#a-#c: Name, Name, Name", then short verified evidence, then say whether the current order holds or
  who is currently sitting in those slots. Verified facts only.
- Notes only: do not reorder lists or add check-offs unless Billy asks.

### This pass
- Rewrote the notes for all 10 shown columns: 2012, 2000, 2009, 2007, 1995, 2018, 2016 and 2003 Women, and 1993 Men and
  1993 Women. No reorders, no check-off changes.

## 39. Update: Dec 17, 2026, ~5:42 PM ET (supersedes sections 14–38 where they differ)

Billy (t167u) gave the 1982 Women top 15.

- **1982 Women** replaced via @@REPLACE_LIST_WOMEN@@ in @@by-year/real-src/build_data.py@@:
  1 Mary Lou Breen, 2 Marianne Johnson, 3 Lori Farber Taylor, 4 Joan Schockow, 5 Beth Huber, 6 Sue O'Hare, 7 Jeanne Paul,
  8 Monica Hall, 9 Linda Hilberath, 10 Lisa Frumhoff, 11 Robyn Waltz, 12 Gina Burrows, 13 Ruth Harker, 14 Kim Wyant,
  15 Lori Kats.
- Previous 1982 Women: Marianne Johnson, Kats, Schockow, Huber, O'Hare, Harker, Wyant, Maslin, Harvey, Griffin, Burrows,
  Szpara, DeSantis, Richter, Taggart.
- All spellings match existing data (Sue O'Hare straight apostrophe). Lori Farber Taylor has no birth year, so no age.
- Check tab untouched.

## 38. Update: Dec 17, 2026, ~5:40 PM ET (supersedes sections 14–37 where they differ)

Billy (t166u) gave the 1983 Women top 15.

- **1983 Women** replaced via @@REPLACE_LIST_WOMEN@@ in @@by-year/real-src/build_data.py@@. 1983 Women already existed
  (from the Excel @@w.historic.rank@@ December ranks, 1982–2014), so this replaces that list:
  1 Mary Lou Breen, 2 Lori Farber Taylor, 3 Beth Huber, 4 Sue O'Hare, 5 Joan Schockow, 6 Gina Burrows, 7 Ruth Harker,
  8 Kim Wyant, 9 Jeanne Paul, 10 Monica Hall, 11 Linda Hilberath, 12 Lisa Frumhoff, 13 Robyn Waltz, 14 Ellen Corliss,
  15 Mary Harvey.
- Previous 1983 Women: Kats, Harker, Schockow, Wyant, Maslin, Huber, O'Hare, Harvey, Griffin, Burrows, Szpara, DeSantis,
  Richter, Taggart, Scurry.
- Spellings: goalkeepers.xlsx (@@ncaa.w@@) has "Lori Farber Taylor (UCLA)"; the site uses "Lori Farber Taylor" as Bill wrote.
  Sue O'Hare uses a straight apostrophe. Lori Farber Taylor has no birth year, so no age.
- Check tab untouched.

## 37. Update: Dec 17, 2026, ~5:35 PM ET (supersedes sections 14–36 where they differ)

Billy (t165u) gave the 1984 Women top 15.

- **1984 Women** replaced via @@REPLACE_LIST_WOMEN@@ in @@by-year/real-src/build_data.py@@:
  1 Kim Wyant, 2 Gina Burrows, 3 Ruth Harker, 4 Beth Huber, 5 Sue O'Hare, 6 Mary Harvey, 7 Gretchen Zigante, 8 Jeanne Paul,
  9 Monica Hall, 10 Linda Hilberath, 11 Lisa Frumhoff, 12 Robyn Waltz, 13 Kim Maslin, 14 Kathleen O’Dell, 15 Kathy Kostic.
- Previous 1984 Women: Kats, Wyant, Maslin, Harker, Schockow, Harvey, Griffin, Szpara, Burrows, DeSantis, Richter, Taggart,
  Scurry, Webber, Wall.
- Spellings: Sue O'Hare uses a straight apostrophe (as in the data and goalkeepers.xlsx); Kathleen O’Dell uses the curly
  apostrophe (U+2019, as in goalkeepers.xlsx). Kathy Kostic has no birth year, so no age.
- Check tab untouched.

## 36. Update: Dec 17, 2026, ~5:25 PM ET (supersedes sections 14–35 where they differ)

- **1986 Women** (t162u, commit 9bd6d4d, section 35): Bill's #1–#14 with Barb Wickstrand at #15.
- **Wickstrand 1987–1989** (t163u: "barb wickstrand should be in the top 15 from 1986-1989"), @@WICKSTRAND_WOMEN@@ in
  @@by-year/real-src/build_data.py@@, applied after @@REPLACE_LIST_WOMEN@@:
  - 1987 Women: #15 Barb Wickstrand, replacing Melissa Gambrell (bottom of Bill's 1987 list). Wickstrand was a 1987 ISAA
    third-team All-American and NC State's senior starter.
  - 1988 Women: #10 Barb Wickstrand, replacing Heather Taggart (#10, lowest keeper outside Bill's #11–#15, so those stay).
  - 1989 Women: #12 Barb Wickstrand, replacing Heather Taggart (#12, not one of Bill's 1989 slots, so those stay).
  - Wickstrand played at NC State 1984–87 (record book), so she was no longer a college keeper in 1988–89; added anyway
    per Bill.
- **1985 Women** (t164u), via @@REPLACE_LIST_WOMEN@@: 1 Gretchen Zigante, 2 Kim Wyant, 3 Kim Maslin, 4 Lori Kats,
  5 Gina Burrows, 6 Ruth Harker, 7 Mary Harvey, 8 Joan Schockow, 9 Barb Wickstrand, 10 Kathleen O’Dell, 11 Kathy Kostic,
  12 Tracee Whitley, 13 Janine Szpara, 14 Noreen Paris, 15 Jan Holland (UMass; 1985 NCAA semifinalist, 0.28 GAA per the
  UMass record book).
- Check tab untouched.

## 35. Update: Dec 17, 2026, ~5:20 PM ET (supersedes sections 14–34 where they differ)

Billy (t162u) gave 1986 Women #1–#14 and picked Barb Wickstrand for #15.

- **1986 Women** replaced via @@REPLACE_LIST_WOMEN@@ in @@by-year/real-src/build_data.py@@:
  1 Gretchen Zigante, 2 Kim Wyant, 3 Kim Maslin, 4 Mary Harvey, 5 Lori Kats, 6 Kathleen O’Dell, 7 Joan Schockow,
  8 Kathy Kostic, 9 Amy Griffin, 10 Janine Szpara, 11 Tracee Whitley, 12 Carla DeSantis, 13 Jen Starr, 14 Anne Sherow,
  15 Barb Wickstrand.
- Previous 1986 Women: Kats, Wyant, Maslin, Harvey, Schockow, Griffin, Szpara, DeSantis, Richter, Taggart, Scurry, Webber,
  Wall, Eddy, Mead.
- Kathleen O’Dell uses the curly apostrophe (U+2019) as in goalkeepers.xlsx. Kathy Kostic has no birth year there, so no age.
- Check tab untouched.

## 34. Update: Dec 17, 2026, ~5:10 PM ET (supersedes sections 14–33 where they differ)

Billy (t161u) gave the full 1987 Women top 15.

- **1987 Women** replaced via new @@REPLACE_LIST_WOMEN@@ in @@by-year/real-src/build_data.py@@:
  1 Gretchen Zigante, 2 Kim Wyant, 3 Kim Maslin, 4 Mary Harvey, 5 Lori Kats, 6 Joan Schockow, 7 Amy Griffin, 8 Tracee Whitley,
  9 Janine Szpara, 10 Anne Sherow, 11 Noreen Paris, 12 Linn Gassaway, 13 Carla DeSantis, 14 Lindsay Brecher, 15 Melissa Gambrell.
- Previous 1987 Women: Wyant, Maslin, Harvey, Griffin, Szpara, DeSantis, Richter, Taggart, Scurry, Webber, Wall, Eddy, Mead,
  Finger, Noonan.
- Spellings match goalkeepers.xlsx exactly; no duplicates. Ages filled automatically where birth years exist; Paris,
  Gassaway and Gambrell have no birth year there.
- No 1987 Women check-offs in checked.json. Check tab untouched.

## 33. Update: Dec 17, 2026, ~5:05 PM ET (supersedes sections 14–32 where they differ)

Billy (t159u): "1988 11-15 should be: Jen Starr, Melissa Gambrell, Wendy Johanson, Kathy Carter, Andrea Rippe".

- **1988 Women:** #11 Jen Starr, #12 Melissa Gambrell, #13 Wendy Johanson, #14 Kathy Carter, #15 Lindsay Brecher
  (added to @@SLOT_WOMEN_2@@ in @@by-year/real-src/build_data.py@@). Replaced Sue Wall, Skye Eddy, Jen Mead, Shelley Finger
  and Tracy Noonan (the previous #11–#15). #1–#10 unchanged. Jen Starr is 21 in 1988 (born 1967); the other four have no
  birth year in goalkeepers.xlsx.
- Follow-up (t160u): "actually bump rippe for brecher" — #15 changed from Andrea Rippe to Lindsay Brecher
  (21 in 1988).
- Check tab untouched.

## 32. Update: Dec 17, 2026, ~5:10 PM ET (supersedes sections 14–31 where they differ)

Billy (t157u/t158u) added more women's historical slots for 1989–1991 and said "drop from the top 15 who you think is best".

### Changes (@@SLOT_WOMEN_2@@ in @@by-year/real-src/build_data.py@@, applied after @@SLOT_WOMEN@@)
Unlike @@SLOT_WOMEN@@ (which compacts the list), this pass keeps every remaining keeper in its current slot; the requested
keepers take their slots, and keepers they displace fill the gaps left by dropped keepers.
- **1991 Women:** Wendy Logan #9. Dropped Jen Mead (was #9). Maslin #3 and Walker #11 unchanged.
- **1990 Women:** Kathy Carter #12, Andrea Rippe #13, Deb Tripaldi #14, Wendy Logan #15. Dropped Jen Mead, Shelley Finger,
  Tracy Noonan and Erin Fahey (the previous #12–#15). Gegg #4, Proost #8 and Brecher #9 unchanged.
- **1989 Women:** removed Briana Scurry. Jen Starr #8, Melissa Gambrell #9, Wendy Johanson #10, Kathy Carter #13,
  Andrea Rippe #14, Deb Tripaldi #15. Also dropped Sue Wall, Skye Eddy, Shelley Finger, Tracy Noonan and Erin Fahey.
- Ages: only Jen Starr has a birth year in goalkeepers.xlsx (1967, age 22 in 1989). Logan, Carter, Rippe, Tripaldi,
  Gambrell and Johanson have no birth year there, so their ages stay blank.
- Check tab untouched (none of 1989–1991 Women are in the top 10 columns).

## 31. Update: Dec 17, 2026, ~5:05 PM ET (supersedes sections 14–30 where they differ)

Billy asked for 10 Check tab columns instead of 5, and refined the auto-clear rule (t156u):
"only do this if it's for the ten lists showing. if the list isn't going to be shown, you can hold off for now".

### Changes
- **Check tab shows 10 columns** (@@checkEntries().slice(0, 10)@@ in @@by-year/real-src/template-real.html@@, was 5).
  The CSS grid stays at 5 columns per row, so the 10 columns show as 2 rows of 5 at the same column width.
- **Scoped auto-clear rule** recorded in 14.3: auto-clear only within the 10 columns currently showing; hold off on lists
  that are not shown until they surface into the top 10.
- **One pass on the newly surfaced columns:** auto-cleared the top unchecked keeper in 2005 Women (Barnhart),
  1994 Men (Keller), 1994 Women (Scurry) and 2004 Women (Scurry). Those four then dropped out, and 1993 Men, 1993 Women,
  2016 Women and 2003 Women surfaced. No further auto-clears (one pass only). Total check-offs: 166 (was 162).
- Notes written for 2018, 2016 and 2003 Women and for 1993 Men and 1993 Women. All 10 columns have notes.

### Check tab columns now
1. **2012 Women (976.5):** Naeher, Harris, Barnhart.
2. **2000 Women (972.0):** Scurry, Webber, Mead.
3. **2009 Women (945.0):** Barnhart, Branam, Harris.
4. **2007 Women (924.0):** Barnhart, Branam, Scurry.
5. **1995 Women (912.0):** Scurry, Webber, Harvey.
6. **2018 Women (900.9):** Fraine, Kopmeyer, Harris.
7. **1993 Men (888.0):** Keller, Friedel, Meola.
8. **1993 Women (888.0):** Scurry, Harvey, Szpara.
9. **2016 Women (882.7):** Cameron, Stout, Dalton.
10. **2003 Women (882.0):** Solo, Mullinix, Barnhart.

## 30. Update: Dec 17, 2026, ~5:00 PM ET (supersedes sections 14–29 where they differ)

Billy (t154u): "i'm going to tell you to add some gks at certain slots. i know this will bump someone out of the top 15.
just remove whoever you think has the weakest case to be there." followed by 14 women's slot additions.

### Changes (@@SLOT_WOMEN@@ in @@by-year/real-src/build_data.py@@, applied after @@REPLACE_WOMEN@@)
None of the 14 keepers was already in that year's top 15, so each addition dropped one keeper.
- **2006 Women:** Aly Winget #10. Dropped Robyn Jones (#15; W-League New Jersey Wildcats).
- **2000 Women:** Saskia Webber #2, Erin Fahey #8. Dropped Emily Shaw (#15) and Danielle Dion (#12).
- **1998 Women:** Karen Richter #7. Dropped Danielle Dion (#13).
- **1996 Women:** Mary Harvey #5, Jen Grissinger #11. Dropped Meredith Flaherty (#15) and Danielle Dion (#13).
- **1995 Women:** Karen Romero #10, Maja Hansen #12, Melissa Carr #15. Dropped Danielle Dion (#15) and Jaime Pagliarulo (#14).
- **1991 Women:** Kim Maslin #3, Lori Walker #11. Dropped Sue Wall (#10) and Skye Eddy (#11).
- **1990 Women:** Gretchen Zigante #4, Merridee Proost #8, Lindsay Brecher #9. Dropped Sue Wall (#11), Skye Eddy (#12) and Heather Taggart (#10).
- Names match the existing data (Aly Winget, Saskia Webber, Kim Maslin, etc.); no duplicates.
- **Ages:** @@build_age_team.py@@ now also reads birth years from @@goalkeepers.xlsx@@ sheets @@to do@@ and @@ncaa.w@@,
  only for women with no birth year from the existing sources. Romero 1995 age 24, Walker 1991 age 24, Proost 1990 age 22,
  Brecher 1990 age 23 are now filled; Melissa Carr has no birth year in the Excel, so her age stays n/a. No existing age changed.
- **Check tab:** 2000 Women top 3 is now Scurry, Webber, Mead; its note was rewritten briefly. No auto-clears.

### Check tab columns now
1. **2012 Women (976.5):** Naeher, Harris, Barnhart.
2. **2000 Women (972.0):** Scurry, Webber, Mead.
3. **2009 Women (945.0):** Barnhart, Branam, Harris.
4. **2007 Women (924.0):** Barnhart, Branam, Scurry.
5. **1995 Women (912.0):** Scurry, Webber, Harvey.

## 29. Update: Dec 17, 2026, ~4:45 PM ET (supersedes sections 14–28 where they differ)

Billy said: "clear top two 2014 women", "1995 justin bryant should be listed at 15. remove matt reis",
"add Briana Scurry to the fifteen slot for 2008-2010 and remove whoever you think has the weakest case to be in there",
and the new standing rule: "if the top goalkeeper that hasn't been cleared has such an obvious correct positioning, clear that gk and let's move on".

### Standing rule added to 14.3
- Besides auto-clearing a column's top 3 unchecked keepers when all 3 are clearly right, if the top unchecked keeper in an
  active Check tab column is obviously correctly placed on verified stats (even if the keepers below have open questions),
  auto-clear that one keeper on its own, then re-evaluate and move on. Keep each pass short.

### Changes
- **Check-offs (Bill):** 2014 Women #2 Alyssa Naeher and #3 Ashlyn Harris (Solo was already checked).
- **Auto-clears under the new rule (top unchecked keeper only):** 2001 Women Scurry, 2011 Women Barnhart, 1999 Men Keller,
  1999 Women Scurry, 1998 Men Keller, 2010 Women Barnhart, 1998 Women Scurry, 1997 Men Keller, 1997 Women Scurry,
  1996 Men Keller, 1996 Women Scurry, 1995 Men Keller. Total check-offs: 162 (was 148).
- **1995 Men:** @@REPLACE_MEN@@ in @@build_data.py@@ removes Matt Reis (#9); #10–#15 move up one and Justin Bryant is #15.
  Bryant is not in the Excel @@m.yearly@@ 1995 list (he was #28–#29 in the 1995 monthly @@m.historic.rank@@ columns).
  Age/team: Bryant 1995 shows age 29, team n/a.
- **2008–2010 Women:** @@REPLACE_WOMEN@@ in @@build_data.py@@ puts Briana Scurry at #15:
  2008 removed Michelle Betos (college senior at Georgia in 2008; first pro contract in 2009);
  2009 removed Robyn Jones (New Jersey Wildcats, W-League; no WPS minutes in 2009);
  2010 removed Kelsey Davis (Chicago Red Stars roster in 2010; no listed WPS appearances).
  Scurry age/team: 2008 age 37 team n/a; 2009 age 38 Washington Freedom; 2010 age 39 Washington Freedom.
- **Check tab:** notes cleared for columns that dropped out; notes written for 2009, 2007 and 1995 Women.

### Check tab columns now
1. **2012 Women (976.5):** Naeher, Harris, Barnhart.
2. **2000 Women (972.0):** Scurry, Mead, Noonan.
3. **2009 Women (945.0):** Barnhart, Branam, Harris.
4. **2007 Women (924.0):** Barnhart, Branam, Scurry.
5. **1995 Women (912.0):** Scurry, Webber, Harvey.

## 28. Update: Dec 17, 2026, ~4:12 PM ET (supersedes sections 14–27 where they differ)

Billy said: "clear scurry for 02 women as well" (after section 27).

### Changes
- **Check-offs:** #1 Briana Scurry checked off for 2002 Women. Total check-offs: 148 (was 147).
- **Check tab:** 2002 Women dropped out of the top 5; its note was cleared. 2011 Women rolled in; note written. No column was auto-cleared.

### Check tab columns now
1. **2014 Women (997.5):** Naeher, Harris, Loyden (Solo checked).
2. **2001 Women (984.0):** Scurry, Noonan, Mullinix.
3. **2012 Women (976.5):** Naeher, Harris, Barnhart (Solo checked).
4. **2000 Women (972.0):** Scurry, Mead, Noonan.
5. **2011 Women (966.0):** Barnhart, Harris, Naeher (Solo checked).

## 27. Update: Dec 17, 2026, ~4:10 PM ET (supersedes sections 14–26 where they differ)

Billy said: "clear the number one spot for the 05-03 women rankings".

### Changes
- **Check-offs:** #1 checked off for 2005 Women (Hope Solo), 2004 Women (Hope Solo) and 2003 Women (Briana Scurry).
  Total check-offs: 147 (was 144). No ranking changes.
- **Check tab:** 2005, 2004 and 2003 Women dropped out of the top 5; their notes were cleared. 2001 Women, 2012 Women and
  2000 Women rolled in; each got a note. No column was auto-cleared.

### Check tab columns now
1. **2014 Women (997.5):** Naeher, Harris, Loyden (Solo checked).
2. **2002 Women (996.0):** Scurry, Solo, Mullinix.
3. **2001 Women (984.0):** Scurry, Noonan, Mullinix.
4. **2012 Women (976.5):** Naeher, Harris, Barnhart (Solo checked).
5. **2000 Women (972.0):** Scurry, Mead, Noonan.

## 26. Update: Dec 17, 2026, ~2:35 AM ET (supersedes sections 14–25 where they differ)

Billy said: "clear top 2 for 2008 women", "can bump branam under luckebill for 2008", "clear hope for 2007 women",
"move surry up to 4 for 2007", and "clear top two women for 2006".

### Changes
- **2008 Women:** `REORDER` `('women', 2008): ['Hope Solo', 'Nicole Barnhart', 'Kristin Luckenbill', 'Jenni Branam']`.
  Luckenbill #3, Branam #4; #5–#15 unchanged.
- **2007 Women:** `REORDER` `('women', 2007): ['Hope Solo', 'Nicole Barnhart', 'Jenni Branam', 'Briana Scurry']`.
  Scurry #4; Luckenbill, Harris and the rest shift down one.
- **Check-offs:** 2008 Women Solo and Barnhart; 2007 Women Solo; 2006 Women Solo and Barnhart. Total check-offs: 144 (was 139).
- **Check tab:** 2008, 2007 and 2006 Women dropped out of the top 5; their notes were cleared. 2003 Women, 2014 Women and
  2002 Women rolled in; each got a note. No column was auto-cleared.

### Check tab columns now
1. **2005 Women (1032.0):** Solo, Barnhart, Branam.
2. **2004 Women (1020.0):** Solo, Scurry, Barnhart.
3. **2003 Women (1008.0):** Scurry, Solo, Mullinix.
4. **2014 Women (997.5):** Naeher, Harris, Loyden (Solo checked).
5. **2002 Women (996.0):** Scurry, Solo, Mullinix.

## 25. Update: Dec 17, 2026, ~2:20 AM ET (supersedes sections 14–24 where they differ)

Billy said: "bump barnhart over harris in 2013 and then clear those top 3" and then "clear solo from 2009-2013".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Changes
- **2013 Women:** `REORDER` in `by-year/real-src/build_data.py` now has `('women', 2013): ['Hope Solo', 'Alyssa Naeher', 'Nicole Barnhart']`.
  2013 Women is now Solo #1, Naeher #2, Barnhart #3, Harris #4; #5–#15 unchanged.
- **Check-offs:** 2013 Women #1 Solo, #2 Naeher, #3 Barnhart checked off; Hope Solo (#1) checked off for 2009, 2010, 2011 and 2012 Women.
  Total check-offs: 139 (was 132).
- **Check tab:** 2013–2009 Women dropped out of the top 5; their notes were cleared. 2008–2004 Women rolled in; each got a note.
  No column was auto-cleared, because each of 2008–2004 Women has a real case.

### Check tab columns now
1. **2008 Women (1068.0):** Solo, Barnhart, Branam.
2. **2007 Women (1056.0):** Solo, Barnhart, Branam.
3. **2006 Women (1044.0):** Solo, Barnhart, Branam.
4. **2005 Women (1032.0):** Solo, Barnhart, Branam.
5. **2004 Women (1020.0):** Solo, Scurry, Barnhart.

## 24. Update: Dec 17, 2026, ~2:15 AM ET (supersedes sections 14–23 where they differ)

Push 2: Billy's four Yearbook card UI edits. Source: `by-year/real-src/template-real.html` only (UI; no ranking data changed).
The Yearbook profile panel on the left (`renderProfile`, `.yb-prof-*`) and the Yearbook cards on the right (`.yb-card`)
are only used by the Yearbook view. The Top 100 tab has its own grid (`.gk-square`) and modal, which are unchanged
(the Top 100 modal still shows e.g. "2. Hope Stevens (née Solo)").

### Changes
- **Name prefix and label:** the Yearbook profile title no longer starts with the Top 100 rank (it showed
  "2. Hope Stevens (née Solo)"; now "Hope Stevens (née Solo)"). The "Top 100 · No. X" badge is removed from the panel's top row.
  The "#N · YEAR Men/Women" label stays, and so does the "Encyclopedia" badge for Encyclopedia-only keepers.
- **Centering:** all info on the left panel is centered: `.yb-prof-dl` (National Team Experience, Teams Played For, Indoor)
  is `text-align:center`, its lists have no bullets or indent, and `.yb-prof-bio` is centered too. Title, meta and buttons
  were already centered.
- **Year-by-Year ranking removed** from the Yearbook profile panel, both for Top 100 keepers ("Year-by-Year") and for
  others ("Year-by-Year (Men/Women)"). An empty list block is not rendered. `ybYearsPillsHTML` / `ybRankedSummary` are
  kept in the source but no longer called from the panel.
- **Photos on the right:** the right-side Yearbook cards used only the Year-by-Year portrait (entry photo or `PORTRAITS`),
  so keepers like Hope Solo and Briana Scurry, whose photos live in the Top 100 / Encyclopedia data, showed a silhouette
  there while the left panel showed their photo. The cards now use `ybCardPhotoHTML(k, name)`: the same source as the left
  panel (Top 100 / Encyclopedia photo matched by name, including née aliases, then the Year-by-Year portrait).
  Shared generic crest images and missing photos show the silhouette, as on the Check tab. Across 7 sample years
  (105 cards), cards with photos went from 44 to 62, and no card lost a photo.

### Checks
- `bash rebuild.sh` OK; inline JS and embedded JSON parse with 0 errors; reference md5 `0b706717e2736118e974ad511e67444e`.
- Headless Chrome: no page errors.

## 23. Update: Dec 17, 2026, ~1:55 AM ET (supersedes sections 14–22 where they differ)

Billy said: "put solo number one for 2014" and "karen bardsley needs to be removed and a new name needs to be added".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.
Billy also wants small, fast updates, so the Yearbook card UI edits (remove the "2." prefix and the "Top 100 - No. X"
label, center the left-side info, remove the Year-by-Year ranking, photos on the right) are a separate follow-up push.

### Changes
- **Karen Bardsley removed from all women's yearly lists** (`build_data.py` `EXCLUDE_WOMEN_ALL_YEARS = {'Karen Bardsley'}`,
  applied to 1982–2014 `w.historic.rank` lists before the top-15 cut, and to 2015–2026 lists like the Burdett exclusion).
  She was ranked in 2003–2014 Women only; she is not in the 2015+ monthly lists. Each affected year still has 15 keepers.
  Keeper moved into #15: 2003 Allison Whitworth, 2004 Valerie Henderson, 2005 Anna Rodenbough, 2006 Robyn Jones,
  2007 Robyn Jones, 2008 Michelle Betos, 2009 Robyn Jones, 2010 Ashley Phillips, 2011 Jillian Mastroianni,
  2012 Emily Oliver, 2013 Aubrey Kingsbury, 2014 Haley Kopmeyer.
- **Top 100 list:** Bardsley is not in the top 100. In `reference/100-best-goalkeepers.txt` she is an Encyclopedia entry,
  `rank: 239`. The reference file is unchanged.
- **2014 Women:** `REORDER` now has `('women', 2014): ['Hope Solo', 'Alyssa Naeher']`, and `REORDER` is now also applied to
  the Excel-sourced women's years (1982–2014). 2014 Women is Solo #1, Naeher #2, Harris #3.
- **Check-offs:** Hope Solo (#1) checked off for 2014 Women. Total check-offs: 132 (was 131). No column was auto-cleared.
- 2014 Women dropped out of the top 5; its note was cleared. 2009 Women rolled in. Notes for 2013–2010 Women were rewritten
  because Bardsley is gone; a note was written for 2009 Women.

### Check tab columns now
1. **2013 Women (1128.0):** Solo, Naeher, Harris.
2. **2012 Women (1116.0):** Solo, Naeher, Harris.
3. **2011 Women (1104.0):** Solo, Barnhart, Harris.
4. **2010 Women (1092.0):** Solo, Barnhart, Harris.
5. **2009 Women (1080.0):** Solo, Barnhart, Branam.

## 22. Update: Dec 17, 2026, ~1:45 AM ET (supersedes sections 14–21 where they differ)

Billy said: "ignore m.yearly. i just re-titled it. i would like to get 1982-2014 women rankings in to get checked, yeah"
and "kasey keller should always be over friedel before 2000".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Excel changes (Billy's Mac, copied into the bundle; never commit .xlsx)
- `alltimegkrank.xlsx` sheet `yearly` was renamed `m.yearly` (identical content). `build_data.py` reads `m.yearly`,
  falling back to `yearly`.
- New sheet `w.historic.rank` (135 keepers). Columns: `goalkeeper`, `rating`, `b.mon`, `b.year`, `r.mon`, `r.year`, then
  34 December rank columns (2015-12 back to 1982-12; values are `RANK()` of the rating, `x` = not ranked), then a
  matching block of 34 December rating columns. The 2015 column is not used (2015+ stays on the monthly CSVs).

### Women 1982–2014 (new)
- `build_data.py` section 4: for each year 1982–2014, the top 15 by December rank. A tied rank is broken by the higher
  December rating, then name A–Z. Every year has at least 19 ranked keepers, so every year has 15.
- Only tie in the top 15: 2011, where Ashley Phillips and Robyn Jones share rank 11 with equal ratings, so Phillips is #11 and
  Jones #12 (name order).
- Women 2015–2026 are unchanged (monthly CSVs, 2015 Solo/Harris reorder, 2024 Burdett exclusion).
- `build_age_team.py` now also uses `w.historic.rank` `b.year` as a birth-year vote. 476 of 495 women's 1982–2014
  entries have an age, and 226 have a team. No existing age or team entry changed. No age is shown for:
  - youth-age entries under 14 (Karen Richter 1982, Heather Taggart 1982–83, Briana Scurry 1983–84, Saskia Webber 1984,
    Sue Wall 1984);
  - conflicting birth years (Robyn Jones 1985 vs 1990; Allison Lipsher 1986 vs 1985).
- Year bounds in the page (Yearbook slider, Rank River range, Check tab) come from the data, so women now run
  1982–2026 with no code change. Only the data comment in `template-real.html` was updated.

### Men: Keller over Friedel before 2000
- `REORDER` now also has `('men', y): ['Kasey Keller', 'Brad Friedel']` for 1989–1998 (added in a loop). In those years
  Friedel had been #1 and Keller #2. In 1999 Keller was already #1, and before 1989 Friedel is not ranked or is behind
  Keller. No men's year from 2000 on changed.

### Check tab
- No check-offs changed (131). Notes for 1995–1999 Men were cleared. 2014–2010 Women are the new top 5, and each has a
  note. Nothing was auto-cleared.
1. **2014 Women (1140.0):** Naeher, Solo, Bardsley.
2. **2013 Women (1128.0):** Solo, Naeher, Bardsley.
3. **2012 Women (1116.0):** Solo, Naeher, Bardsley.
4. **2011 Women (1104.0):** Solo, Bardsley, Barnhart.
5. **2010 Women (1092.0):** Solo, Barnhart, Bardsley.

## 21. Update: Dec 17, 2026, ~12:35 AM ET (supersedes sections 14–20 where they differ)

Billy asked: "put meola at number 3 for 2000 and then clear those first three".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Changes
- **2000 Men ranking override** (permanent, in `build_data.py` `REORDER`):
  `('men', 2000): ['Kasey Keller', 'Brad Friedel', 'Tony Meola']`, so Keller #1, Friedel #2, Meola #3, Howard #4, Hahnemann #5.
  Only 2000 Men changed in the data block; no women's year changed.
- **Check-offs (Billy's instruction):** 2000 Men #1 Kasey Keller, #2 Brad Friedel and #3 Tony Meola.
  Total check-offs: 131 (was 128).
- 2000 Men dropped out of the top 5; its note was cleared. 1995 Men rolled in; note written for it.
  No column was auto-cleared.

### Check tab columns now
1. **1999 Men (960.0):** Keller, Friedel, Hahnemann. Note written.
2. **1998 Men (948.0):** Friedel, Keller, Hahnemann. Note written.
3. **1997 Men (936.0):** Friedel, Keller, Meola. Note written.
4. **1996 Men (924.0):** Friedel, Keller, Meola. Note written.
5. **1995 Men (912.0):** Friedel, Keller, Meola. Note written.

## 20. Update: Dec 17, 2026, ~12:20 AM ET (supersedes sections 14–19 where they differ)

Billy asked: "remove top 3 for 2003 men".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Changes
- No ranking changes this round.
- **Check-offs (Billy's instruction):** 2003 Men #1 Brad Friedel, #2 Kasey Keller and #3 Tim Howard.
  Total check-offs: 128 (was 125).
- 2003 Men dropped out of the top 5; its note was cleared. 1996 Men rolled in; note written for it.
  No column was auto-cleared.

### Check tab columns now
1. **2000 Men (972.0):** Keller, Friedel, Howard. Note written.
2. **1999 Men (960.0):** Keller, Friedel, Hahnemann. Note written.
3. **1998 Men (948.0):** Friedel, Keller, Hahnemann. Note written.
4. **1997 Men (936.0):** Friedel, Keller, Meola. Note written.
5. **1996 Men (924.0):** Friedel, Keller, Meola. Note written.

## 19. Update: Dec 17, 2026, ~12:15 AM ET (supersedes sections 14–18 where they differ)

Billy asked: "clear the top 2 2004 men.", "put keller over friedel in 2000" and "put keller over friedel in 1999".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Changes
- **Ranking overrides** (permanent, in `build_data.py` `REORDER`):
  - 2000 Men: `['Kasey Keller', 'Brad Friedel']`, so Keller #1, Friedel #2, Howard #3.
  - 1999 Men: `['Kasey Keller', 'Brad Friedel']`, so Keller #1, Friedel #2, Hahnemann #3.
  - Only 1999 and 2000 Men changed in the data block; no women's year changed.
- **Check-offs:** 2004 Men #1 Brad Friedel and #2 Kasey Keller, per Billy. Total check-offs: 125 (was 123).
- 2004 Men dropped out of the top 5; its note was cleared. 1997 Men rolled in; note written for it.
  Notes for 2000 and 1999 Men were rewritten for the new order. No column was auto-cleared.

### Check tab columns now
1. **2003 Men (1008.0):** Friedel, Keller, Howard. Note written.
2. **2000 Men (972.0):** Keller, Friedel, Howard. Note written.
3. **1999 Men (960.0):** Keller, Friedel, Hahnemann. Note written.
4. **1998 Men (948.0):** Friedel, Keller, Hahnemann. Note written.
5. **1997 Men (936.0):** Friedel, Keller, Meola. Note written.

## 18. Update: Dec 16, 2026, ~11:55 PM ET (supersedes sections 14–17 where they differ)

Billy asked: "clear top two for 2005 men" and "clear top 2 (horvath/willis) for 2025 men".
Reminder: Billy does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Changes
- No ranking changes this round.
- **Check-offs (Billy's instruction):** 2005 Men #1 Brad Friedel and #2 Tim Howard; 2025 Men #3 Ethan Horvath and #4 Joe Willis
  (the top 2 unchecked keepers in 2025 Men). Total check-offs: 123 (was 119).
- 2005 Men and 2025 Men dropped out of the top 5; their notes were cleared. 1999 Men and 1998 Men rolled in; notes written for both.
  No column was auto-cleared.

### Check tab columns now
1. **2004 Men (1020.0):** Friedel, Keller, Howard. Note written.
2. **2003 Men (1008.0):** Friedel, Keller, Howard. Note written.
3. **2000 Men (972.0):** Friedel, Keller, Howard. Note written.
4. **1999 Men (960.0):** Friedel, Keller, Hahnemann. Note written.
5. **1998 Men (948.0):** Friedel, Keller, Hahnemann. Note written.

## 17. Update: Dec 16, 2026, ~10:45 PM ET (supersedes sections 14–16 where they differ)

Billy asked: "put friedel over howard in 2005 and put keller over howard from 2004 and before".
He also said he does not want the Check tab case reasonings listed in chat; they go only on the Check tab doc.

### Changes
- **Ranking overrides** (permanent, in `build_data.py` `REORDER`):
  - 2005 Men: `['Brad Friedel', 'Tim Howard']`, so Friedel #1, Howard #2, Cannon #3.
  - 2004, 2003 and 2002 Men: `['Brad Friedel', 'Kasey Keller', 'Tim Howard']`, so Keller #2, Howard #3.
  - Every other men's year <= 2004 was checked. In 2001, 2000 and earlier, Keller was already ahead of Howard or Howard
    was absent, so nothing changed there.
  - Only 2002–2005 Men changed in the data block; no women's year changed.
- **Check-offs (auto-clear rule):** 2002 Men and 2001 Men top 3 (Friedel, Keller, Howard) were checked off as all good.
  Total check-offs: 119 (was 113).
- Removed the notes for 2001 and 2002 Men; wrote notes for 2005, 2004, 2003, 2000 and 2025 Men on the Check tab.

### Check tab columns now
1. **2005 Men (1032.0):** Friedel, Howard, Cannon. Note written.
2. **2004 Men (1020.0):** Friedel, Keller, Howard. Note written.
3. **2003 Men (1008.0):** Friedel, Keller, Howard. Note written.
4. **2000 Men (972.0):** Friedel, Keller, Howard. Note written.
5. **2025 Men (964.6):** Horvath (#3), Willis (#4), Slonina (#5). Note written.

## 16. Update: Dec 16, 2026, ~10:30 PM ET (supersedes sections 14–15 where they differ)

Billy asked: "i want friedel to be the number two from 2007-2011" and "you can clear the top 2 from 2006 men".

### Changes
- **2007–2011 Men: Brad Friedel #2 behind Tim Howard #1** (permanent overrides in `build_data.py`).
  - 2008–2011 Men are now Howard #1, Friedel #2, Guzan #3 (Rimando #4 in 2009–2011, unchanged #4 in 2008).
  - 2007 Men was already Howard, Friedel, Guzan and did not change.
- **Check-offs:**
  - 2006 Men: cleared top 2 (Howard, Friedel), per Billy.
  - 2007–2010 Men: checked Howard #1 and Friedel #2.
  - 2011 Men: kept Howard, checked Friedel (#2), unchecked Guzan (now #3).
  - 2007 Men: also checked #3 Brad Guzan (2007 MLS Goalkeeper of the Year, 13 shutouts; #4 Joe Cannon had 29 starts
    for a Galaxy side that missed the playoffs and no USMNT caps in 2007).
  - 2008 Men: also checked #3 Brad Guzan (5 USMNT starts, Villa UEFA Cup starter; #4 Nick Rimando had no USMNT caps in 2008).
  - Total check-offs: 113.
- Removed the notes for 2006–2010 Men; added notes for 2005–2001 Men. No column was auto-cleared.

### Check tab columns now
1. **2005 Men (1032.0):** Howard, Friedel, Cannon. Note: case for Friedel over Howard at No. 1.
2. **2004 Men (1020.0):** Friedel, Howard, Keller. Note: case for Keller over Howard at No. 2.
3. **2003 Men (1008.0):** Friedel, Howard, Keller. Note: case for Keller over Howard at No. 2.
4. **2002 Men (996.0):** Friedel, Howard, Keller. Note: case for Keller over Howard at No. 2.
5. **2001 Men (984.0):** Friedel, Keller, Howard. Note: case for Howard over Keller at No. 2.

## 15. Update: Dec 16, 2026, ~10:15 PM ET (supersedes section 14 where they differ)

Billy asked: "push solo over harris for 2015 women" and "clear top 2 for 2014-2011 men".

### Changes
- **2015 Women reorder** (permanent, in `by-year/real-src/build_data.py`): `REORDER` now also applies to women
  (`('women', 2015): ['Hope Solo', 'Ashlyn Harris']`). 2015 Women is now Hope Solo #1, Ashlyn Harris #2,
  Alyssa Naeher #3, Libby Stout #4; #3–#15 unchanged.
- **Cleared top 2 for 2014, 2013, 2012 and 2011 Men** (Billy's instruction): Tim Howard #1 and Brad Guzan #2 in each year.
- **Auto-cleared 2015 Women top 3** (Solo, Harris, Naeher), judged all good: Solo started 22 of 23 USWNT matches in 2015
  and won the World Cup Golden Glove; Harris had 9 NWSL starts for Washington and 3 USWNT starts; Naeher had a 2.50 GAA
  for Boston (2–9–1, 0 shutouts) and 3 USWNT appearances; #4 Libby Stout played for Liverpool and had no USWNT caps.
- Check-offs: 101 keeper/year entries (was 90).
- Removed the stale notes for 2015 Women and 2011–2014 Men; added notes for 2010–2006 Men.

### Check tab columns now
1. **2010 Men (1092.0):** Howard, Guzan, Rimando. Note: case for Rimando over Guzan at No. 2.
2. **2009 Men (1080.0):** Howard, Guzan, Rimando. Note: case for Rimando over Guzan at No. 2.
3. **2008 Men (1068.0):** Howard, Guzan, Friedel. Note: case for Friedel over Guzan at No. 2.
4. **2007 Men (1056.0):** Howard, Friedel, Guzan. Note: case for Guzan over Friedel at No. 2.
5. **2006 Men (1044.0):** Howard, Friedel, Cannon. Note: case for Friedel over Howard at No. 1.

The box bundle from earlier rounds (`/workspace/mac-staging/handoff-bundle`) and the repo clone
(`/workspace/check2026/repo`) were gone; this round worked in `/workspace/top100-work/` (`repo/` clone, `bundle/` = `src/`
plus the two Excel files copied from Billy's Mac).

## 14. Latest state and handoff to the next bot (Dec 16, 2026, ~9:40 PM ET)

This section is the current picture. Where older sections disagree with it, this section wins.

### 14.1 Live commit
- \`billreno/top100\` \`main\`: **52e1e3b** ("Check tab: show no-photo symbol next to keepers without a picture; clear 2019 men top 3, 2017 women top 3, 2016 women top 2, 2015 men top 3; 2016 men: bump Luis Robles to #3 and clear top 3; notes for 2015 women, 2014 men, 2013 men, 2012 men, 2011 men").
- If \`src/HANDOFF.md\` shows a later commit that only updates this file, the site content is still 52e1e3b.
- Verified: live https://billreno.github.io/top100/ matched \`index.html\` byte-for-byte after the deploy.
- Previous commits: 6031f11 (Yearbook redesign), 413f671 (2019 men Horvath under Melia + clears).

### 14.2 Recent UI changes (all live)
- **Check tab notes** (Round 8): a note sits under each of the 5 columns, with a label computed by the page from that column's 3 highest **unchecked** ranks (\`RANKS 1–3\`, \`RANKS 4–6\`, \`RANKS 4, 6, 7\`...). CLI: \`python3 check.py --men 2025 --note "..."\`, \`--women 2025 --clear-note\`, \`--notes\` (add \`--no-rebuild\` to skip the rebuild). When a column's top unchecked ranks change, clear or rewrite its note.
- **Check tab checked-row styling:** checked-off keepers stay listed with a **gray rank badge (\`#c9ced3\`)** and a **gentle strikethrough** on the name (muted gray \`#8a9096\`); the old ✓ and the faded row were removed.
- **Check tab no-photo symbol** (52e1e3b): a small muted inline SVG "camera with slash" (13px, \`#9aa1a8\`, lighter on done rows) right after the name of any keeper without a picture, inside the \`.nm\` span, with \`<title>No photo</title>\` and \`aria-label="No photo"\`. Code: \`CK_NOPHOTO\`, \`ckHasPhoto(en, e)\`, \`ckGenericPhotos()\` in \`template-real.html\`; CSS \`#es-topgk .ck-list .ck-nophoto\`.
  - Detection follows what the Yearbook **profile panel** shows (\`ybPhotoHTML\`): the Top 100 / Encyclopedia player's photo via \`top100For(name)\` (normalized names, including maiden-name aliases such as Hope Solo -> Hope Stevens (née Solo)), otherwise the Year-by-Year portrait (\`K[key].photo\`: entry photo or \`PORTRAITS\`).
  - A photo counts as missing if there is no source, or if the source is a **shared generic crest/shield**: 165 of the Encyclopedia players (ranks 101–289) use one of 13 generic U.S. crest images that several players share. Any photo URL used by more than one \`players\` entry is treated as generic, as is the Top 100 \`placeholderImage\` (picsum).
  - Timing: the \`players\` data is defined later in the page, so \`ckRefreshAfterLoad()\` re-renders the Check tab on \`DOMContentLoaded\` (same pattern as the Yearbook's \`ybRefreshProfile\`). \`top100Index()\` retries until \`players\` exists, and \`ckGenericPhotos()\` recomputes until then.
- **Rank River:** the "debut" label was removed.
- **Yearbook redesign:** the Yearbook shows a left **profile panel** and a **3×5 grid of ranks #1–#15** on the right. #1 is in the grid and shows its club and age like #2–#15 (club from \`build_age_team.py\`; 14 older men's #1 slots have no club in the source data and show \`n/a\`). Clicking a grid card shows that keeper's profile on the left, defaulting to #1 when a year opens: Top 100 keepers get a Top 100-style card with a "Full Top 100 profile" button, Encyclopedia keepers (101–289) get their photo and details, and others get a fallback card (club, age, clickable ranked years). Every profile has "View career in Rank River →". The **Random** button moved to the top control row, immediately right of **Rank River** (it is no longer inside the Yearbook), and works from any sub-tab.

### 14.3 Billy's standing rules
1. For each of the 5 Check tab columns, write a **very brief note** on the ordering of the 3 highest unchecked keepers.
2. **Auto-clear rule (going forward):** if you would say "all good" for a column's 3 highest unchecked keepers, clear those 3 yourself (\`check.py\`), then evaluate the column(s) that roll in, and continue until all 5 displayed columns have a real case note. **Do NOT clear a top 3 that has a real case unless Billy explicitly says clear/check.** In the 52e1e3b batch none were auto-cleared, because all 5 new columns had a real case.
2b. **Top unchecked keeper rule (Billy, Dec 17, 2026):** "if the top goalkeeper that hasn't been cleared has such an obvious correct positioning, clear that gk and let's move on". If the top unchecked keeper in an active column is obviously correctly placed on verified stats, auto-clear that one keeper even if #2/#3 below have open questions, then re-evaluate.
2c. **Check tab shows 8 columns, 2 rows of 4 (Billy, Dec 17, 2026, t173u: "just show me the top 8 years that need to be checked, not 10"; previously 10 columns, 2 rows of 5).** Scope (t156u): "only do this if it's for the ten lists showing. if the list isn't going to be shown, you can hold off for now". Auto-clear only within the 8 columns currently showing; do not cascade into lists that are not shown.
3. Unless Billy says clear/check, don't clear anything that isn't genuinely "all good".
4. **Only Billy edits Squarespace** (everybodysoccer.com). Never edit or publish there.
5. **Never commit Excel files** to the public repo \`billreno/top100\`; they live only on Billy's Mac.
6. Never touch the Mac's \`ncaahistory\` folder, or unrelated \`/workspace\` folders (e.g. \`/workspace/top100-gh\`).
7. **Never force-push** without Billy's explicit confirmation. **Never print \`$GITHUB_PAGES_TOKEN\`.**
8. Keep \`reference/100-best-goalkeepers.txt\` untouched (md5 \`0b706717e2736118e974ad511e67444e\`).
9. Never invent stats: check the keepers' actual performances for that calendar year (WebSearch) before writing a note.
10. After pushing, verify the live page byte-for-byte, and keep this bundle and Billy's Mac copy (\`/Users/williamreno/grok/top100/\`) in sync.

### 14.4 Permanent data overrides (\`by-year/real-src/build_data.py\`)
These are applied in code, so they survive rebuilds and \`--fetch\`:
- \`EXCLUDE = {('women', 2024, 'Lainey Burdett')}\`: Lainey Burdett removed from 2024 Women; everyone below moved up.
- \`REORDER\`:
  - 2021 Men: Matt Turner #1, Zack Steffen #2, Ethan Horvath #3.
  - 2020 Men: Matt Turner #1, Zack Steffen #2.
  - 2019 Men: Zack Steffen #1, Brad Guzan #2, Tim Melia #3, Ethan Horvath #4.
  - 2016 Men: Brad Guzan #1, Tim Howard #2, Luis Robles #3, Tyler Deric #4, Bill Hamid #5 (#6–#15 unchanged).
  - 2015 Women: Hope Solo #1, Ashlyn Harris #2 (#3–#15 unchanged). (Billy, Dec 16, 2026: "push solo over harris for 2015 women".)
  - 2007–2011 Men: Tim Howard #1, Brad Friedel #2, everyone else keeps their previous relative order.
    (Billy, Dec 16, 2026: "i want friedel to be the number two from 2007-2011".) These are Excel-sourced years, so
    `build_data.py` also applies `REORDER` to the Excel `yearly` rows (1920–2012) before the top-15 cut.

### 14.5 Checked-off state
All check-offs and notes are in \`data/checked.json\` (repo: \`src/data/checked.json\`). Run \`python3 check.py --list\` and \`python3 check.py --notes\`. As of 52e1e3b, 90 keeper/year check-offs:
- Men: 2015 (Guzan, Howard, Robles), 2016 (Guzan, Howard, Robles), 2017 (Guzan, Howard, Melia), 2018 (Horvath, Frei, Melia), 2019 (Steffen, Guzan, Melia), 2020–2023 (Turner, Steffen, Horvath), 2024 (Turner, Horvath, Stuver), 2025 (Turner, Steffen), 2026 (all 15).
- Women: 2016 (Naeher, Harris; #3 Brittany Cameron intentionally left unchecked), 2017 (Naeher, Harris, Franch), 2018 (Naeher, Franch), 2019 (Naeher, Kingsbury, Franch), 2020 (Kingsbury, Naeher, Campbell), 2021–2023 (Kingsbury, Bixby, Naeher), 2024 (Kingsbury, Campbell, C. Murphy), 2025 (Kingsbury, Campbell, McGlynn), 2026 (all 15).

### 14.6 Check tab columns now (52e1e3b)
1. **2015 Women (1152.0):** Harris, Hope Solo, Naeher. Note: case for Solo over Harris at No. 1.
2. **2014 Men (1140.0):** Howard, Guzan, Friedel. Note: case for Rimando (#4) over Friedel at No. 3.
3. **2013 Men (1128.0):** Howard, Guzan, Friedel. Note: case for Rimando (#4) over Friedel at No. 3.
4. **2012 Men (1116.0):** Howard, Guzan, Rimando. Note: case for Rimando over Guzan at No. 2.
5. **2011 Men (1104.0):** Howard, Guzan, Rimando. Note: case for Rimando over Guzan at No. 2.
Women's data starts in 2015, so after 2015 Women the next columns are men's years.

### 14.7 Quick start for the next bot
    cd /workspace/mac-staging/handoff-bundle          # box; on the Mac: /Users/williamreno/grok/top100
    python3 check.py --notes                           # current notes
    python3 check.py --list --men 2014                 # one year with check-offs
    python3 check.py --men 2014 "Tim Howard" --no-rebuild
    python3 check.py --men 2014 --clear-note --no-rebuild
    python3 check.py --women 2015 --note "Case for ..." --no-rebuild
    bash rebuild.sh                                    # rebuild every output (needs the Excel files in by-year/data)
    md5sum reference/100-best-goalkeepers.txt          # must be 0b706717e2736118e974ad511e67444e

    cd /workspace/check2026/repo && git pull --ff-only
    # copy changed bundle files to src/<same path>; bundle index.html -> index.html and src/index.html;
    # bundle 100-best-goalkeepers-with-year-by-year.txt -> src/squarespace-code-block.txt
    git status --short                                 # make sure no .xlsx appears
    git add -A && git -c user.name=billreno -c user.email=364224573+billreno@users.noreply.github.com commit -m "..."
    git push origin main                               # normal push only
    curl -s "https://billreno.github.io/top100/?cb=$RANDOM" | cmp - index.html

To preview the Check tab, open \`index.html#check\` after revealing it (type \`xcheckx\` in the search box, or set localStorage \`top100-gk-check-revealed\` = 1).

Sync to the Mac: tar the bundle as \`top100-handoff.tgz\` (extracting to \`handoff-bundle/\`), copy it to \`/Users/williamreno/grok/top100/\`, then run \`tar xzf top100-handoff.tgz && rsync -a handoff-bundle/ ./ && rm -rf handoff-bundle top100-handoff.tgz\` there.
