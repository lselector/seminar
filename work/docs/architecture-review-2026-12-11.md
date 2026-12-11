# Architecture review, 2026-12-11

Scope: the `gslides-update-aa-index` skill and the code it
runs (`g5_update_aa_index.py` and the shared helpers it
calls).

## Summary

The step is small and in decent shape. `g5_update_aa_index.py`
is 170 lines, its functions are short, and it reuses the
shared machinery (`step.with_pictures`, `write.run_plan`,
`deck.titled_page`, `deck.marked_picture`) like the other
steps do. The biggest problem is a feature that no longer
works in practice. The skill tells the agent to research
the page and write bullets, but on the slide every deck now
carries (a copy of the author's page) those bullets are
thrown away without a word in the log. The other problems
are small duplications: a second date regex, a date box
finder written twice, and a "words or picture" helper copied
into three steps. Fixing them also fixes a real bug: a date
written with a year keeps the old year after New Year.

## Current architecture

```mermaid
graph TD
  SKILL[SKILL.md] --> G5[g5_update_aa_index.py]
  G5 --> STEP[gslides/step.py<br/>start, with_pictures, block_from]
  G5 --> DECK[gslides/deck.py<br/>titled_page, marked_picture]
  G5 --> WRITE[gslides/write.py<br/>refresh_topic, refresh_picture,<br/>replace_date, run_plan]
  G5 --> IDS[gslides/ids.py<br/>PAGE_AA, TOPIC_AA]
  STEP --> PICS[sources/pictures.py] --> SHOT[sources/element_shot.py<br/>Chrome screenshot of one chart]
  STEP --> HOST[gslides/host.py<br/>upload to Drive]
  G1[g1_new_deck.py] -. copies page 3 or draws s-aa-index .-> G5
```

Sizes: `g5_update_aa_index.py` 170 lines, `gslides/write.py`
471, `gslides/deck.py` 539, `gslides/step.py` 172,
`sources/element_shot.py` 321, `sources/pictures.py` 168.
No third-party dependency is specific to this step. Churn
is low: 3 commits each to the script and the skill in six
months.

The step has two paths:

- **Hand page** (the normal case). `g1` copies last week's
  page 3. The step finds it by title, swaps the picture
  whose alt text holds `auto: aa-index-chart`, and sets
  the date box. This is the slide on the live deck today
  (`g3fb585c93bf_0_20`, picture `h1e9dff4126ed049e_1_21`,
  date box `g3fb585c93bf_0_23`; no `t-aa-index-b` box).
- **Script page** (`s-aa-index`). It is drawn only when no
  earlier deck exists to copy from. It has the script's
  own text box `t-aa-index-b`, and only there can `--json`
  bullets be written.

## Recommendations

### R1. Say so when bullets cannot be written

**Status: done 2026-12-11.**

- Problem: in `g5_update_aa_index.py:126-132`, `--json`
  bullets are used only `if block and deck.shape(BOX)`.
  On the hand page, which is the normal case, `BOX` does
  not exist. The plan then falls through to the picture
  branch and the bullets disappear with no log line. The
  skill still has a whole section ("With new bullets") that
  sends the agent to WebFetch the page and write bullets.
  `SKILL.md` admits it in one line ("On a hand-made slide
  they are not written"), which is easy to miss. The
  result is wasted research every time someone asks for
  bullets.
- Change: log `bullets not written: this slide has no
  script text box` when a block is given and `BOX` is
  missing. In the skill, ask the agent to check the slide
  first (`python3 g9_deck_text.py`, or the new log line)
  and to give the bullets to the user as text to paste
  when the page is hand-made. Writing into the author's
  notes box was considered and left out, because that box
  is the author's.
- Benefit: no silent data loss and no wasted research.
  Adds about 3 lines of code.
- Risk: none to the deck. Add one test that plans with a
  block on `hand_aa_deck()` and checks the log.
- Effort: S

### R2. One date-box finder, one date regex (and fix the year bug)

**Status: done 2026-12-11.**

- Problem: `g5_update_aa_index.py:57-59` defines `DATE`, a
  second "Month day" regex next to `W.DATE_WORDS`
  (`gslides/write.py:52`). `g5.find_date` (`:87`) and
  `g4_update_bench.find_date_box` (`g4_update_bench.py:206`)
  both find "the box holding a date". They differ only in
  whole-text versus anywhere matching. `g3_update_toc.py:211`
  and `g9_deck_text.py:86` already use
  `W.DATE_WORDS.fullmatch` for the whole-text case. The
  duplicate also hides a bug: `DATE` accepts an optional
  year (`, 2026`), but `W.date_edit` rewrites only the
  "Month day" part. So `Dec 3, 2026` run on 2027-01-08
  becomes `Jan 8, 2026`. This was checked by running
  `W.date_edit`.
- Change: add `W.date_box(page, whole=False)` and drop
  `g5.DATE`, `g5.find_date` and `g4.find_date_box`. Teach
  `DATE_WORDS` and `date_edit` an optional `, YYYY` that is
  rewritten too, or else stop matching a year at all.
- Benefit: removes about 15 lines and one regex, gives
  steps 4 and 5 one meaning of "date box", and fixes the
  year rollover.
- Risk: low. `test_aa_date_is_rewritten_in_deck_style` and
  `test_bench_hand_page_uses_the_site_cutoff_date` cover
  both callers. Add a year case.
- Effort: S

### R3. Let `refresh_topic` handle "no new words"

**Status: done 2026-12-11.**

- Problem: `topic_requests` is copied word for word in
  `g7_update_layoffs.py:134-140` and
  `g10_update_hiring.py:240-246`, and written inline a
  third time in `g5_update_aa_index.py:126-132`: "if there
  is a block, refresh the topic, else refresh only the
  picture".
- Change: let `W.refresh_topic(deck, key, block, url)`
  accept `block=None` and refresh only the picture in that
  case. Delete both `topic_requests` copies and call
  `W.refresh_topic` directly. g5 keeps its own branch only
  for the marked hand picture, which needs `allow`.
- Benefit: about 14 lines and two copies of a function
  gone, and one place to change how a topic is refreshed.
- Risk: low. `test_gwrite` covers `refresh_topic` and
  `refresh_picture`; add a `block=None` case.
- Effort: S

### R4. Bring the docs in line with the code

**Status: done 2026-12-11.**

- Problem:
  - `g1_new_deck.py:20-22` still says page 2 has "two
    Code | Model | Score tables". Since today it has one
    table with Cost and bar columns. This is stale from the
    benchmarks change.
  - The `g5` module docstring says "Last updated:
    2026-09-14", and its first line is 66 characters, over
    the 65 limit.
  - `SKILL.md`'s log table omits `the slide changed.
    Nothing done.` and `nothing to change`, which the
    script does print (`g5_update_aa_index.py:123,165`).
- Change: fix those lines. Add the R1 log line to the
  table.
- Benefit: the docs match the code.
- Risk: none.
- Effort: S

## Remove list

- `g5_update_aa_index.DATE` and `g5_update_aa_index.find_date`
  (after R2)
- `g4_update_bench.find_date_box` (after R2)
- `g7_update_layoffs.topic_requests` and
  `g10_update_hiring.topic_requests` (after R3)

## Architecture option

None warranted. A simpler shape would drop the script page
(`s-aa-index`) and keep only the hand page, since every
deck now copies it. But the script page is how a series
starts with no earlier deck, and `ADD.md` already records
why a separate template file was rejected. The cost of
keeping it is one `if` in g5 and an entry in
`config/skeleton.json`.

## Keep as is

- **Two ways to find the picture** (`find_picture`: the
  fixed id, then the alt-text mark). That is the only safe
  way to touch a picture on a hand-made slide, and
  `refresh_picture` writes the mark back after
  `replaceImage` clears it.
- **Re-locating the slide inside `plan`**
  (`g5_update_aa_index.py:121-124`). It looks redundant
  next to `locate` in `main`, but `run_plan` re-plans after
  a revision clash, and the check stops a write to a slide
  the author moved or retitled in between.
- **Screenshot by chart heading** (`"element": CHART`).
  It is fragile if Artificial Analysis renames the chart,
  but the failure is safe (`not available, the old
  picture stays`), and anything else would mean scraping
  chart data.
- **`tests/test_gsteps.py` is 1165 lines**, over the
  800-line limit. That is outside this step's scope. It is
  worth splitting by step in a separate change.
