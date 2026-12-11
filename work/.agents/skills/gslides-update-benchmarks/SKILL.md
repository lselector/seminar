---
name: gslides-update-benchmarks
description: Refresh the Benchmarks slide of the live Google Slides seminar deck with the latest Arena Agent Code leaderboard (https://arena.ai/leaderboard/agent/code) in one table, only when newer data is available, keeping anything else the author made. Use when asked to update the benchmarks, leaderboard or Arena slide in the Google Slides deck.
---

# Update the benchmarks slide

Run from `work/`. The rules are in `work/README.md`.
Without a date the step works on this week's deck: on a
Friday that is today's until 3 pm US Eastern (the seminar
is over), then next week's. Say which deck the log names.
If the user names a date, pass it to every command.

```bash
python3 g4_update_bench.py          # or: g4_update_bench.py 2026-09-25
```

What it does: runs `sources/leaderboard.py`, which reads the
top 25 of the Arena Agent Code board
(https://arena.ai/leaderboard/agent/code, its Coding Index)
with each model's median cost per task (the page's "Cost per
task (P50)") and the date its data runs through, then
updates the slide.
Vendor colours are as before: Anthropic blue, Google red,
OpenAI gold, open source green, other grey. A model the name
rules miss counts as open source when its licence on the
page is not Proprietary.

Page 2 is the author's design: a title, a `Data for Oct 22`
box, a caption `Arena Agent Code <link>`, one table headed
Code | Model | Score | bar | Cost | bar, a colour legend, a note and the list
of model sizes. `g1_new_deck.py` gives every new deck a copy
of last week's page 2, so it always looks like this; its
numbers are last week's until this step runs.

- **Table page** (the usual case): fills the table under the
  caption linking to `.../leaderboard/agent/code`; with no
  such link, the leftmost table. Any other Code | Model |
  Score table is deleted with its caption (the old two-board
  design had English and Coding). A kept caption that
  links to another board is set to `Arena Agent Code` and
  this board's link, keeping its style; one that already
  links here keeps the author's wording. A changed row gets the new model name and
  link, the vendor colour in the Code cell, and the score.
  Every row gets its cost per task (`$23.46`, or `n/a` when
  the site has no priced runs), and a bar right of the
  score and of the cost, like the Arena page: block
  characters, blue for score (scaled from 1000 to the top
  score), orange for cost (from $0 to the highest cost).
  Bars are 4 pt, and a full bar is 20 blocks, or fewer if
  its column is too narrow, so bars never wrap. Whenever
  the table changes, every bar cell is reset to 4 pt and
  its colour, so a copied page always keeps the style; widen a bar column and the next run
  draws longer bars.
  Columns the table lacks are added once, in 8 pt Calibri,
  and the columns are then resized to fill the table's
  width.
  The box holding a date gets the cutoff date. Nothing else
  is touched: the title, the note, the model sizes and all
  styling stay as the author left them, so edit those by
  hand when they change.
- **Script column page** (`s-bench`): only in a deck made
  with no earlier deck to copy. Rebuilds the legend, cutoff
  note and the text column when the cutoff is newer. It
  cannot be turned into the table design by this step, as
  the Slides API cannot draw a table that compact.

| Log line | Meaning |
|---|---|
| `already current` | Same data as the slide. Nothing changed |
| `no Benchmarks slide in the talk` | No `s-bench` and no Code/Model/Score table before the separator |
| `left alone (filled by you): s-bench-k1` | The author froze that column |
| `updated (N requests)` | Filled |
| `the leaderboard fetch failed; using the cached JSON` | The Arena site did not answer. Say so |

Add `--force` only when the user asks to redraw the page
anyway, and `--no-fetch` to reuse the last download.

Report the cutoff date now shown, and anything left alone.
Table row heights are the author's: a row that grew for a
long model name stays tall after that name moves.
