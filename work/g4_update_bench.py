#!/usr/bin/env python3
"""
Step 4: refresh the Benchmarks slide of a live deck.

Runs sources/leaderboard.py for fresh numbers from the Arena
Agent Code board (https://arena.ai/leaderboard/agent/code)
and the date its data runs through (the cutoff), then
updates the Benchmarks slide in one of two ways.

The script's own slide (s-bench): if the cutoff is newer
than the one shown, the legend, cutoff note and the column
are rebuilt. Boxes you filled stay as they were.

A slide you built by hand, with a table whose header row
reads Code | Model | Score: the table under the caption
linking to the board is filled in place; without such a
caption, the leftmost table is. Any other board table is
deleted with its caption, and a kept caption linking to
another board is set to this board's name and link ("Arena
Agent Code https://arena.ai/leaderboard/agent/code"). A changed row
gets the new model name and link, the vendor colour in its
Code cell, and the score; every row gets the median cost
per task and a bar beside the score and beside the cost.
Columns the table lacks (Code | Model | Score | bar | Cost
| bar) are added once and the columns resized to fill it.
The box holding a date ("Data for
Sept 02") gets the cutoff date. Nothing else on that slide
is touched: fonts, row heights, the legend and your notes
all stay.

Usage:
    python3 g4_update_bench.py                 this week's Friday
    python3 g4_update_bench.py 2026-09-18
    python3 g4_update_bench.py --force         rebuild anyway
    python3 g4_update_bench.py --no-fetch      use cached JSON

Created: 2026-09-14
Last updated: 2026-12-11
"""

import datetime as dt
import json
import os
import re
import subprocess
import sys
from urllib.parse import urlparse

from layout import bench_page as B
from gslides import api as S
from gslides import bench as K
from gslides import deck as G
from gslides import render as R
from gslides import write as W
from gslides import ids as T
from gslides.client import DATA_DIR, ROOT, log
from gslides.step import page_or_stop, report_frozen, start

LEADERBOARD = os.path.join(DATA_DIR, "leaderboard.json")
DATE_BOX = T.shape_id(T.PAGE_BENCH, "date")
LABEL = "benchmarks"
URL = re.compile(r"https?://\S+")

# The table's columns: Code | Model | Score | bar | Cost |
# bar, and each one's share of the table's width when step
# 4 has to add columns. A blank header is a bar column.
LAYOUT = ["Code", "Model", "Score", "", "Cost", ""]
SHARES = [0.08, 0.40, 0.09, 0.16, 0.11, 0.16]
TABLE_FONT = "Calibri"
TABLE_SIZE = 8
# Bars are drawn small, so more blocks fit and none wraps.
BAR_SIZE = 4

# Bars are runs of block characters, eighths at the end,
# as many blocks as fit the bar column's width at BAR_SIZE.
# A block measured 0.71 em on a thumbnail, but the Slides
# editor draws it wider (16 at 8 pt wrapped in a 1.33 in
# column), so 0.78 em is budgeted and 0.1 in stays free.
# A bar is never longer than BAR_MAX blocks.
BAR_MAX = 20
BLOCK_EM = 0.78
BAR_MARGIN = 0.1
BAR_PARTS = " ▏▎▍▌▋▊▉"
BAR_COLOURS = {3: (0x8F, 0xAA, 0xDC), 5: (0xF4, 0xB1, 0x83)}
# Scores are drawn from this floor, the Elo-style start.
SCORE_FLOOR = 1000

# The hand-made tables use a lighter grey for other vendors.
TABLE_COLORS = {**B.VENDOR_COLORS, "other": (0xD9, 0xD9, 0xD9)}


# --------------------------------------------------------------
def fetch_leaderboard():
    """Run sources/leaderboard.py so the JSON is current."""
    log("Fetching the Arena Agent Code leaderboard")
    done = subprocess.run([sys.executable, "-m",
                           "sources.leaderboard"],
                          cwd=ROOT, capture_output=True,
                          text=True)
    if done.returncode != 0:
        log("WARNING: the leaderboard fetch failed; using "
            "the cached JSON")
        log("  " + (done.stderr or done.stdout)[-300:])


# --------------------------------------------------------------
def load_boards():
    """The leaderboard data, or None when there is none."""
    if not os.path.isfile(LEADERBOARD):
        return None
    with open(LEADERBOARD, encoding="utf-8") as handle:
        return json.load(handle)


# --------------------------------------------------------------
def cutoff_day(boards):
    """The latest data cutoff the site gives, as a date."""
    days = [b["cutoff"] for b in boards if b.get("cutoff")]
    return dt.date.fromisoformat(max(days)) if days else None


# --------------------------------------------------------------
def url_path(url):
    """The path of a link, without a trailing slash."""
    return urlparse(url).path.rstrip("/")


# --------------------------------------------------------------
def board_link(text):
    """The first leaderboard link in a text, as a match."""
    for match in URL.finditer(text):
        if url_path(match.group()).startswith("/leaderboard"):
            return match
    return None


# --------------------------------------------------------------
def captions(page):
    """The boxes on a page that link to a leaderboard."""
    return [s for s in page.text_shapes() if board_link(s.text)]


# --------------------------------------------------------------
def nearest(shapes, x):
    """The shape whose left edge is closest to x, or None."""
    return min(shapes, key=lambda s: abs(s.rect.x - x),
               default=None)


# --------------------------------------------------------------
def board_table(page, board, tables):
    """The table under the board's caption, else the first."""
    path = url_path(board.get("url", ""))
    for shape in captions(page):
        if url_path(board_link(shape.text).group()) == path:
            return nearest(tables, shape.rect.x)
    return tables[0]


# --------------------------------------------------------------
def caption_requests(shape, board):
    """Set a caption to the board's name and link.

    Only a caption linking elsewhere (an older board) is
    rewritten; one already linking here keeps its wording.
    """
    text, url = shape.text, board["url"]
    link = board_link(text)
    if url_path(link.group()) == url_path(url):
        return []
    edits = [(link.start(), link.end(), url)]
    label = text[:link.start()].strip()
    if label:
        start = text.index(label)
        edits.append((start, start + len(label), board["label"]))
    reqs = W.edit_spans(shape, edits)
    if not reqs:
        return []
    new = W.apply_edits(text, edits)
    start = R.u16(new[:new.index(url)])
    return reqs + S.span_link(shape.id, start,
                              start + R.u16(url), url)


# --------------------------------------------------------------
def tables_requests(page, board):
    """Fill the board's table; delete the other tables."""
    tables = K.board_tables(page)
    table = board_table(page, board, tables)
    boxes = captions(page)
    kept = nearest(boxes, table.rect.x)
    reqs = table_requests(table, board)
    for other in tables:
        if other is table:
            continue
        reqs += S.delete_object(other.id)
        box = nearest(boxes, other.rect.x)
        if box and box is not kept:
            reqs += S.delete_object(box.id)
    if kept:
        reqs += caption_requests(kept, board)
    return reqs


# --------------------------------------------------------------
def bar_cells(widths, column):
    """How many blocks fit across one bar column."""
    if column >= len(widths) or not widths[column]:
        return BAR_MAX
    block = BLOCK_EM * BAR_SIZE / 72
    room = widths[column] / S.EMU_PER_INCH - BAR_MARGIN
    return max(1, min(BAR_MAX, int(room / block)))


# --------------------------------------------------------------
def bar(fraction, cells):
    """A bar of block characters for a fraction from 0 to 1."""
    eighths = round(max(0.0, min(1.0, fraction)) * cells * 8)
    full, part = divmod(eighths, 8)
    text = "█" * full + (BAR_PARTS[part] if part else "")
    return text or BAR_PARTS[1]


# --------------------------------------------------------------
def bar_texts(entries, cells):
    """(score bar, cost bar) for each entry, scaled to the
    best score above SCORE_FLOOR and the highest cost.

    cells is the most blocks each bar column holds.
    """
    top = max((e.get("score", 0) for e in entries),
              default=0) - SCORE_FLOOR
    dear = max((e.get("cost") or 0 for e in entries),
               default=0)
    return [(bar((e.get("score", 0) - SCORE_FLOOR) / top
                 if top > 0 else 0, cells[0]),
             " " if e.get("cost") is None or not dear
             else bar(e["cost"] / dear, cells[1]))
            for e in entries]


# --------------------------------------------------------------
def cost_label(entry):
    """The cost per task as the page shows it: $23.46."""
    cost = entry.get("cost")
    return "n/a" if cost is None else f"${cost:,.2f}"


# --------------------------------------------------------------
def row_requests(table, row, old, entry, bars):
    """Requests that make one table row show one entry."""
    name = entry.get("name", "")
    reqs = []
    if old[1] != name:
        colour = TABLE_COLORS.get(entry.get("vendor"),
                                  TABLE_COLORS["other"])
        reqs += S.cell_colour(table.id, row, 0, colour)
        reqs += S.swap_cell_text(table.id, row, 1, old[1], name)
        if entry.get("url"):
            reqs += S.cell_link(table.id, row, 1, entry["url"])
    new = [str(entry.get("score")), bars[0],
           cost_label(entry), bars[1]]
    for column, text in enumerate(new, start=2):
        reqs += S.swap_cell_text(table.id, row, column,
                                 old[column], text)
    return reqs


# --------------------------------------------------------------
def missing_columns(head):
    """(after, header) for each column LAYOUT lacks, in order."""
    have = [h.strip().lower() for h in head]
    missing = []
    for index, want in enumerate(LAYOUT):
        if index < len(have) and have[index] == want.lower():
            continue
        have.insert(index, want.lower())
        missing.append((index - 1, want))
    return missing


# --------------------------------------------------------------
def with_columns(cells, missing):
    """A row's cells as they will be once columns are added."""
    row = list(cells)
    for after, _ in missing:
        row.insert(after + 1, "")
    return (row + [""] * len(LAYOUT))[:len(LAYOUT)]


# --------------------------------------------------------------
def planned_widths(table, missing):
    """Each column's width in EMU once columns are added.

    Added columns resize all of them to SHARES of the
    table's width; [] when that width is unknown.
    """
    total = sum(table.columns)
    if not missing:
        return list(table.columns)
    if not total:
        return []
    return [max(S.MIN_COLUMN, round(share * total))
            for share in SHARES]


# --------------------------------------------------------------
def column_requests(table, missing, widths):
    """Add the missing columns, sized and with headers."""
    reqs = []
    for after, header in missing:
        reqs += S.insert_column(table.id, after)
        if header:
            reqs += S.swap_cell_text(table.id, 0, after + 1,
                                     "", header)
    if missing and widths:
        reqs += S.column_widths(table.id,
                                dict(enumerate(widths)))
    return reqs


# --------------------------------------------------------------
def style_requests(table, missing, rows):
    """Font and alignment for added columns and all bars.

    Every bar cell gets its size, colour and alignment each
    time the table changes, so a copied or older table
    always ends up with BAR_SIZE bars.
    """
    reqs = []
    for row in range(1, rows):
        for column, colour in BAR_COLOURS.items():
            reqs += S.cell_style(table.id, row, column,
                                 TABLE_FONT, BAR_SIZE, False,
                                 "START", colour)
    for after, header in missing:
        if not header:
            continue
        for row in range(rows):
            reqs += S.cell_style(
                table.id, row, after + 1, TABLE_FONT,
                TABLE_SIZE, row == 0, "END" if row else "START")
    return reqs


# --------------------------------------------------------------
def table_requests(table, board):
    """Requests that fill one table from one board.

    A table missing the Cost or bar columns gets them, in
    the table's font: bold header, figures right-aligned.
    """
    entries = board.get("entries", [])
    rows = min(len(table.cells), len(entries) + 1)
    missing = missing_columns(table.cells[0])
    widths = planned_widths(table, missing)
    reqs = column_requests(table, missing, widths)
    cells = (bar_cells(widths, 3), bar_cells(widths, 5))
    bars = bar_texts(entries[:rows - 1], cells)
    for row in range(1, rows):
        old = with_columns(table.cells[row], missing)
        reqs += row_requests(table, row, old,
                             entries[row - 1], bars[row - 1])
    if not reqs:
        return []
    return reqs + style_requests(table, missing, rows)


# --------------------------------------------------------------
def hand_requests(deck, boards):
    """Fill the hand-made table and date; [] if current."""
    page = K.table_page(deck)
    if not page:
        return []
    reqs = tables_requests(page, boards[0])
    day = cutoff_day(boards)
    if day:
        reqs += W.replace_date(W.date_box(page), day)
    return reqs


# --------------------------------------------------------------
def allowed_ids(deck):
    """The hand-made tables, captions and date box."""
    page = K.table_page(deck)
    if not page or deck.slide(T.PAGE_BENCH):
        return ()
    ids = [s.id for s in K.board_tables(page) + captions(page)]
    box = W.date_box(page)
    return tuple(ids + ([box.id] if box else []))


# --------------------------------------------------------------
def script_requests(deck, data, force):
    """Rebuild the script's page unless it is current."""
    if not page_or_stop(deck, T.PAGE_BENCH, LABEL):
        return []
    note = B.cutoff_note(data["boards"])
    shown = deck.shape(DATE_BOX)
    if shown and shown.text.strip() == note and not force:
        log(f"{LABEL}: already current ({note}).")
        return []
    sid = T.PAGE_BENCH
    wanted = R.render_bench(sid, sid, data, B, fill=None)
    report_frozen(deck, W.created(wanted), LABEL)
    return W.replace_owned(deck, sid, wanted)


# --------------------------------------------------------------
def plan_for(data, force):
    """Build the planning function for run_plan."""

    # --------------------------------------
    def plan(deck):
        """The script's page, or else the hand-made one."""
        boards = data["boards"]
        if deck.slide(T.PAGE_BENCH):
            return [(LABEL, script_requests(deck, data, force))]
        if not K.table_page(deck):
            log(f"{LABEL}: no Benchmarks slide in the talk")
            return []
        reqs = hand_requests(deck, boards)
        if not reqs:
            log(f"{LABEL}: already current "
                f"({cutoff_day(boards)}).")
        return [(LABEL, reqs)]

    return plan


# --------------------------------------------------------------
def main():
    """Refresh the benchmarks page of one deck."""
    no_fetch = "--no-fetch" in sys.argv
    argv = [a for a in sys.argv[1:] if a != "--no-fetch"]
    step = start("Update the benchmarks slide", argv)
    if not no_fetch:
        fetch_leaderboard()
    data = load_boards()
    if not data or not data.get("boards"):
        log("ERROR: no leaderboard data. Run "
            "python3 -m sources.leaderboard")
        sys.exit(1)
    allow = allowed_ids(G.read_deck(step.slides, step.deck_id))
    sent = W.run_plan(step.slides, step.deck_id,
                      plan_for(data, step.args.force), LABEL,
                      allow=allow)
    if sent > 0:
        log(f"{LABEL}: updated ({sent} requests)")


# --------------------------------------------------------------
if __name__ == "__main__":
    main()
