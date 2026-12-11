#!/usr/bin/env python3
"""Extract the top 25 of the Arena Agent Code leaderboard.

Usage (from work/):
  python -m sources.leaderboard

Description:
  Fetches https://arena.ai/leaderboard/agent/code
  in a visible Chrome window (Cloudflare
  blocks curl), extracts the top 25 models
  of its Coding Index with their scores
  and median cost per task (P50, in USD),
  and saves them into an Excel file (.xlsx)
  and one JSON file.

  Each model name in the Excel output is
  a clickable hyperlink to its Arena page.

  The JSON file is the contract read by
  g4_update_bench.py, which fills the
  Benchmarks slide's one table.
  This module owns vendor classification,
  so the renderer never repeats those rules.

Output files:
  data/leaderboard_agent_code.xlsx
  data/leaderboard.json

Requirements:
  pip install openpyxl

Created: 2026-07-10
Last updated: 2026-12-11 (cost per task)
"""

import datetime as dt
import json
import re
import os
import sys
from urllib.parse import quote
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment
)

from sources import element_shot as E

# work/data, whatever directory the command runs from.
DATA_DIR = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "data")

BOARDS = [
    {
        "url": "https://arena.ai/leaderboard/agent/code",
        "label": "Arena Agent Code",
        "xlsx": os.path.join(DATA_DIR,
                             "leaderboard_agent_code.xlsx"),
    },
]

JSON_OUT = os.path.join(DATA_DIR, "leaderboard.json")

NUM_ROWS = 25
FONT_NAME = "Calibri"
FONT_SIZE = 8

VENDOR_RULES = [
    ("anthropic", ["claude"]),
    ("google", [
        "gemini", "gemma", "palm", "bard"
    ]),
    ("openai", [
        "gpt-", "chatgpt", "o1-", "o3-"
    ]),
    ("opensource", [
        "llama", "mistral", "qwen",
        "deepseek", "yi-", "phi-",
        "command-r", "dbrx", "falcon",
        "vicuna", "wizardlm", "solar",
        "mixtral", "olmo", "jamba",
        "internlm", "glm", "kimi",
    ]),
]

VENDOR_COLORS = {
    "anthropic": "4472C4",
    "google":    "FF0000",
    "openai":    "FFD700",
    "opensource": "00B050",
    "other":     "D9D9D9",
}

# --------------------------------------------------------------
def fetch_html(url):
    """Fetch a board's HTML in a visible Chrome window.

    Cloudflare stops curl and headless Chrome with a
    JavaScript challenge; a real window passes it.
    """
    html = E.page_html(url, "indexBoard", visible=True)
    if not html:
        print(f"Error fetching {url}")
        sys.exit(1)
    return html

# --------------------------------------------------------------
def json_list(html, section, key):
    """The JSON list under key, after section, in the page.

    The page embeds its data as escaped JSON in a script.
    """
    for quote_mark in ('\\"', '"'):
        start = html.find(f'{quote_mark}{section}{quote_mark}:')
        if start == -1:
            continue
        idx = html.find(f'{quote_mark}{key}{quote_mark}:', start)
        bracket = html.find('[', idx)
        if idx == -1 or bracket == -1:
            continue
        chunk = html[bracket:bracket + 800000]
        chunk = chunk.replace('\\"', '"')
        chunk = chunk.replace('\\\\', '\\')
        try:
            return json.JSONDecoder().raw_decode(chunk)[0]
        except json.JSONDecodeError:
            continue
    return []

# --------------------------------------------------------------
def task_cost(stats):
    """Median USD per task, or None when nothing was priced."""
    if not stats.get("pricedSampleCount"):
        return None
    return stats.get("medianUsd")

# --------------------------------------------------------------
def extract_entries(html):
    """The Coding Index rows, best first.

    Scores and ranks come from the index board, which is
    what the page shows; display names and licences come
    from the snapshot rows, and the cost per task from the
    cost stats, all matched by contender name.
    """
    index = json_list(html, "indexBoard", "entries")
    rows = json_list(html, "snapshot", "rows")
    info = {r.get("contenderName"): r for r in rows}
    costs = {c.get("contenderName"): c for c in
             json_list(html, "costStats", "entries")}
    entries = []
    for item in sorted(index,
                       key=lambda e: e.get("rank", 10**9)):
        row = info.get(item.get("contenderName"), {})
        entries.append({
            "name": row.get("model")
                    or item.get("contenderName", ""),
            "license": row.get("license"),
            "score": item.get("indexScore", 0),
            "cost": task_cost(costs.get(
                item.get("contenderName"), {})),
        })
    return entries

# --------------------------------------------------------------
def extract_cutoff(html):
    """Read the date the index's data ends on.

    Arena publishes it as cutoffTime next to the index
    entries. It is what the board actually reflects, which
    is usually a day or more before we download it.
    """
    match = re.search(
        r'cutoffTime\\?":\\?"(\d{4}-\d{2}-\d{2})', html
    )
    return match.group(1) if match else None

# --------------------------------------------------------------
def model_page_url(name):
    """Build Arena page URL for a model."""
    return (
        "https://arena.ai/leaderboard/model/"
        + quote(name)
    )

# --------------------------------------------------------------
def get_vendor(name, license=None):
    """Vendor category from the name, else the licence.

    A model the name rules miss but that ships under an
    open licence (anything but Proprietary) is open source.
    """
    lower = name.lower()
    for vendor, keywords in VENDOR_RULES:
        for kw in keywords:
            if kw in lower:
                return vendor
    if license and license != "Proprietary":
        return "opensource"
    return "other"

# --------------------------------------------------------------
def make_color_fill(vendor):
    """Create a PatternFill for a vendor."""
    color = VENDOR_COLORS.get(
        vendor, VENDOR_COLORS["other"]
    )
    return PatternFill(
        start_color=color,
        end_color=color,
        fill_type="solid",
    )

# --------------------------------------------------------------
def make_fonts():
    """Build the base, header, and link fonts."""
    return {
        "base": Font(
            name=FONT_NAME, size=FONT_SIZE
        ),
        "header": Font(
            name=FONT_NAME, size=FONT_SIZE,
            bold=True
        ),
        "link": Font(
            name=FONT_NAME, size=FONT_SIZE,
            color="0563C1", underline="single"
        ),
    }

# --------------------------------------------------------------
def write_header(ws, fonts):
    """Write and style the header row."""
    ws["A1"] = "Code"
    ws["B1"] = "Model"
    ws["C1"] = "Score"
    ws["D1"] = "Cost"
    for cell in [ws["A1"], ws["B1"], ws["C1"], ws["D1"]]:
        cell.font = fonts["header"]

# --------------------------------------------------------------
def write_row(ws, row, entry, fonts):
    """Write one model row with its vendor swatch."""
    vendor = entry["vendor"]
    cell_a = ws.cell(
        row=row, column=1, value="■"
    )
    cell_a.font = Font(
        name=FONT_NAME, size=FONT_SIZE,
        color=VENDOR_COLORS.get(
            vendor, VENDOR_COLORS["other"]
        ),
    )
    cell_a.fill = make_color_fill(vendor)
    cell_b = ws.cell(
        row=row, column=2, value=entry["name"]
    )
    cell_b.hyperlink = entry["url"]
    cell_b.font = fonts["link"]
    ws.cell(
        row=row, column=3, value=entry["score"]
    ).font = fonts["base"]
    cost = ws.cell(row=row, column=4, value=entry["cost"])
    cost.font = fonts["base"]
    cost.number_format = '"$"#,##0.00'

# --------------------------------------------------------------
def apply_sheet_layout(ws, count):
    """Set column widths, row heights, alignment."""
    no_pad = Alignment(
        indent=0, wrap_text=False,
        vertical="center"
    )
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 6
    ws.column_dimensions["D"].width = 7
    for row in range(1, count + 2):
        ws.row_dimensions[row].height = 11
    for row_cells in ws.iter_rows(
        min_row=1, max_row=count + 1,
        min_col=1, max_col=4
    ):
        for cell in row_cells:
            cell.alignment = no_pad

# --------------------------------------------------------------
def save_to_excel(rows, output_file):
    """Save leaderboard rows to an Excel file."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Leaderboard"
    fonts = make_fonts()
    write_header(ws, fonts)
    for index, entry in enumerate(rows):
        write_row(ws, index + 2, entry, fonts)
    apply_sheet_layout(ws, len(rows))
    wb.save(output_file)

# --------------------------------------------------------------
def build_rows(entries, num_rows):
    """Build the top-N rows as plain dictionaries."""
    return [
        {
            "name": e["name"],
            "score": int(round(e["score"])),
            "vendor": get_vendor(e["name"], e["license"]),
            "url": model_page_url(e["name"]),
            "cost": None if e["cost"] is None
                    else round(e["cost"], 2),
        }
        for e in entries[:num_rows]
    ]

# --------------------------------------------------------------
def process_board(board):
    """Fetch one board, save XLSX, return its rows."""
    url = board["url"]
    print(f"Fetching {url} ...")
    html = fetch_html(url)
    entries = extract_entries(html)
    print(f"  Found {len(entries)} models")
    if not entries:
        print(
            "  ERROR: no models found -- "
            "page format may have changed"
        )
        sys.exit(1)
    rows = build_rows(entries, NUM_ROWS)
    save_to_excel(rows, board["xlsx"])
    print(f"  Saved to {board['xlsx']}")
    return rows, extract_cutoff(html)

# --------------------------------------------------------------
def save_to_json(boards, output_file):
    """Write the boards as one JSON contract file."""
    directory = os.path.dirname(output_file)
    if directory:
        os.makedirs(directory, exist_ok=True)
    payload = {
        "fetched": dt.date.today().isoformat(),
        "boards": boards,
    }
    with open(output_file, "w",
              encoding="utf-8") as handle:
        json.dump(payload, handle, indent=2)
    print(f"  Saved to {output_file}")

# --------------------------------------------------------------
def main():
    """Main function."""
    boards = []
    for board in BOARDS:
        rows, cutoff = process_board(board)
        print(f"  Data through {cutoff}")
        boards.append({
            "label": board["label"],
            "url": board["url"],
            "cutoff": cutoff,
            "entries": rows,
        })
    save_to_json(boards, JSON_OUT)
    print("\nDone!")

# --------------------------------------------------------------
if __name__ == "__main__":
    main()
