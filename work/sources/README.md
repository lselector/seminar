# sources

Outside content, gathered on this machine.

| Module | Owns |
|---|---|
| `leaderboard.py` | Top 25 of the Arena Agent Code board (https://arena.ai/leaderboard/agent/code) with median cost per task into `data/leaderboard.json` and `data/leaderboard_agent_code.xlsx`. Reads the page in a visible, off-screen Chrome window, since Cloudflare blocks curl and headless Chrome. Run: `python3 -m sources.leaderboard` |
| `hiring.py` | Indeed postings indexes (FRED), Indeed AI share, Dice's Top 50 Skills embed. Run: `python3 -m sources.hiring` |
| `pictures.py` | one picture: download or screenshot, then clean (`prepare`, `challenged`) |
| `fetch_images.py` | download and headless Chrome helpers used by `pictures.py` |
| `clean_images.py` | the ImageMagick conversion used by `pictures.py` |

`fetch_images.py` and `clean_images.py` still have command
lines from the earlier Markdown workflow; nothing calls them.

Depends on `layout` only.
