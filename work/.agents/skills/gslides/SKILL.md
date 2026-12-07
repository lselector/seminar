---
name: gslides
description: Show an interactive clickable list of all available gslides-* skills so the user can select which Google Slides seminar deck skill to run. Use whenever the user types /gslides or asks to choose from the gslides skills.
---

# Interactive Google Slides Skill Selector (`/gslides`)

When the user types `/gslides` (or asks to pick a `gslides` skill), **immediately call the `ask_question` tool** with the following question and options so the user can click the skill they want to run:

- **Question**: `Which Google Slides skill would you like to run?`
- **Options**:
  - `gslides-add-news — Find this week's AI news and add new topics to the deck`
  - `gslides-update-toc — Rebuild the Table of Contents and epigraph on slide 1`
  - `gslides-update-benchmarks — Refresh the LM Arena leaderboards (English & Coding)`
  - `gslides-update-aa-index — Refresh the Artificial Analysis Intelligence Index slide`
  - `gslides-update-youtube — Refresh YouTube subscriber/video counts and screenshots`
  - `gslides-update-layoffs — Refresh Jobs and Layoffs totals and chart screenshots`
  - `gslides-update-hiring — Refresh Tech Hiring stats (FRED/Indeed) and Dice Top 50 Skills`
  - `gslides-epigraphs — Extract deck text and generate 30 candidate epigraphs`

Once the user clicks an option, read the corresponding `SKILL.md` in `.agents/skills/<skill-name>/SKILL.md` (or `/Users/levselector/Documents/GitHub/seminar/.claude/skills/<skill-name>/SKILL.md`) and execute its instructions from `/Users/levselector/Documents/GitHub/seminar/work`.
