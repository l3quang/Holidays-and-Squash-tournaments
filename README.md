# Holidays and Squash tournaments

Family planner: school holidays (UK / US / HK / Singapore / China) + junior & pro squash calendars.

## Files

- `Holiday_Calendar_2026_2027.xlsx` — the master workbook (tabs: Master Calendar, country sheets, Squash Junior Events, PSA Events)
- `index.html` — interactive dashboard (tables + calendar view per tab, incl. PSA Events)
- `gantt.html` — Gantt-style timeline of everything on one merged track (see below)

## gantt.html — how to read it

- **One merged timeline**: junior events, PSA pro events and school breaks are interleaved by start date — no separate sections — so you can see an event against the holidays around it. Each row is tagged (`Junior · Gold`, `PSA · Platinum`, `Hong Kong · ISF`, …) and colour-coded (squash = level colours, breaks = country colours).
- **Public holidays** are diamond markers in a compact per-country strip at the top (toggleable).
- **Zoom**: quick buttons (`Full 2026–27`, `2026`, `2027`), `◀ ▶` pan by the current span, or pick a custom `from`/`to` month. Zoomed to ~2 months or less, day gridlines and day numbers appear.
- **Overlap highlighter**: the `overlap` dropdown (defaults to Hong Kong) outlines in green every event that falls inside that country's school breaks, with a live count.
- Plus: text search, per-country show/hide toggles, category toggles (Junior / PSA / breaks), a red "today" line, and hover tooltips with full details.

## Updating — IMPORTANT

**Whenever data is updated, the HTML pages must be updated too.** Run the whole pipeline:

```
python update_all.py
```

This runs: `build_holiday_spreadsheet.py` → `add_squash_sheet.py` → `add_psa_sheet.py` → `export_and_build.py` → `build_gantt.py`.

- `python update_all.py --no-rebuild` skips the base workbook rebuild (keeps manual workbook edits).
- `add_psa_sheet.py` fetches the official PSA calendar live (psasquashtour.com); run it again later in the season to pick up newly announced events (e.g. Aug–Dec 2027, published with the 2027/28 season page).
