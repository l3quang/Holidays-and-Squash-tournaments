# Holidays and Squash tournaments

Family planner: school holidays (UK / US / HK / Singapore / China) + junior & pro squash calendars.

## Files

- `Holiday_Calendar_2026_2027.xlsx` — the master workbook (tabs: Master Calendar, country sheets, Squash Junior Events, PSA Events)
- `index.html` — interactive dashboard (tables + calendar view per tab)
- `gantt.html` — Gantt-style timeline: junior/PSA events vs school breaks, with overlap highlighting

## Updating — IMPORTANT

**Whenever data is updated, the HTML pages must be updated too.** Run the whole pipeline:

```
python update_all.py
```

This runs: `build_holiday_spreadsheet.py` → `add_squash_sheet.py` → `add_psa_sheet.py` → `export_and_build.py` → `build_gantt.py`.

- `python update_all.py --no-rebuild` skips the base workbook rebuild (keeps manual workbook edits).
- `add_psa_sheet.py` fetches the official PSA calendar live (psasquashtour.com); run it again later in the season to pick up newly announced events (e.g. Aug–Dec 2027, published with the 2027/28 season page).
