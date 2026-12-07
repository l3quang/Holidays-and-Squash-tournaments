"""
Builds gantt.html — Gantt-style timeline of school holidays vs squash events.

Reads Holiday_Calendar_2026_2027.xlsx (source of truth) and writes a
self-contained gantt.html next to it — no external libraries at runtime.

Sections: Junior Squash Events · PSA Events (pro, hidden by default) ·
per-country School Breaks + Public Holiday markers.
A country selector highlights events that overlap that country's school breaks.

Part of the refresh pipeline — run via update_all.py (or standalone).
"""

import json
from datetime import date, datetime
from html import escape
from pathlib import Path

import openpyxl

BASE = Path(r"D:\Work\claude\QL\holiday\Holidays and Squash tournaments")
XL   = BASE / "Holiday_Calendar_2026_2027.xlsx"
OUT  = BASE / "gantt.html"

WINDOW = (date(2026, 1, 1), date(2027, 12, 31))   # chart window
TOTAL_DAYS = (WINDOW[1] - WINDOW[0]).days + 1

COUNTRY_ORDER = ["Hong Kong", "China", "Singapore", "UK", "US", "Japan", "EU"]

# Same palettes as export_and_build.py
HOLIDAY_COLORS = {
    "UK": "#D6E4F7", "US": "#FFF2CC", "Hong Kong": "#FCE4D6", "Singapore": "#E2EFDA",
    "China": "#F4CCCC", "EU": "#EAD1DC", "Japan": "#D9EAD3",
}
SQUASH_COLORS = {
    "World Championship":    ("#7B3F9E", "#fff"),
    "World Championships":   ("#7B3F9E", "#fff"),
    "Asian Championship":    ("#CC0000", "#fff"),
    "Tour Finals":           ("#FFC000", "#000"),
    "Championship Qualifier":("#C9B3E0", "#000"),
    "Diamond":               ("#B4C7E7", "#000"),
    "Platinum":              ("#FCE4D6", "#000"),
    "Gold":                  ("#FFF2CC", "#000"),
    "Silver":                ("#E2EFDA", "#000"),
    "Bronze":                ("#D6E4F7", "#000"),
    "Copper":                ("#F8CBAD", "#000"),
    "National/Regional":     ("#F2F2F2", "#000"),
    "Challenger":            ("#F2F2F2", "#000"),
    "Estimated":             ("#FFE082", "#000"),
}
PSA_LEVEL_ORDER = ["World Championships", "Tour Finals", "Championship Qualifier",
                   "Diamond", "Platinum", "Gold", "Silver", "Bronze", "Copper"]

MONTHS = {"Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
          "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12}

def parse_d(s):
    if isinstance(s, datetime):
        return s.date()
    if isinstance(s, date):
        return s
    if not s:
        return None
    p = str(s).strip().split()
    if len(p) < 3:
        return None
    try:
        return date(int(p[2]), MONTHS[p[1]], int(p[0]))
    except (KeyError, ValueError):
        return None

def fmt(d): return d.strftime("%d %b %Y").lstrip("0") if hasattr(d, "strftime") else str(d)

def sheet_rows(ws):
    headers = [ws.cell(2, c).value for c in range(1, ws.max_column + 1)]
    out = []
    for r in range(3, ws.max_row + 1):
        row = {h: ws.cell(r, i).value for i, h in enumerate(headers, 1) if h}
        if any(v not in (None, "") for v in row.values()):
            out.append(row)
    return out

# ── Load workbook ─────────────────────────────────────────────────────────────
wb = openpyxl.load_workbook(XL)

holidays, junior, psa = [], [], []
for r in sheet_rows(wb["Master Calendar"]):
    s = parse_d(r.get("Start Date"))
    if not s:
        continue
    e = parse_d(r.get("End Date")) or s
    holidays.append(dict(name=r.get("Holiday / Break", ""), s=s, e=e,
                         type=r.get("Type", ""), country=r.get("Country", ""),
                         system=r.get("System / Source", ""), notes=r.get("Notes", "")))

for r in sheet_rows(wb["Squash Junior Events"]):
    s = parse_d(r.get("Start Date"))
    if not s:
        continue
    e = parse_d(r.get("End Date")) or s
    junior.append(dict(name=r.get("Tournament / Event", ""), s=s, e=e,
                       level=r.get("Level / Status", "") or "National/Regional",
                       confirmed="Estimated" in (r.get("Confirmed?", "") or ""),
                       venue=r.get("Venue", ""), country=r.get("Country", ""),
                       org=r.get("Organiser", ""), notes=r.get("Notes / Source", "")))

if "PSA Events" in wb.sheetnames:
    for r in sheet_rows(wb["PSA Events"]):
        s = parse_d(r.get("Start Date"))
        if not s:
            continue
        e = parse_d(r.get("End Date")) or s
        lm, lw = r.get("Level (M)", "") or "", r.get("Level (W)", "") or ""
        top = next((l for l in PSA_LEVEL_ORDER if l in (lm, lw)),
                   "Challenger" if (lm or lw) else "Challenger")
        psa.append(dict(name=r.get("Tournament / Event", ""), s=s, e=e,
                        level=top, lm=lm, lw=lw, prize=r.get("Prize Money (M / W)", ""),
                        status=r.get("Status", ""), venue=r.get("Venue", ""),
                        country=r.get("Country", "")))

# Clamp to window
def in_window(ev):
    if ev["e"] < WINDOW[0] or ev["s"] > WINDOW[1]:
        return False
    ev["s"] = max(ev["s"], WINDOW[0])
    ev["e"] = min(ev["e"], WINDOW[1])
    return True

holidays = [h for h in holidays if in_window(h)]
junior   = [j for j in junior if in_window(j)]
psa      = [p for p in psa if in_window(p)]
junior.sort(key=lambda j: (j["s"], j["name"]))
psa.sort(key=lambda p: (p["s"], p["name"]))

def day_idx(d): return (d - WINDOW[0]).days
def pct(d): return day_idx(d) / TOTAL_DAYS * 100

# ── HTML row builders ─────────────────────────────────────────────────────────
def event_bar(name, s, e, color, text_color, tooltip, cls="bar"):
    left, width = pct(s), max((e - s).days + 1, 1) / TOTAL_DAYS * 100
    label = escape(name) if width >= 4.5 else ""
    return (f'<div class="{cls}" data-s="{day_idx(s)}" data-e="{day_idx(e)}" '
            f'data-name="{escape(name.lower())}" '
            f'style="left:{left:.3f}%;width:{max(width, 0.35):.3f}%;'
            f'background:{color};color:{text_color}" title="{escape(tooltip)}">{label}</div>')

def row_html(label, sub, bars, row_cls=""):
    sub_html = f'<div class="gsub">{escape(sub)}</div>' if sub else ""
    return (f'<div class="grow {row_cls}"><div class="glabel"><div class="gname">'
            f'{escape(label)}</div>{sub_html}</div><div class="gtrack">{bars}</div></div>')

def event_tooltip(name, s, e, extra):
    rng = fmt(s) if s == e else f"{fmt(s)} → {fmt(e)}"
    return f"{name}\n{rng}" + (f"\n{extra}" if extra else "")

# Junior events section
junior_rows = []
for j in junior:
    lvl = "Estimated" if j["confirmed"] else j["level"]
    bg, fg = SQUASH_COLORS.get(lvl, SQUASH_COLORS["National/Regional"])
    extra = f'{j["level"]} · {j["venue"]}, {j["country"]}'
    if j["notes"]:
        extra += f'\n{j["notes"]}'
    bar = event_bar(j["name"], j["s"], j["e"], bg, fg,
                    event_tooltip(j["name"], j["s"], j["e"], extra), cls="bar ev-junior")
    junior_rows.append(row_html(j["name"], f'{j["venue"]}, {j["country"]}', bar, "evrow"))

# PSA events section
psa_rows = []
for p in psa:
    bg, fg = SQUASH_COLORS.get(p["level"], SQUASH_COLORS["Challenger"])
    lv = " / ".join(x for x in (p["lm"], p["lw"]) if x)
    extra = f'{lv} · {p["prize"]} · {p["status"]}\n{p["venue"]}, {p["country"]}'
    bar = event_bar(p["name"], p["s"], p["e"], bg, fg,
                    event_tooltip(p["name"], p["s"], p["e"], extra), cls="bar ev-psa")
    psa_rows.append(row_html(p["name"], f'{lv} · {p["venue"]}, {p["country"]}', bar, "evrow"))

# Holiday sections per country
breaks_by_country = {c: [] for c in COUNTRY_ORDER}
country_sections = []
for country in COUNTRY_ORDER:
    hs = [h for h in holidays if h["country"] == country]
    if not hs:
        continue
    color = HOLIDAY_COLORS.get(country, "#F2F2F2")
    rows = []
    breaks = sorted((h for h in hs if h["type"].startswith("School Break")),
                    key=lambda h: h["s"])
    for h in breaks:
        breaks_by_country[country].append([day_idx(h["s"]), day_idx(h["e"])])
        system = h["type"].replace("School Break - ", "")
        tip = event_tooltip(h["name"], h["s"], h["e"], f'{system} · {country}' +
                            (f'\n{h["notes"]}' if h["notes"] else ""))
        bar = event_bar(h["name"], h["s"], h["e"], color, "#1a1a1a", tip, cls="bar ev-hol")
        rows.append(row_html(h["name"], system, bar))
    phs = sorted((h for h in hs if h["type"] == "Public Holiday"), key=lambda h: h["s"])
    if phs:
        marks = "".join(
            f'<div class="ph" style="left:{pct(h["s"]):.3f}%;background:{color}" '
            f'title="{escape(h["name"] + " — " + fmt(h["s"]))}"></div>' for h in phs)
        rows.append(row_html(f"{country} public holidays", f"{len(phs)} days", marks, "phrow"))
    body = "\n".join(rows)
    country_sections.append(
        f'<div class="gsec sec-hol" data-country="{escape(country)}">'
        f'<div class="gsec-hdr" style="border-left:10px solid {color}">{escape(country)}'
        f'<span class="gsec-count">{len(breaks)} breaks · {len(phs)} public holidays</span></div>{body}</div>')

# ── Assemble page ─────────────────────────────────────────────────────────────
months = []
d = date(WINDOW[0].year, WINDOW[0].month, 1)
while d <= WINDOW[1]:
    nxt = date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    months.append((d, min(nxt, date(WINDOW[1].year, WINDOW[1].month, 31))))
    d = nxt
month_hdr = "".join(
    f'<div class="mh{" yr" if m.month == 1 else ""}" style="left:{pct(m):.3f}%">'
    f'{m.strftime("%b")} {m.strftime("’%y") if m.month in (1, 7) else ""}</div>'
    for m, _ in months)
gridlines = "".join(
    f'<div class="gl{" yl" if m.month == 1 else ""}" style="left:{pct(m):.3f}%"></div>'
    for m, _ in months)

today = date.today()
today_html = ""
if WINDOW[0] <= today <= WINDOW[1]:
    today_html = (f'<div class="today" style="left:{pct(today):.3f}%">'
                  f'<span class="today-lbl">Today {fmt(today)}</span></div>')

legend_levels = ["World Championships", "Asian Championship", "Diamond", "Platinum",
                 "Gold", "Silver", "Bronze", "Copper", "Challenger", "National/Regional",
                 "Estimated"]
legend_html = "".join(
    f'<span class="lg" style="background:{SQUASH_COLORS[l][0]};color:{SQUASH_COLORS[l][1]}">{l}</span>'
    for l in legend_levels)
country_toggles = "".join(
    f'<label class="tg" style="border-color:{HOLIDAY_COLORS[c]}">'
    f'<input type="checkbox" data-ctry="{escape(c)}" checked> {escape(c)}</label>'
    for c in COUNTRY_ORDER if any(h["country"] == c for h in holidays))

DATA_JS = json.dumps({"breaks": breaks_by_country}, ensure_ascii=False)

HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Squash &amp; Holiday Timeline — 2026–2027</title>
<style>
  :root { --navy:#1F4E79; --blue:#2E75B6; --border:#BFBFBF; --muted:#666; }
  *, *::before, *::after { box-sizing:border-box; margin:0; padding:0; }
  body { font-family:Calibri,'Segoe UI',sans-serif; font-size:13px; background:#eef3f9; color:#1a1a1a; }
  .site-header { background:linear-gradient(135deg,var(--navy) 0%,var(--blue) 100%); color:#fff; padding:16px 24px; }
  .site-header h1 { font-size:19px; font-weight:700; }
  .site-header p { font-size:12px; opacity:.85; margin-top:4px; }
  .site-header a { color:#fff; }
  .controls { display:flex; flex-wrap:wrap; gap:8px 14px; align-items:center; background:#fff;
              padding:10px 24px; border-bottom:1px solid var(--border); position:sticky; top:0; z-index:50; }
  .controls input[type=text] { padding:6px 10px; border:1px solid var(--border); border-radius:6px;
              font-size:13px; font-family:inherit; width:220px; }
  .controls select { padding:6px 8px; border:1px solid var(--border); border-radius:6px; font-family:inherit; }
  .tg { display:inline-flex; gap:5px; align-items:center; padding:3px 9px; border:1px solid var(--border);
        border-radius:999px; cursor:pointer; font-size:12px; background:#fff; user-select:none; }
  .tg input { accent-color:var(--blue); }
  .legend { display:flex; flex-wrap:wrap; gap:6px; padding:10px 24px 0; align-items:center; }
  .lg { padding:2px 8px; border-radius:4px; font-size:11px; border:1px solid rgba(0,0,0,.12); font-weight:600; }
  .chart-wrap { margin:12px 24px 32px; background:#fff; border-radius:8px; box-shadow:0 2px 8px rgba(0,0,0,.12);
                overflow:auto; max-height:calc(100vh - 210px); }
  .canvas { position:relative; min-width:1600px; }
  .grow { display:flex; border-bottom:1px solid #EDF1F7; }
  .grow:hover { background:#F4F8FD; }
  .glabel { flex:0 0 300px; padding:3px 8px; position:sticky; left:0; background:#fff; z-index:3;
            border-right:1px solid var(--border); overflow:hidden; }
  .grow:hover .glabel { background:#F4F8FD; }
  .gname { font-size:11.5px; font-weight:600; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .gsub { font-size:10px; color:var(--muted); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .gtrack { flex:1; position:relative; height:24px; }
  .bar { position:absolute; top:4px; height:16px; border-radius:3px; font-size:10px; line-height:16px;
         padding:0 4px; white-space:nowrap; overflow:hidden; border:1px solid rgba(0,0,0,.18); cursor:default; }
  .bar.overlap { outline:2.5px solid #16a34a; outline-offset:0; box-shadow:0 0 6px #16a34a88; z-index:2; }
  .ph { position:absolute; top:7px; width:10px; height:10px; transform:rotate(45deg);
        border:1px solid rgba(0,0,0,.35); cursor:default; }
  .phrow .gname { font-weight:400; font-style:italic; color:var(--muted); }
  .gsec-hdr { position:sticky; left:0; z-index:4; padding:5px 10px; background:#EAF0F8; font-weight:700;
              font-size:12px; color:var(--navy); border-bottom:1px solid var(--border); }
  .gsec-count { font-weight:400; color:var(--muted); font-size:11px; margin-left:10px; }
  .mhdr { display:flex; position:sticky; top:0; z-index:5; background:#fff; border-bottom:2px solid var(--navy); }
  .mh-spacer { flex:0 0 300px; position:sticky; left:0; background:#fff; z-index:6; border-right:1px solid var(--border); }
  .mtrack { flex:1; position:relative; height:22px; }
  .mh { position:absolute; top:0; height:22px; font-size:10.5px; color:var(--muted); padding:4px 0 0 4px;
        border-left:1px solid #D5DDE8; white-space:nowrap; }
  .mh.yr { font-weight:700; color:var(--navy); border-left-color:var(--navy); }
  .gl { position:absolute; top:0; bottom:0; width:1px; background:#EDF1F7; z-index:0; pointer-events:none; }
  .gl.yl { background:#B9C6D8; }
  .today { position:absolute; top:0; bottom:0; width:0; border-left:2px solid #DC2626; z-index:2; pointer-events:none; }
  .today-lbl { position:absolute; top:2px; left:4px; background:#DC2626; color:#fff; font-size:9.5px;
               padding:1px 6px; border-radius:3px; white-space:nowrap; }
  .hidden { display:none !important; }
  #overlapCount { font-size:12px; color:#166534; font-weight:600; }
</style>
</head>
<body>
<div class="site-header">
  <h1>Holiday &amp; Squash Timeline — Gantt view</h1>
  <p>__SUBTITLE__ &nbsp;·&nbsp; Generated: __GENERATED__ &nbsp;·&nbsp; <a href="index.html">← Dashboard (table view)</a></p>
</div>
<div class="controls">
  <input type="text" id="q" placeholder="Search events…">
  <label class="tg"><input type="checkbox" id="tglJunior" checked> Junior events (__NJ__)</label>
  <label class="tg"><input type="checkbox" id="tglPsa"> PSA pro events (__NP__)</label>
  <label class="tg"><input type="checkbox" id="tglPh" checked> Public holiday markers</label>
  <span style="color:var(--muted);font-size:12px">Holidays:</span>
  __COUNTRY_TOGGLES__
  <span style="color:var(--muted);font-size:12px">Highlight overlaps with school breaks:</span>
  <select id="ovl">
    <option value="">— off —</option>
    __OVL_OPTIONS__
  </select>
  <span id="overlapCount"></span>
</div>
<div class="legend">__LEGEND__</div>
<div class="chart-wrap"><div class="canvas" id="canvas">
  <div class="mhdr"><div class="mh-spacer"></div><div class="mtrack">__MONTH_HDR__</div></div>
  <div style="position:relative">
    __GRIDLINES__
    __TODAY__
    <div class="gsec" id="secJunior">
      <div class="gsec-hdr" style="border-left:10px solid #B4C7E7">Junior Squash Events<span class="gsec-count">__NJ__ events · colour = level · amber = estimated dates</span></div>
      __JUNIOR_ROWS__
    </div>
    <div class="gsec hidden" id="secPsa">
      <div class="gsec-hdr" style="border-left:10px solid #FFC000">PSA Events (professional)<span class="gsec-count">__NP__ events · World Tour + Challenger Tour</span></div>
      __PSA_ROWS__
    </div>
    <div class="gsec-hdr" style="border-left:10px solid #1F4E79">School Breaks &amp; Public Holidays<span class="gsec-count">bars = school breaks · diamonds = public holidays</span></div>
    __COUNTRY_SECTIONS__
  </div>
</div></div>
<script>
const BREAKS = __DATA_JS__.breaks;
const q = document.getElementById('q');
q.addEventListener('input', () => {
  const s = q.value.trim().toLowerCase();
  document.querySelectorAll('.evrow').forEach(r => {
    const nm = (r.querySelector('.gname').textContent + ' ' + (r.querySelector('.gsub')||{textContent:''}).textContent).toLowerCase();
    r.classList.toggle('hidden', s && !nm.includes(s));
  });
});
document.getElementById('tglJunior').addEventListener('change', e =>
  document.getElementById('secJunior').classList.toggle('hidden', !e.target.checked));
document.getElementById('tglPsa').addEventListener('change', e =>
  document.getElementById('secPsa').classList.toggle('hidden', !e.target.checked));
document.getElementById('tglPh').addEventListener('change', e =>
  document.querySelectorAll('.phrow').forEach(r => r.classList.toggle('hidden', !e.target.checked)));
document.querySelectorAll('[data-ctry]').forEach(cb => cb.addEventListener('change', () => {
  document.querySelectorAll('.sec-hol').forEach(sec =>
    sec.classList.toggle('hidden', ![...document.querySelectorAll('[data-ctry]:checked')]
      .some(c => c.dataset.ctry === sec.dataset.country)));
}));
const ovl = document.getElementById('ovl');
ovl.addEventListener('change', () => {
  const ctry = ovl.value;
  let n = 0;
  document.querySelectorAll('.ev-junior, .ev-psa').forEach(b => {
    const s = +b.dataset.s, e = +b.dataset.e;
    const hit = ctry && (BREAKS[ctry] || []).some(([bs, be]) => s <= be && bs <= e);
    b.classList.toggle('overlap', !!hit);
    if (hit) n++;
  });
  document.getElementById('overlapCount').textContent =
    ctry ? n + ' event(s) overlap ' + ctry + ' school breaks' : '';
});
</script>
</body>
</html>
"""

html = (HTML
        .replace("__SUBTITLE__", "Junior & pro squash events vs school holidays — plan the season")
        .replace("__GENERATED__", datetime.now().strftime("%d %b %Y %H:%M"))
        .replace("__NJ__", str(len(junior)))
        .replace("__NP__", str(len(psa)))
        .replace("__COUNTRY_TOGGLES__", country_toggles)
        .replace("__OVL_OPTIONS__", "".join(
            f'<option value="{escape(c)}"{" selected" if c == "Hong Kong" else ""}>{escape(c)}</option>'
            for c in COUNTRY_ORDER if c in breaks_by_country))
        .replace("__LEGEND__", legend_html)
        .replace("__MONTH_HDR__", month_hdr)
        .replace("__GRIDLINES__", gridlines)
        .replace("__TODAY__", today_html)
        .replace("__JUNIOR_ROWS__", "\n".join(junior_rows))
        .replace("__PSA_ROWS__", "\n".join(psa_rows))
        .replace("__COUNTRY_SECTIONS__", "\n".join(country_sections))
        .replace("__DATA_JS__", DATA_JS))

OUT.write_text(html, encoding="utf-8")
print(f"Written: {OUT}")
print(f"  Junior events: {len(junior)} | PSA events: {len(psa)} | Holidays: {len(holidays)}")
print(f"  Window: {fmt(WINDOW[0])} → {fmt(WINDOW[1])}")
