"""
Builds gantt.html — Gantt-style timeline of school holidays vs squash events.

Reads Holiday_Calendar_2026_2027.xlsx (source of truth) and writes a
self-contained gantt.html next to it — no external libraries at runtime.

View design:
  * ONE merged chronological track — junior events, PSA events and school
    breaks are interleaved by date (tagged by category), so an event can be
    tracked against the holidays around it. Public holidays sit in a compact
    per-country diamond strip at the top.
  * Month-range zoom (quick buttons / from-to month selects / pan arrows)
    rescales the timeline; day gridlines appear when zoomed in close.
  * Overlap highlighter marks events that clash with a chosen country's
    school breaks (defaults to Hong Kong).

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

WINDOW = (date(2026, 1, 1), date(2027, 12, 31))   # full chart window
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
    holidays.append(dict(name=r.get("Holiday / Break", ""), s=s,
                         e=parse_d(r.get("End Date")) or s,
                         type=r.get("Type", ""), country=r.get("Country", ""),
                         system=r.get("System / Source", ""), notes=r.get("Notes", "")))

for r in sheet_rows(wb["Squash Junior Events"]):
    s = parse_d(r.get("Start Date"))
    if not s:
        continue
    junior.append(dict(name=r.get("Tournament / Event", ""), s=s,
                       e=parse_d(r.get("End Date")) or s,
                       level=r.get("Level / Status", "") or "National/Regional",
                       confirmed="Estimated" in (r.get("Confirmed?", "") or ""),
                       venue=r.get("Venue", ""), country=r.get("Country", ""),
                       org=r.get("Organiser", ""), notes=r.get("Notes / Source", "")))

if "PSA Events" in wb.sheetnames:
    for r in sheet_rows(wb["PSA Events"]):
        s = parse_d(r.get("Start Date"))
        if not s:
            continue
        lm, lw = r.get("Level (M)", "") or "", r.get("Level (W)", "") or ""
        top = next((l for l in PSA_LEVEL_ORDER if l in (lm, lw)), "Challenger")
        psa.append(dict(name=r.get("Tournament / Event", ""), s=s,
                        e=parse_d(r.get("End Date")) or s,
                        level=top, lm=lm, lw=lw, prize=r.get("Prize Money (M / W)", ""),
                        status=r.get("Status", ""), venue=r.get("Venue", ""),
                        country=r.get("Country", "")))

def in_window(ev):
    if ev["e"] < WINDOW[0] or ev["s"] > WINDOW[1]:
        return False
    ev["s"] = max(ev["s"], WINDOW[0])
    ev["e"] = min(ev["e"], WINDOW[1])
    return True

holidays = [h for h in holidays if in_window(h)]
junior   = [j for j in junior if in_window(j)]
psa      = [p for p in psa if in_window(p)]

def day_idx(d): return (d - WINDOW[0]).days

def tip(name, s, e, extra=""):
    rng = fmt(s) if s == e else f"{fmt(s)} → {fmt(e)}"
    return f"{name}\n{rng}" + (f"\n{extra}" if extra else "")

# ── JSON payload for the front end ────────────────────────────────────────────
items = []   # merged timeline rows: breaks + junior + psa
for j in junior:
    lvl = "Estimated" if j["confirmed"] else j["level"]
    bg, fg = SQUASH_COLORS.get(lvl, SQUASH_COLORS["National/Regional"])
    extra = f'{j["level"]} · {j["venue"]}, {j["country"]}' + (f'\n{j["notes"]}' if j["notes"] else "")
    items.append(dict(kind="j", name=j["name"], s=day_idx(j["s"]), e=day_idx(j["e"]),
                      color=bg, fg=fg, tag=f'Junior · {j["level"]}',
                      sub=f'{j["venue"]}, {j["country"]}',
                      tip=tip(j["name"], j["s"], j["e"], extra)))
for p in psa:
    bg, fg = SQUASH_COLORS.get(p["level"], SQUASH_COLORS["Challenger"])
    lv = " / ".join(x for x in (p["lm"], p["lw"]) if x)
    extra = f'{lv} · {p["prize"]} · {p["status"]}\n{p["venue"]}, {p["country"]}'
    items.append(dict(kind="p", name=p["name"], s=day_idx(p["s"]), e=day_idx(p["e"]),
                      color=bg, fg=fg, tag=f'PSA · {lv or p["level"]}',
                      sub=f'{p["venue"]}, {p["country"]}',
                      tip=tip(p["name"], p["s"], p["e"], extra)))
for h in holidays:
    if not h["type"].startswith("School Break"):
        continue
    system = h["type"].replace("School Break - ", "")
    color = HOLIDAY_COLORS.get(h["country"], "#F2F2F2")
    extra = f'{system} · {h["country"]}' + (f'\n{h["notes"]}' if h["notes"] else "")
    items.append(dict(kind="b", name=h["name"], s=day_idx(h["s"]), e=day_idx(h["e"]),
                      color=color, fg="#1a1a1a", tag=f'{h["country"]} · {system}',
                      sub=system, ctry=h["country"],
                      tip=tip(h["name"], h["s"], h["e"], extra)))
items.sort(key=lambda i: (i["s"], i["kind"] != "b", i["name"]))

ph_marks = []   # public holiday diamond markers
for h in holidays:
    if h["type"] != "Public Holiday":
        continue
    ph_marks.append(dict(ctry=h["country"], name=h["name"], d=day_idx(h["s"]),
                         color=HOLIDAY_COLORS.get(h["country"], "#F2F2F2"),
                         tip=f'{h["name"]} — {fmt(h["s"])}'))

countries = [c for c in COUNTRY_ORDER if any(h["country"] == c for h in holidays)]
today_idx = day_idx(date.today()) if WINDOW[0] <= date.today() <= WINDOW[1] else None

PAYLOAD = json.dumps(dict(
    items=items, ph=ph_marks, countries=countries,
    breaks={c: [[i["s"], i["e"]] for i in items if i["kind"] == "b" and i.get("ctry") == c]
            for c in countries},
    total=TOTAL_DAYS, today=today_idx,
), ensure_ascii=False)

legend_html = "".join(
    f'<span class="lg" style="background:{SQUASH_COLORS[l][0]};color:{SQUASH_COLORS[l][1]}">{l}</span>'
    for l in ["World Championships", "Asian Championship", "Tour Finals", "Diamond",
              "Platinum", "Gold", "Silver", "Bronze", "Copper", "Challenger",
              "National/Regional", "Estimated"])
legend_html += "".join(
    f'<span class="lg" style="background:{HOLIDAY_COLORS[c]};color:#000">{c} breaks</span>'
    for c in countries)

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
  .controls input[type=text], .controls select { padding:6px 8px; border:1px solid var(--border);
              border-radius:6px; font-size:13px; font-family:inherit; }
  .controls input[type=text] { width:180px; }
  .zoombtn { padding:5px 10px; border:1px solid var(--border); border-radius:6px; background:#fff;
             cursor:pointer; font-size:12px; font-family:inherit; }
  .zoombtn:hover { border-color:var(--blue); color:var(--navy); }
  .zoombtn.on { background:var(--navy); color:#fff; border-color:var(--navy); }
  .tg { display:inline-flex; gap:5px; align-items:center; padding:3px 9px; border:1px solid var(--border);
        border-radius:999px; cursor:pointer; font-size:12px; background:#fff; user-select:none; }
  .tg input { accent-color:var(--blue); }
  .ctl-sep { width:1px; height:22px; background:var(--border); }
  .legend { display:flex; flex-wrap:wrap; gap:6px; padding:10px 24px 0; align-items:center; }
  .lg { padding:2px 8px; border-radius:4px; font-size:11px; border:1px solid rgba(0,0,0,.12); font-weight:600; }
  .chart-wrap { margin:12px 24px 32px; background:#fff; border-radius:8px; box-shadow:0 2px 8px rgba(0,0,0,.12);
                overflow:auto; max-height:calc(100vh - 235px); }
  .canvas { position:relative; min-width:1200px; }
  .grow { display:flex; border-bottom:1px solid #EDF1F7; }
  .grow:hover { background:#F4F8FD; }
  .glabel { flex:0 0 320px; padding:3px 8px; position:sticky; left:0; background:#fff; z-index:3;
            border-right:1px solid var(--border); overflow:hidden; }
  .grow:hover .glabel { background:#F4F8FD; }
  .gname { font-size:11.5px; font-weight:600; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .gsub { font-size:10px; color:var(--muted); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .chip { display:inline-block; padding:0 6px; border-radius:3px; font-size:9.5px; font-weight:700;
          border:1px solid rgba(0,0,0,.15); margin-right:5px; }
  .gtrack { flex:1; position:relative; height:24px; }
  .bar { position:absolute; top:4px; height:16px; border-radius:3px; font-size:10px; line-height:16px;
         padding:0 4px; white-space:nowrap; overflow:hidden; border:1px solid rgba(0,0,0,.18); cursor:default; }
  .bar.overlap { outline:2.5px solid #16a34a; box-shadow:0 0 6px #16a34a88; z-index:2; }
  .ph { position:absolute; top:7px; width:10px; height:10px; transform:rotate(45deg);
        border:1px solid rgba(0,0,0,.35); cursor:default; }
  .phrow .gname { font-weight:400; font-style:italic; color:var(--muted); }
  .strip-hdr { padding:6px 10px; background:#EAF0F8; font-weight:700; font-size:12px; color:var(--navy);
               border-bottom:1px solid var(--border); position:sticky; left:0; z-index:4; }
  .mhdr { display:flex; position:sticky; top:0; z-index:5; background:#fff; border-bottom:2px solid var(--navy); }
  .mh-spacer { flex:0 0 320px; position:sticky; left:0; background:#fff; z-index:6; border-right:1px solid var(--border); }
  .mtrack { flex:1; position:relative; height:22px; }
  .mh { position:absolute; top:0; height:22px; font-size:10.5px; color:var(--muted); padding:4px 0 0 4px;
        border-left:1px solid #D5DDE8; white-space:nowrap; }
  .mh.yr { font-weight:700; color:var(--navy); border-left-color:var(--navy); }
  .dh { position:absolute; top:14px; height:8px; font-size:8.5px; color:#9aa7b8; padding:0 0 0 2px;
        border-left:1px solid #EDF1F7; white-space:nowrap; }
  .gl { position:absolute; top:0; bottom:0; width:1px; background:#EDF1F7; z-index:0; pointer-events:none; }
  .gl.yl { background:#B9C6D8; }
  .gl.dl { background:#F7F9FC; }
  .today { position:absolute; top:0; bottom:0; width:0; border-left:2px solid #DC2626; z-index:2; pointer-events:none; }
  .today-lbl { position:absolute; top:2px; left:4px; background:#DC2626; color:#fff; font-size:9.5px;
               padding:1px 6px; border-radius:3px; white-space:nowrap; }
  .hidden { display:none !important; }
  #ovlCount { font-size:12px; color:#166534; font-weight:600; }
  #rowCount { font-size:12px; color:var(--muted); }
</style>
</head>
<body>
<div class="site-header">
  <h1>Holiday &amp; Squash Timeline — Gantt view</h1>
  <p>One merged timeline: junior &amp; PSA events interleaved with school breaks, sorted by date. Zoom into months for detail.
     &nbsp;·&nbsp; Generated: __GENERATED__ &nbsp;·&nbsp; <a href="index.html">← Dashboard (table view)</a></p>
</div>
<div class="controls">
  <button class="zoombtn" data-zoom="full">Full 2026–27</button>
  <button class="zoombtn" data-zoom="2026">2026</button>
  <button class="zoombtn" data-zoom="2027">2027</button>
  <button class="zoombtn" data-pan="-1">◀</button>
  <button class="zoombtn" data-pan="1">▶</button>
  <select id="fromM" title="From month"></select>
  <select id="toM" title="To month"></select>
  <span class="ctl-sep"></span>
  <input type="text" id="q" placeholder="Search…">
  <label class="tg"><input type="checkbox" id="tglJunior" checked> Junior (__NJ__)</label>
  <label class="tg"><input type="checkbox" id="tglPsa" checked> PSA pro (__NP__)</label>
  <label class="tg"><input type="checkbox" id="tglBreaks" checked> School breaks</label>
  <label class="tg"><input type="checkbox" id="tglPh" checked> Public holidays strip</label>
  __COUNTRY_TOGGLES__
  <span class="ctl-sep"></span>
  <select id="ovl" title="Highlight events overlapping this country's school breaks">__OVL_OPTIONS__</select>
  <span id="ovlCount"></span>
  <span id="rowCount" style="margin-left:auto"></span>
</div>
<div class="legend">__LEGEND__</div>
<div class="chart-wrap"><div class="canvas" id="canvas">
  <div class="mhdr"><div class="mh-spacer"></div><div class="mtrack" id="mtrack"></div></div>
  <div id="body" style="position:relative"></div>
</div></div>
<script>
const D = __DATA_JS__;
const MN = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const KIND_ON = {j:true, p:true, b:true};
let vs = 0, ve = D.total - 1;              // current view window (day indices)
let activeCtry = new Set(D.countries);

const body = document.getElementById('body');
const mtrack = document.getElementById('mtrack');
const esc = s => s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const P = d => (d - vs) / (ve - vs + 1) * 100;

// month list of the full window: [{y, m, off}] — off = day-index of the 1st
const MONTH_LIST = [];
(function() {
  const y0 = 2026;                          // window always starts Jan 2026
  let d = new Date(y0, 0, 1);
  const end = new Date(y0 + 2, 0, 1);
  while (d < end) {
    MONTH_LIST.push({y: d.getFullYear(), m: d.getMonth(),
                     off: Math.round((d - new Date(y0, 0, 1)) / 86400000)});
    d = new Date(d.getFullYear(), d.getMonth() + 1, 1);
  }
  MONTH_LIST.push({y: end.getFullYear(), m: 0, off: D.total});
})();

function renderHeader() {
  const span = ve - vs + 1;
  let html = '';
  for (let i = 0; i < MONTH_LIST.length - 1; i++) {
    const mo = MONTH_LIST[i], nx = MONTH_LIST[i + 1];
    if (nx.off <= vs || mo.off > ve) continue;
    const a = Math.max(mo.off, vs), b = Math.min(nx.off - 1, ve);
    const yr = (mo.m === 0 || span <= 400) ? ' ’' + String(mo.y).slice(2) : '';
    html += `<div class="mh${mo.m === 0 ? ' yr' : ''}" style="left:${P(a).toFixed(3)}%">${MN[mo.m]}${yr}</div>`;
  }
  if (span <= 62) {                         // day numbers when zoomed in close
    for (let d = vs; d <= ve; d++) {
      const dt = new Date(2026, 0, 1 + d);
      html += `<div class="dh" style="left:${P(d).toFixed(3)}%">${dt.getDate()}</div>`;
    }
  }
  mtrack.innerHTML = html;
  mtrack.style.height = span <= 62 ? '34px' : '22px';
}

function renderGrid() {
  const span = ve - vs + 1;
  let html = '';
  for (let i = 0; i < MONTH_LIST.length - 1; i++) {
    const mo = MONTH_LIST[i];
    if (mo.off < vs || mo.off > ve) continue;
    html += `<div class="gl${mo.m === 0 ? ' yl' : ''}" style="left:${P(mo.off).toFixed(3)}%"></div>`;
  }
  if (span <= 92) {
    for (let d = vs; d <= ve; d++)
      html += `<div class="gl dl" style="left:${P(d).toFixed(3)}%"></div>`;
  }
  if (D.today !== null && vs <= D.today && D.today <= ve)
    html += `<div class="today" style="left:${P(D.today).toFixed(3)}%"><span class="today-lbl">Today</span></div>`;
  return html;
}

function barHTML(it) {
  const l = Math.max(it.s, vs), r = Math.min(it.e, ve);
  const w = (r - l + 1) / (ve - vs + 1) * 100;
  const txt = w >= 4.5 ? esc(it.name) : '';
  const ovl = it.kind !== 'b' && overlapHit(it) ? ' overlap' : '';
  return `<div class="bar${ovl}" data-s="${it.s}" data-e="${it.e}" data-k="${it.kind}" ` +
         `style="left:${P(l).toFixed(3)}%;width:${Math.max(w, 0.35).toFixed(3)}%;` +
         `background:${it.color};color:${it.fg}" title="${esc(it.tip)}">${txt}</div>`;
}

function rowHTML(it) {
  return `<div class="grow"><div class="glabel"><div class="gname">` +
         `<span class="chip" style="background:${it.color};color:${it.fg}">${esc(it.tag)}</span>${esc(it.name)}</div>` +
         `<div class="gsub">${esc(it.sub)}</div></div>` +
         `<div class="gtrack">${barHTML(it)}</div></div>`;
}

function overlapHit(it) {
  const c = ovlSel.value;
  if (!c) return false;
  return (D.breaks[c] || []).some(([bs, be]) => it.s <= be && bs <= it.e);
}

function render() {
  renderHeader();
  let html = renderGrid();
  const q = qBox.value.trim().toLowerCase();

  // public-holiday diamond strip (one row per active country)
  if (phTgl.checked) {
    for (const c of D.countries) {
      if (!activeCtry.has(c)) continue;
      const marks = D.ph.filter(p => p.ctry === c && vs <= p.d && p.d <= ve)
        .map(p => `<div class="ph" style="left:${P(p.d).toFixed(3)}%;background:${p.color}" title="${esc(p.tip)}"></div>`)
        .join('');
      html += `<div class="grow phrow"><div class="glabel"><div class="gname">${esc(c)} — public holidays</div></div>` +
              `<div class="gtrack">${marks}</div></div>`;
    }
    html += `<div class="strip-hdr">Merged timeline — events &amp; school breaks by date</div>`;
  }

  let shown = 0, total = 0, ovlN = 0;
  for (const it of D.items) {
    if (!KIND_ON[it.kind]) continue;
    if (it.kind === 'b' && !activeCtry.has(it.ctry)) continue;
    if (it.e < vs || it.s > ve) continue;
    if (q && !(it.name + ' ' + it.sub + ' ' + it.tag).toLowerCase().includes(q)) continue;
    total++;
    html += rowHTML(it);
    shown++;
    if (it.kind !== 'b' && overlapHit(it)) ovlN++;
  }
  body.innerHTML = html;
  rowCountEl.textContent = shown + ' rows';
  ovlCount.textContent = ovlSel.value ? ovlN + ' event(s) overlap ' + ovlSel.value + ' school breaks' : '';
  syncZoomControls();
}

// ── Zoom / pan ────────────────────────────────────────────────────────────────
const fromM = document.getElementById('fromM');
const toM = document.getElementById('toM');
for (let i = 0; i < MONTH_LIST.length - 1; i++) {
  const mo = MONTH_LIST[i];
  const lbl = `${MN[mo.m]} ${mo.y}`;
  fromM.add(new Option(lbl, mo.off));
  const last = Math.min(MONTH_LIST[i + 1].off - 1, D.total - 1);
  toM.add(new Option(lbl, last));
}
toM.value = D.total - 1;

function syncZoomControls() {
  fromM.value = vs; toM.value = ve;
  document.querySelectorAll('[data-zoom]').forEach(b => {
    const z = b.dataset.zoom;
    const on = (z === 'full' && vs === 0 && ve === D.total - 1) ||
               (z === '2026' && vs === 0 && ve === 364) ||
               (z === '2027' && vs === 365 && ve === D.total - 1);
    b.classList.toggle('on', on);
  });
}
document.querySelectorAll('[data-zoom]').forEach(b => b.addEventListener('click', () => {
  const z = b.dataset.zoom;
  if (z === 'full') { vs = 0; ve = D.total - 1; }
  if (z === '2026') { vs = 0; ve = 364; }
  if (z === '2027') { vs = 365; ve = D.total - 1; }
  render();
}));
fromM.addEventListener('change', () => { vs = Math.min(+fromM.value, ve); render(); });
toM.addEventListener('change', () => { ve = Math.max(+toM.value, vs); render(); });
document.querySelectorAll('[data-pan]').forEach(b => b.addEventListener('click', () => {
  const span = ve - vs + 1, dir = +b.dataset.pan;
  let ns = vs + dir * span, ne = ve + dir * span;
  if (ns < 0) { ns = 0; ne = span - 1; }
  if (ne > D.total - 1) { ne = D.total - 1; ns = ne - span + 1; }
  vs = ns; ve = ne; render();
}));

// ── Filters ───────────────────────────────────────────────────────────────────
const qBox = document.getElementById('q');
const phTgl = document.getElementById('tglPh');
const ovlSel = document.getElementById('ovl');
const rowCountEl = document.getElementById('rowCount');
const ovlCount = document.getElementById('ovlCount');
qBox.addEventListener('input', render);
document.getElementById('tglJunior').addEventListener('change', e => { KIND_ON.j = e.target.checked; render(); });
document.getElementById('tglPsa').addEventListener('change', e => { KIND_ON.p = e.target.checked; render(); });
document.getElementById('tglBreaks').addEventListener('change', e => { KIND_ON.b = e.target.checked; render(); });
phTgl.addEventListener('change', render);
document.querySelectorAll('[data-ctry]').forEach(cb => cb.addEventListener('change', () => {
  activeCtry = new Set([...document.querySelectorAll('[data-ctry]:checked')].map(c => c.dataset.ctry));
  render();
}));
ovlSel.addEventListener('change', render);

render();
</script>
</body>
</html>
"""

country_toggles = "".join(
    f'<label class="tg" style="border-color:{HOLIDAY_COLORS[c]}">'
    f'<input type="checkbox" data-ctry="{escape(c)}" checked> {escape(c)}</label>'
    for c in countries)
ovl_options = '<option value="">— overlap: off —</option>' + "".join(
    f'<option value="{escape(c)}"{" selected" if c == "Hong Kong" else ""}>{escape(c)} breaks</option>'
    for c in countries)

html = (HTML
        .replace("__GENERATED__", datetime.now().strftime("%d %b %Y %H:%M"))
        .replace("__NJ__", str(len(junior)))
        .replace("__NP__", str(len(psa)))
        .replace("__COUNTRY_TOGGLES__", country_toggles)
        .replace("__LEGEND__", legend_html)
        .replace("__OVL_OPTIONS__", ovl_options)
        .replace("__DATA_JS__", PAYLOAD))

OUT.write_text(html, encoding="utf-8")
print(f"Written: {OUT}")
print(f"  Timeline rows: {len(items)} (junior {len(junior)} · PSA {len(psa)} · breaks {sum(1 for i in items if i['kind'] == 'b')})")
print(f"  Public holiday markers: {len(ph_marks)} · Window: {fmt(WINDOW[0])} → {fmt(WINDOW[1])}")
