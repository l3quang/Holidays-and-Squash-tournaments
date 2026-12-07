"""
Adds / replaces 'PSA Events' tab in the holiday spreadsheet.
Professional (PSA Squash Tour) events — World Tour + Challenger Tour.
Data fetched live from the official PSA calendar:
  https://www.psasquashtour.com/tournaments/?season=2025-2026
  https://www.psasquashtour.com/tournaments/?season=2026-2027
Covers calendar 2026 & 2027 (Aug 2027+ is published with the 2027/28 season page).
"""

import re
import tempfile
import urllib.request
from datetime import date, datetime
from pathlib import Path

from bs4 import BeautifulSoup

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = Path(r"D:\Work\claude\QL\holiday\Holidays and Squash tournaments")
PATH = BASE / "Holiday_Calendar_2026_2027.xlsx"
SEASONS = ["2025-2026", "2026-2027"]
WINDOW = (date(2026, 1, 1), date(2027, 12, 31))
KEEP_SORTS = {"psa-world-tour": "World Tour", "psa-challenger-tour": "Challenger Tour"}

# ── Palette (matches Squash Junior Events tab) ───────────────────────────────
HDR  = PatternFill("solid", fgColor="1F4E79")
SUB  = PatternFill("solid", fgColor="2E75B6")
TH   = Side(style="thin", color="BFBFBF")
BRD  = Border(left=TH, right=TH, top=TH, bottom=TH)
CTR  = Alignment(horizontal="center", vertical="center", wrap_text=True)
LFT  = Alignment(horizontal="left",   vertical="center", wrap_text=True)
WHT  = Font(color="FFFFFF", bold=True, name="Calibri", size=10)

LEVEL_FILLS = {
    "World Championships":    PatternFill("solid", fgColor="7B3F9E"),   # deep purple
    "Tour Finals":            PatternFill("solid", fgColor="FFC000"),   # vivid amber
    "Championship Qualifier": PatternFill("solid", fgColor="C9B3E0"),   # light purple
    "Diamond":                PatternFill("solid", fgColor="B4C7E7"),   # steel blue
    "Platinum":               PatternFill("solid", fgColor="FCE4D6"),   # orange
    "Gold":                   PatternFill("solid", fgColor="FFF2CC"),   # yellow
    "Silver":                 PatternFill("solid", fgColor="E2EFDA"),   # green
    "Bronze":                 PatternFill("solid", fgColor="D6E4F7"),   # light blue
    "Copper":                 PatternFill("solid", fgColor="F8CBAD"),   # copper
    "Challenger":             PatternFill("solid", fgColor="F2F2F2"),   # grey
}
WHITE_TEXT_LEVELS = {"World Championships"}
LEVEL_RANK = ["World Championships", "Tour Finals", "Championship Qualifier", "Diamond",
              "Platinum", "Gold", "Silver", "Bronze", "Copper", "Challenger"]

MONTHS = {"JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
          "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12}

COUNTRY_CODES = {
    "ARG": "Argentina", "AUS": "Australia", "AUT": "Austria", "BAN": "Bangladesh",
    "BAR": "Barbados", "BEL": "Belgium", "BER": "Bermuda", "BOL": "Bolivia",
    "BOT": "Botswana", "BRA": "Brazil", "BUL": "Bulgaria", "CAN": "Canada",
    "CAY": "Cayman Islands", "CHI": "Chile", "CHN": "China", "CIV": "Ivory Coast",
    "CMR": "Cameroon", "COL": "Colombia", "CRC": "Costa Rica", "CRO": "Croatia",
    "CYP": "Cyprus", "CZE": "Czech Republic", "DEN": "Denmark", "ECU": "Ecuador",
    "EGY": "Egypt", "ENG": "England", "ESA": "El Salvador", "ESP": "Spain",
    "EST": "Estonia", "FIJ": "Fiji", "FIN": "Finland", "FRA": "France",
    "GEO": "Georgia", "GER": "Germany", "GIB": "Gibraltar", "GRE": "Greece",
    "GUA": "Guatemala",
    "GUY": "Guyana", "HKG": "Hong Kong", "HUN": "Hungary", "INA": "Indonesia",
    "IND": "India", "IRL": "Ireland", "ISL": "Iceland", "ISR": "Israel",
    "ITA": "Italy", "IVB": "British Virgin Islands", "JAM": "Jamaica", "JOR": "Jordan",
    "JPN": "Japan", "KAZ": "Kazakhstan", "KEN": "Kenya", "KOR": "South Korea",
    "KSA": "Saudi Arabia", "KUW": "Kuwait",
    "LAT": "Latvia", "LIE": "Liechtenstein", "LTU": "Lithuania", "LUX": "Luxembourg",
    "MAC": "Macau", "MAS": "Malaysia", "MEX": "Mexico", "MLT": "Malta",
    "MON": "Monaco", "MRI": "Mauritius", "NAM": "Namibia", "NCL": "New Caledonia",
    "NED": "Netherlands", "NGR": "Nigeria", "NIG": "Niger", "NOR": "Norway",
    "NZL": "New Zealand", "PAK": "Pakistan", "PAN": "Panama", "PAR": "Paraguay",
    "PER": "Peru", "PHI": "Philippines", "PNG": "Papua New Guinea", "POL": "Poland",
    "POR": "Portugal", "QAT": "Qatar", "ROU": "Romania", "RSA": "South Africa",
    "SAM": "Samoa", "SCO": "Scotland", "SGP": "Singapore", "SIN": "Singapore",
    "SLO": "Slovenia", "SRB": "Serbia",
    "SRI": "Sri Lanka", "SUI": "Switzerland", "SWE": "Sweden", "TAH": "Tahiti",
    "THA": "Thailand", "TON": "Tonga", "TPE": "Taiwan", "TTO": "Trinidad & Tobago",
    "TUR": "Turkiye", "UAE": "UAE", "UGA": "Uganda", "UKR": "Ukraine",
    "URU": "Uruguay", "USA": "United States", "UZB": "Uzbekistan", "VAN": "Vanuatu",
    "VEN": "Venezuela", "VIE": "Vietnam", "WAL": "Wales", "ZAM": "Zambia",
    "ZIM": "Zimbabwe",
}

def ds(d): return d.strftime("%d %b %Y").lstrip("0")
def wd(d): return d.strftime("%a")

# ── Fetch ─────────────────────────────────────────────────────────────────────
def fetch_season(season):
    url = f"https://www.psasquashtour.com/tournaments/?season={season}"
    cache = Path(tempfile.gettempdir()) / f"psa_tournaments_{season}.html"
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            html = r.read().decode("utf-8", errors="ignore")
        cache.write_text(html, encoding="utf-8")
        print(f"  Fetched season {season}: {len(html):,} bytes")
        return html
    except Exception as ex:
        if cache.exists():
            print(f"  ! Fetch failed ({ex}) — using cached {cache.name}")
            return cache.read_text(encoding="utf-8", errors="ignore")
        raise

# ── Parse ─────────────────────────────────────────────────────────────────────
def parse_md(text):
    """'AUG 03' -> (8, 3)"""
    m = re.match(r"([A-Z]{3})\s+(\d{1,2})", text.strip())
    return MONTHS[m.group(1)], int(m.group(2))

def infer_start_year(month, season):
    """Season page Y1-Y2 runs Aug(Y1)..Jul(Y2); rows carry no year, only 'AUG 03'."""
    y1 = int(season[:4])
    return y1 if month >= 8 else y1 + 1

def cell_text(td):
    img = td.find("img")
    if img:
        return (img.get("title") or img.get("alt") or "").strip()
    return re.sub(r"\s+", " ", td.get_text()).strip()

def parse_rows(html, season):
    soup = BeautifulSoup(html, "html.parser")
    out = []
    for tr in soup.find_all("tr", class_="tour-row"):
        sort = tr.get("data-sort", "")
        if sort not in KEEP_SORTS:
            continue
        name_td = tr.find("td", class_="name-cell")
        dates = tr.find_all("div", class_="tours-page-date")
        if not name_td or not name_td.find("a") or len(dates) < 2:
            continue
        a = name_td.find("a")
        name = re.sub(r"\s+", " ", a.get_text()).strip()
        href = a.get("href", "")
        slug = href.rstrip("/").rsplit("/", 1)[-1]
        sm, sd = parse_md(dates[0].get_text())
        em, ed = parse_md(dates[-1].get_text())
        y = infer_start_year(sm, season)
        start = date(y, sm, sd)
        end = date(y + (1 if em < sm else 0), em, ed)
        loc_td = tr.find("td", class_="location-cell")
        loc = re.sub(r"\s+", " ", loc_td.get_text()).strip() if loc_td else ""
        spec = [cell_text(td) for td in
                tr.find_all("td", class_=["draw-cell", "prize-cell", "level-cell"])]
        spec = (spec + ["-"] * 6)[:6]          # M draw, M prize, M level, W draw, W prize, W level
        spec = ["" if s == "-" else s for s in spec]
        out.append(dict(
            name=name, slug=slug, href=href, start=start, end=end, loc=loc,
            tour=KEEP_SORTS[sort],
            status="Completed" if tr.get("data-status") == "completed" else "Scheduled",
            m_draw=spec[0], m_prize=spec[1], m_level=spec[2],
            w_draw=spec[3], w_prize=spec[4], w_level=spec[5],
        ))
    return out

def norm_level(level, tour):
    if not level:
        return ""
    if tour == "Challenger Tour":
        return f"Challenger {level}"
    return level

def split_country(loc):
    """'Chicago, IL, USA' -> ('Chicago, IL', 'United States'); 'Hong Kong' -> ('Hong Kong', 'Hong Kong')"""
    parts = [p.strip() for p in loc.split(",") if p.strip()]
    if not parts:
        return "", ""
    if parts[0] in ("Hong Kong", "Macau"):          # PSA tags HK events with CHN
        venue = ", ".join(p for p in parts[:-1] if not re.fullmatch(r"[A-Z]{2,3}", p)) or parts[0]
        return venue, parts[0]
    last = parts[-1]
    if re.fullmatch(r"[A-Z]{2,3}", last):
        return ", ".join(parts[:-1]), COUNTRY_CODES.get(last, last)
    if len(parts) == 1:
        return loc, loc
    return ", ".join(parts[:-1]), last

def merge_events(events):
    """Same event can appear twice (separate mens / womens rows) — merge by slug+dates."""
    merged = {}
    for e in events:
        key = (e["slug"], e["start"], e["end"])
        if key not in merged:
            merged[key] = e
            continue
        m = merged[key]
        for f in ("m_draw", "m_prize", "m_level", "w_draw", "w_prize", "w_level"):
            if not m[f] and e[f]:
                m[f] = e[f]
        if m["status"] == "Completed" and e["status"] == "Scheduled":
            m["status"] = "Scheduled"
    return list(merged.values())

# ── Load ──────────────────────────────────────────────────────────────────────
all_events = []
for season in SEASONS:
    rows = parse_rows(fetch_season(season), season)
    kept = [e for e in rows if WINDOW[0] <= e["start"] <= WINDOW[1]]
    print(f"    season {season}: {len(rows)} PSA rows, {len(kept)} within 2026-2027 window")
    all_events.extend(kept)

events = sorted(merge_events(all_events), key=lambda e: (e["start"], e["name"]))
print(f"  Total after merge/dedupe: {len(events)} events")
bad = [e["name"] for e in events if e["end"] < e["start"]]
unmapped = sorted({split_country(e["loc"])[1] for e in events
                   if re.fullmatch(r"[A-Z]{2,3}", split_country(e["loc"])[1])})
if bad:
    print(f"  ! end before start: {bad}")
if unmapped:
    print(f"  ! unmapped country codes: {unmapped}")

# ── Build / replace sheet ─────────────────────────────────────────────────────
COLS = ["Start Date", "End Date", "Day", "Tournament / Event", "Tour",
        "Level (M)", "Level (W)", "Prize Money (M / W)", "Status",
        "Venue", "Country", "Notes / Source"]
WIDTHS = [13, 13, 6, 46, 17, 15, 15, 24, 12, 32, 15, 60]

def hdr_cell(ws, row, col, text, fill=HDR):
    c = ws.cell(row=row, column=col, value=text)
    c.fill = fill; c.font = WHT; c.alignment = CTR; c.border = BRD

def body_cell(ws, row, col, value, fill, font, align=LFT):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill; c.font = font; c.alignment = align; c.border = BRD
    return c

wb = openpyxl.load_workbook(PATH)
if "PSA Events" in wb.sheetnames:
    del wb["PSA Events"]

ws = wb.create_sheet("PSA Events")
ws.freeze_panes = "A3"

for i, w in enumerate(WIDTHS, 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.row_dimensions[1].height = 22
ws.row_dimensions[2].height = 30

fetched_on = ds(datetime.now().date())
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLS))
t = ws.cell(row=1, column=1,
            value=(f"PSA Squash Tour — Professional Events 2026 & 2027  |  "
                   f"World Tour + Challenger Tour (WSF Satellite & national federation events excluded)  |  "
                   f"Source: psasquashtour.com official calendar, fetched {fetched_on}"))
t.fill = HDR
t.font = Font(color="FFFFFF", bold=True, name="Calibri", size=11)
t.alignment = CTR

for i, label in enumerate(COLS, 1):
    hdr_cell(ws, 2, i, label, fill=SUB)

def top_level(e):
    lvls = [norm_level(e["m_level"], e["tour"]), norm_level(e["w_level"], e["tour"])]
    lvls = [l for l in lvls if l]
    if not lvls:
        return "Challenger"
    def key(l):
        base = "Challenger" if l.startswith("Challenger") else l
        return LEVEL_RANK.index(base) if base in LEVEL_RANK else len(LEVEL_RANK)
    best = min(lvls, key=key)
    return "Challenger" if best.startswith("Challenger") else best

for row_i, e in enumerate(events, start=3):
    lvl_m = norm_level(e["m_level"], e["tour"])
    lvl_w = norm_level(e["w_level"], e["tour"])
    top = top_level(e)
    fill = LEVEL_FILLS[top]
    font = Font(color="FFFFFF", name="Calibri", size=10) if top in WHITE_TEXT_LEVELS \
        else Font(name="Calibri", size=10)
    venue, country = split_country(e["loc"])
    prize = f"{e['m_prize'] or '-'} / {e['w_prize'] or '-'}"
    draws = []
    if e["m_draw"]:
        draws.append(f"M {e['m_draw']}")
    if e["w_draw"]:
        draws.append(f"W {e['w_draw']}")
    short_url = f"psasquashtour.com/tournament/{e['slug']}"
    notes = (f"Draws: {' / '.join(draws)} · " if draws else "") + short_url
    vals = {
        "Start Date":          ds(e["start"]),
        "End Date":            ds(e["end"]) if e["end"] != e["start"] else "",
        "Day":                 wd(e["start"]),
        "Tournament / Event":  e["name"],
        "Tour":                e["tour"],
        "Level (M)":           lvl_m,
        "Level (W)":           lvl_w,
        "Prize Money (M / W)": prize,
        "Status":              e["status"],
        "Venue":               venue,
        "Country":             country,
        "Notes / Source":      notes,
    }
    for col_i, col in enumerate(COLS, 1):
        align = CTR if col in ("Start Date", "End Date", "Day", "Status") else LFT
        c = body_cell(ws, row_i, col_i, vals[col], fill, font, align)
        if col == "Notes / Source" and e["href"]:
            c.hyperlink = e["href"]

last_col = get_column_letter(len(COLS))
last_row = 2 + len(events)
ws.auto_filter.ref = f"A2:{last_col}{last_row}"

# Legend
leg_row = last_row + 2
ws.merge_cells(start_row=leg_row, start_column=1, end_row=leg_row, end_column=len(COLS))
c = ws.cell(row=leg_row, column=1,
            value="COLOUR KEY — PSA tiers: World Championships > Diamond > Platinum > Gold > Silver > Bronze > Copper > Challenger")
c.fill = SUB; c.font = WHT; c.alignment = CTR

legend_items = [
    ("World Championships",    "PSA world title event (M&W draws) — the pinnacle of the professional tour"),
    ("Tour Finals",            "PSA World Tour Finals — season-ending event for the tour's top players"),
    ("Championship Qualifier", "Qualifying event feeding into the PSA World Championships"),
    ("Diamond",                "PSA World Tour Diamond — highest tour tier"),
    ("Platinum",               "PSA World Tour Platinum (e.g. Hong Kong Open, US Open, Tournament of Champions, Qatar Classic)"),
    ("Gold",                   "PSA World Tour Gold"),
    ("Silver",                 "PSA World Tour Silver (e.g. HKFC Open)"),
    ("Bronze",                 "PSA World Tour Bronze"),
    ("Copper",                 "PSA World Tour Copper — entry World Tour tier"),
    ("Challenger",             "PSA Challenger Tour — number = prize pool tier (e.g. Challenger 15 ~ US$15k)"),
]
for i, (level, desc) in enumerate(legend_items, start=leg_row + 1):
    fill = LEVEL_FILLS[level]
    fn = Font(color="FFFFFF", name="Calibri", size=10) if level in WHITE_TEXT_LEVELS \
        else Font(name="Calibri", size=10)
    c1 = ws.cell(row=i, column=1, value=level)
    c2 = ws.cell(row=i, column=2, value=desc)
    ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=len(COLS))
    for cc in (c1, c2):
        cc.fill = fill; cc.font = fn; cc.alignment = LFT; cc.border = BRD

note_row = leg_row + len(legend_items) + 1
ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=len(COLS))
c = ws.cell(row=note_row, column=1,
            value=("Notes: WSF Satellite Tour and national/regional federation events are not PSA tour events and are excluded. "
                   "Events after Jul 2027 appear once PSA publishes the 2027/28 season calendar. "
                   "The PSA site shows month/day only; the year is inferred from the season page (Aug-Dec = season year 1, Jan-Jul = year 2). "
                   "Status 'Completed' = event already played as of fetch date; 'Scheduled' = upcoming."))
c.font = Font(italic=True, name="Calibri", size=9, color="595959")
c.alignment = LFT

wb.save(PATH)
print(f"Saved: {PATH}")
print(f"  PSA Events: {len(events)} events")
by_tour, by_level = {}, {}
for e in events:
    by_tour[e["tour"]] = by_tour.get(e["tour"], 0) + 1
    lv = top_level(e)
    by_level[lv] = by_level.get(lv, 0) + 1
for k in ["World Tour", "Challenger Tour"]:
    if k in by_tour:
        print(f"    {k}: {by_tour[k]}")
for lv in LEVEL_RANK:
    if lv in by_level:
        print(f"    {lv}: {by_level[lv]}")
