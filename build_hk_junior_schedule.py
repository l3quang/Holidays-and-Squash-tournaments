"""Builds Aaron & Angelina's projected schedule for the Hong Kong Junior Squash Championships 2026 (tournament id 391)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "HK Junior Champs 2026"

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
SUBHEADER_FONT = Font(bold=True)
TBC_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

title = "Hong Kong Junior Squash Championships 2026 - Projected Schedule (assuming all wins)"
ws.merge_cells("A1:F1")
ws["A1"] = title
ws["A1"].font = Font(bold=True, size=14)

subtitle = "Organized by Squash Association of Hong Kong, China | Venues: Cornwall Street Squash & Table Tennis Centre (31 Oct, 1 Nov, 7-8 Nov 2026) and Hong Kong Squash Centre (14-15 Nov 2026)"
ws.merge_cells("A2:F2")
ws["A2"] = subtitle
ws["A2"].font = Font(italic=True, size=9, color="555555")

headers = ["Player", "Division", "Seed", "Round", "Opponent", "Date / Time / Court"]
header_row = 4
for col, h in enumerate(headers, start=1):
    c = ws.cell(row=header_row, column=col, value=h)
    c.fill = HEADER_FILL
    c.font = HEADER_FONT
    c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")

rows = [
    # Aaron Quang Le - Boys U13
    ("Le Aaron Quang", "Boys Under 13", "17/32", "Round 1", "BYE (automatic advance)", "No match"),
    ("Le Aaron Quang", "Boys Under 13", "17/32", "Round 2", "Liu Lovin", "2026-10-31 / 15:30 / Crt 15 (CSPSC)"),
    ("Le Aaron Quang", "Boys Under 13", "17/32", "Round 3", "TBC (likely Cheng Hei Yu [5/8] if seeds hold)", "2026-11-01 / 09:30 / Crt 16 (CSPSC)"),
    ("Le Aaron Quang", "Boys Under 13", "17/32", "Round 4 (Top 16) onward", "TBC - not yet scheduled on draw page", "Expected 7-8 Nov and/or 14-15 Nov 2026"),
    # Angelina Elizabeth Le - Girls U13
    ("Le Angelina Elizabeth", "Girls Under 13", "9/16", "Round 1", "BYE (automatic advance)", "No match"),
    ("Le Angelina Elizabeth", "Girls Under 13", "9/16", "Round 2", "Winner of Wei Ariel vs Pun Zhe Qiao Kimi", "2026-11-07 / 10:00 / Crt 4 (CSPSC)"),
    ("Le Angelina Elizabeth", "Girls Under 13", "9/16", "Round 3 (Top 16) onward", "TBC - not yet scheduled on draw page", "Expected 14-15 Nov 2026"),
]

r = header_row + 1
for row_data in rows:
    for col, val in enumerate(row_data, start=1):
        c = ws.cell(row=r, column=col, value=val)
        c.border = BORDER
        c.alignment = Alignment(vertical="center", wrap_text=True)
        if "TBC" in str(val):
            c.fill = TBC_FILL
    # bold the player/division cells at the start of each player's block
    r += 1

# Light shading to separate the two players' blocks
for row_idx in range(header_row + 1, header_row + 5):
    ws.cell(row=row_idx, column=1).font = Font(bold=(row_idx == header_row + 1))
for row_idx in range(header_row + 5, header_row + 8):
    ws.cell(row=row_idx, column=1).font = Font(bold=(row_idx == header_row + 5))

# Merge player name + division columns per block for readability
ws.merge_cells(start_row=header_row+1, start_column=1, end_row=header_row+4, end_column=1)
ws.merge_cells(start_row=header_row+1, start_column=2, end_row=header_row+4, end_column=2)
ws.merge_cells(start_row=header_row+1, start_column=3, end_row=header_row+4, end_column=3)
ws.merge_cells(start_row=header_row+5, start_column=1, end_row=header_row+7, end_column=1)
ws.merge_cells(start_row=header_row+5, start_column=2, end_row=header_row+7, end_column=2)
ws.merge_cells(start_row=header_row+5, start_column=3, end_row=header_row+7, end_column=3)

for row_idx in [header_row+1, header_row+5]:
    for col in range(1, 4):
        ws.cell(row=row_idx, column=col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Column widths
widths = [22, 16, 8, 24, 42, 36]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

ws.row_dimensions[1].height = 20
ws.row_dimensions[2].height = 30

# Notes section
note_row = header_row + 9
ws.cell(row=note_row, column=1, value="Notes:").font = Font(bold=True)
notes = [
    "- Both players received a Round 1 bye as seeded entrants (automatic advance, no match played).",
    "- Round 2 opponents/times are confirmed on the published draw as of 27 Oct 2026; later rounds are TBC pending earlier results.",
    "- Source: hksquash.org.hk, Draws tab, tournament id 391 (Boys/Girls Under 13, Main Draw).",
]
for i, n in enumerate(notes, start=1):
    ws.cell(row=note_row + i, column=1, value=n).font = Font(italic=True, size=9, color="555555")
    ws.merge_cells(start_row=note_row+i, start_column=1, end_row=note_row+i, end_column=6)

ws.freeze_panes = "A5"

out_path = "D:/Work/claude/QL/holiday/Holidays and Squash tournaments/HK_Junior_Championships_2026_Schedule.xlsx"
wb.save(out_path)
print("Saved:", out_path)
