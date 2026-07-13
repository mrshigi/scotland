"""Generate the Edinburgh day-trip spreadsheet with clickable hyperlinks."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Edinburgh_Day_Trip.xlsx")

# ---- shared styles ----
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=12)
TITLE_FONT = Font(bold=True, color="1F3A5F", size=16)
SUB_FONT = Font(italic=True, color="555555", size=10)
LINK_FONT = Font(color="0563C1", underline="single")
WRAP = Alignment(vertical="top", wrap_text=True)
CENTER = Alignment(vertical="center", horizontal="center", wrap_text=True)
thin = Side(style="thin", color="D0D5DD")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
STRIPE = PatternFill("solid", fgColor="F2F6FB")


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def add_link(cell, url, text):
    if url:
        cell.value = text or url
        cell.hyperlink = url
        cell.font = LINK_FONT
    else:
        cell.value = ""


def finish_rows(ws, first_data_row, last_row, ncols):
    for r in range(first_data_row, last_row + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = WRAP
            cell.border = BORDER
        if (r - first_data_row) % 2 == 1:
            for c in range(1, ncols + 1):
                if ws.cell(row=r, column=c).fill.fgColor.rgb in (None, "00000000"):
                    ws.cell(row=r, column=c).fill = STRIPE


wb = Workbook()

# =======================================================================
# Sheet 1: Trains
# =======================================================================
ws = wb.active
ws.title = "Trains"
ws.sheet_view.showGridLines = False
ws["A1"] = "Newcastle  <->  Edinburgh   |   Tue 14 July 2026"
ws["A1"].font = TITLE_FONT
ws.merge_cells("A1:F1")
ws["A2"] = "Journey ~1h25-1h30. Both stations city-centre. BOOK TONIGHT - trip is tomorrow."
ws["A2"].font = SUB_FONT
ws.merge_cells("A2:F2")

headers = ["Leg", "Depart", "Arrive", "Operator", "Notes", "Link"]
for i, h in enumerate(headers, 1):
    ws.cell(row=4, column=i, value=h)
style_header(ws, 4, len(headers))

trains = [
    ["Outbound", "08:30  Newcastle Central", "10:00  Edinburgh Waverley", "LNER",
     "~1h30. Or take 08:00 -> 09:30 for more time in the city.",
     ("https://www.lner.co.uk/travel-information/live-train-times/depart/ncl/edb/", "Live times ->")],
    ["Return", "18:48  Edinburgh Waverley", "20:12  Newcastle Central", "LNER",
     "Back in Newcastle ~8:15pm. Next option: 19:00 -> 20:30.",
     ("https://www.lner.co.uk/travel-information/live-train-times/depart/edb/ncl/", "Live times ->")],
    ["BUY TICKETS", "", "", "LNER", "Book all 7 together. Ask for GroupSave (3-9 people, up to ~34% off Off-Peak). Compare vs 7x Advance singles.",
     ("https://www.lner.co.uk/routes/newcastle-to-edinburgh-trains/", "Book on LNER ->")],
    ["Alt operator", "", "", "Lumo", "Often cheaper - compare fares before you buy.",
     ("https://www.lumo.co.uk/", "Book on Lumo ->")],
]
r = 5
for row in trains:
    ws.cell(row=r, column=1, value=row[0]).font = Font(bold=True)
    ws.cell(row=r, column=2, value=row[1])
    ws.cell(row=r, column=3, value=row[2])
    ws.cell(row=r, column=4, value=row[3])
    ws.cell(row=r, column=5, value=row[4])
    add_link(ws.cell(row=r, column=6), row[5][0], row[5][1])
    r += 1
finish_rows(ws, 5, r - 1, len(headers))
widths = [16, 26, 26, 12, 46, 20]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[chr(64 + i)].width = w

# =======================================================================
# Sheet 2: Itinerary
# =======================================================================
ws2 = wb.create_sheet("Itinerary")
ws2.sheet_view.showGridLines = False
ws2["A1"] = "Edinburgh - Hour by Hour"
ws2["A1"].font = TITLE_FONT
ws2.merge_cells("A1:E1")
ws2["A2"] = "PRE-BOOK tonight: Edinburgh Castle (~10:30 slot) + The Real Mary King's Close (~14:45). Group of 7 = everything takes 20% longer, drop Calton Hill first if behind."
ws2["A2"].font = SUB_FONT
ws2.merge_cells("A2:E2")

headers2 = ["Time", "Activity", "Details", "Cost pp", "Link"]
for i, h in enumerate(headers2, 1):
    ws2.cell(row=4, column=i, value=h)
style_header(ws2, 4, len(headers2))

itin = [
    ["10:00", "Arrive Edinburgh Waverley", "Regroup, quick coffee, walk up to the Royal Mile toward the Castle (~10-15 min uphill).", "", None],
    ["10:30-12:15", "Edinburgh Castle", "Crown Jewels, Stone of Destiny, St Margaret's Chapel, ramparts views. PRE-BOOK a ~10:30 entry slot.", "~£19.50",
     ("https://www.edinburghcastle.scot/", "Book Castle ->")],
    ["12:15-12:45", "Victoria St & Grassmarket", "Down the Royal Mile, cut through colourful Victoria Street (Diagon Alley vibes) into the Grassmarket.", "Free",
     ("https://www.google.com/maps/search/?api=1&query=Victoria+Street+Edinburgh", "Map ->")],
    ["12:45-14:00", "Lunch in the Grassmarket", "Big pubs handle a group of 7 well. See the Food tab for picks.", "£",
     ("https://www.google.com/maps/search/?api=1&query=Grassmarket+Edinburgh", "Map ->")],
    ["14:00-14:40", "Greyfriars Kirkyard", "Greyfriars Bobby statue + the 'Tom Riddle' gravestone. Atmospheric and free.", "Free",
     ("https://www.google.com/maps/search/?api=1&query=Greyfriars+Kirkyard+Edinburgh", "Map ->")],
    ["14:45-15:45", "The Real Mary King's Close", "Guided tour of buried 17th-century streets under the Royal Mile. PRE-BOOK a ~14:45 slot.", "~£23",
     ("https://www.realmarykingsclose.com/", "Book tour ->")],
    ["15:45-16:10", "St Giles' Cathedral", "Free entry. Heart of Midlothian mosaic + Mercat Cross on the way.", "Free",
     ("https://www.google.com/maps/search/?api=1&query=St+Giles+Cathedral+Edinburgh", "Map ->")],
    ["16:10-17:00", "Calton Hill", "Easy 10-min climb, best panorama in the city + the 'unfinished Parthenon'. Prime group photo.", "Free",
     ("https://www.google.com/maps/search/?api=1&query=Calton+Hill+Edinburgh", "Map ->")],
    ["17:00-17:15", "Optional whisky flight", "Scotch Whisky Experience (by castle) or Johnnie Walker Princes St. Book ahead if you want it.", "££",
     ("https://www.scotchwhiskyexperience.co.uk/", "Book ->")],
    ["17:15-18:30", "Dinner (book 5:15pm for 7)", "Early enough to make the train. See the Food tab for picks.", "££", None],
    ["18:35", "Walk to Waverley", "5-10 min downhill from the Old Town.", "", None],
    ["18:48", "Return train to Newcastle", "Arrive Newcastle ~20:12.", "",
     ("https://www.lner.co.uk/travel-information/live-train-times/depart/edb/ncl/", "Return times ->")],
]
r = 5
for row in itin:
    ws2.cell(row=r, column=1, value=row[0]).font = Font(bold=True, color="1F3A5F")
    ws2.cell(row=r, column=2, value=row[1]).font = Font(bold=True)
    ws2.cell(row=r, column=3, value=row[2])
    ws2.cell(row=r, column=4, value=row[3])
    if row[4]:
        add_link(ws2.cell(row=r, column=5), row[4][0], row[4][1])
    r += 1
finish_rows(ws2, 5, r - 1, len(headers2))
note_row = r + 1
ws2.cell(row=note_row, column=1, value="Ambitious swap:").font = Font(bold=True, color="B54708")
ws2.cell(row=note_row, column=2,
         value="Replace Mary King's Close + Calton Hill (2-4pm) with Arthur's Seat - the extinct volcano, ~1.5-2hr round trip, stunning summit views. Wear real shoes.")
ws2.merge_cells(start_row=note_row, start_column=2, end_row=note_row, end_column=5)
ws2.cell(row=note_row, column=2).alignment = WRAP
for i, w in enumerate([13, 26, 52, 9, 18], 1):
    ws2.column_dimensions[chr(64 + i)].width = w

# =======================================================================
# Sheet 3: Food & Booking
# =======================================================================
ws3 = wb.create_sheet("Food")
ws3.sheet_view.showGridLines = False
ws3["A1"] = "Where to Eat - book a table for 7 today"
ws3["A1"].font = TITLE_FONT
ws3.merge_cells("A1:E1")
ws3["A2"] = "£ = casual/cheap, ££ = mid, £££ = splurge. Dinner ~5:15pm so you make the 18:48 train."
ws3["A2"].font = SUB_FONT
ws3.merge_cells("A2:E2")

headers3 = ["Meal", "Place", "Why", "£", "Link"]
for i, h in enumerate(headers3, 1):
    ws3.cell(row=4, column=i, value=h)
style_header(ws3, 4, len(headers3))

food = [
    ["Lunch", "Grassmarket pubs (Biddy Mulligans / Maggie Dickson's)", "Classic pubs, big-group friendly, fish & chips, haggis, burgers.", "£",
     ("https://www.google.com/maps/search/?api=1&query=Grassmarket+pubs+Edinburgh", "Map ->")],
    ["Lunch (fast)", "Oink", "Famous hog-roast rolls, fast + cheap to save time.", "£",
     ("https://www.google.com/maps/search/?api=1&query=Oink+Hog+Roast+Edinburgh", "Map ->")],
    ["Dinner (splurge)", "The Witchery by the Castle", "Gothic, dramatic, right by the castle. Book NOW - it fills up.", "£££",
     ("https://www.thewitchery.com/", "Book ->")],
    ["Dinner (top pick)", "Dishoom Edinburgh", "Buzzy Indian, great for groups, 2 min from Waverley = clean dash to the train.", "££",
     ("https://www.dishoom.com/edinburgh/", "Book ->")],
    ["Dinner (Scottish)", "Angels with Bagpipes", "Modern Scottish on the Royal Mile, group-friendly.", "££",
     ("https://www.google.com/maps/search/?api=1&query=Angels+with+Bagpipes+Edinburgh", "Map ->")],
    ["Dinner (gastropub)", "The Devil's Advocate", "Near the Royal Mile, great atmosphere + huge whisky list.", "££",
     ("https://www.google.com/maps/search/?api=1&query=Devils+Advocate+Edinburgh", "Map ->")],
]
r = 5
for row in food:
    ws3.cell(row=r, column=1, value=row[0]).font = Font(bold=True, color="1F3A5F")
    ws3.cell(row=r, column=2, value=row[1]).font = Font(bold=True)
    ws3.cell(row=r, column=3, value=row[2])
    ws3.cell(row=r, column=4, value=row[3]).alignment = CENTER
    add_link(ws3.cell(row=r, column=5), row[4][0], row[4][1])
    r += 1
finish_rows(ws3, 5, r - 1, len(headers3))
for i, w in enumerate([16, 40, 46, 6, 16], 1):
    ws3.column_dimensions[chr(64 + i)].width = w

for sheet in wb.worksheets:
    sheet.freeze_panes = "A5"

wb.save(OUT)
print("Saved:", OUT)
