"""Build korea-tour-comparison.xlsx from the brochure data below.

Run:  python3 tools/build_workbook.py
Then recalculate formulas (e.g. LibreOffice) before reading cached values.
"""
from datetime import time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule

OUT = Path(__file__).resolve().parent.parent / "korea-tour-comparison.xlsx"

TOURS = ["Aviatour", "Bayu Buana", "Obaja", "Panorama", "Wita", "Golden Rama KR", "Rotama",
         "Golden Rama JP Golden Route", "Golden Rama JP Shirakawago"]
COLS = ["B", "C", "D", "E", "F", "G", "H", "I", "J"]
LAST = COLS[-1]
KR_FULL = COLS[:6]  # the 7–8 day Korea tours
JP1, JP2 = "I", "J"
FONT = "Calibri"
N = len(TOURS)

# Palette: navy + cherry blossom
NAVY = "1F3A5F"
BLOSSOM = "C2185B"
BAND = "FCE4EC"
CREAM = "FFFBF7"
GRID = "E8D9DE"
MUTED = "6B7280"
INPUT = "1F4E9A"
TOUR_FILL = {"Aviatour": "DCE8F5", "Bayu Buana": "FADADD", "Obaja": "FFF1CC", "Panorama": "DDEFDF",
             "Wita": "E9E0F5", "Golden Rama KR": "D6EEF0", "Rotama": "E7E7E7",
             "Golden Rama JP Golden Route": "FDE3D7", "Golden Rama JP Shirakawago": "FBEBD0"}
TOUR_INK = {"Aviatour": "1E4E8C", "Bayu Buana": "A3214F", "Obaja": "8A6100", "Panorama": "2E6B34",
            "Wita": "5B3A8C", "Golden Rama KR": "1F6F78", "Rotama": "4B4B4B",
            "Golden Rama JP Golden Route": "B4441E", "Golden Rama JP Shirakawago": "9A5B13"}
TAGS = ["Korea · 7D", "Korea · 7D", "Korea · 7D", "Korea · 8D", "Korea · 7D",
        "Korea · 7D", "Korea · 5D", "JAPAN · 8D", "JAPAN · 7D"]

thin = Side(style="thin", color=GRID)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP_L = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

IDR = '"Rp "#,##0;-"Rp "#,##0;"–"'
IDR_INCL = '"Rp "#,##0;-"Rp "#,##0;"Included"'
IDR_M = '"Rp "0.00,,"M"'
PCT = '0.0%'
PCT_INCL = '0.0%;-0.0%;"Included"'
DUR = '[h]"h "mm"m"'
HHMM = 'hh:mm'

wb = Workbook()


def f(size=11, bold=False, color="222222", italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


def setup(ws, title, subtitle, label_w=34, col_w=21):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = label_w
    for c in COLS:
        ws.column_dimensions[c].width = col_w
    ws.merge_cells(f"A1:{LAST}1")
    ws["A1"] = title
    ws["A1"].font = f(20, True, NAVY)
    ws["A1"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 36
    ws.merge_cells(f"A2:{LAST}2")
    ws["A2"] = subtitle
    ws["A2"].font = f(10, italic=True, color=MUTED)
    ws["A2"].alignment = Alignment(vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[2].height = 30
    for c in ["A"] + COLS:
        ws[f"{c}3"].fill = fill(BLOSSOM)
    ws.row_dimensions[3].height = 4


def tour_header(ws, row, label="Tour"):
    ws[f"A{row}"] = label
    ws[f"A{row}"].font = f(11, True, "FFFFFF")
    ws[f"A{row}"].fill = fill(NAVY)
    ws[f"A{row}"].alignment = WRAP_L
    ws[f"A{row}"].border = BORDER
    for c, t in zip(COLS, TOURS):
        cell = ws[f"{c}{row}"]
        cell.value = t
        cell.font = f(12, True, TOUR_INK[t])
        cell.fill = fill(TOUR_FILL[t])
        cell.alignment = WRAP_C
        cell.border = BORDER
    ws.row_dimensions[row].height = 36
    tag = row + 1
    ws[f"A{tag}"] = "Destination · length"
    ws[f"A{tag}"].font = f(9, True, MUTED)
    ws[f"A{tag}"].alignment = WRAP_L
    ws[f"A{tag}"].border = BORDER
    for c, t in zip(COLS, TAGS):
        cell = ws[f"{c}{tag}"]
        cell.value = t
        cell.font = f(9, True, "B4441E" if t.startswith("JAPAN") else MUTED)
        cell.alignment = WRAP_C
        cell.border = BORDER
    ws.row_dimensions[tag].height = 16


def section(ws, row, text):
    ws.merge_cells(f"A{row}:{LAST}{row}")
    ws[f"A{row}"] = text
    ws[f"A{row}"].font = f(11, True, BLOSSOM)
    ws[f"A{row}"].fill = fill(BAND)
    ws[f"A{row}"].alignment = Alignment(vertical="center", indent=1)
    for c in ["A"] + COLS:
        ws[f"{c}{row}"].border = BORDER
    ws.row_dimensions[row].height = 22


def row_(ws, row, label, values, fmt=None, is_input=False, bold=False, height=None,
         align=WRAP_C, notes=None, label_note=None, zebra=False, size=11):
    assert len(values) == N, (label, len(values))
    if notes is not None:
        assert len(notes) == N, (label, "notes", len(notes))
    a = ws[f"A{row}"]
    a.value = label
    a.font = f(11, True, NAVY)
    a.alignment = WRAP_L
    a.border = BORDER
    a.fill = fill(CREAM)
    if label_note:
        a.comment = Comment(label_note, "Comparison")
    for i, (c, v) in enumerate(zip(COLS, values)):
        cell = ws[f"{c}{row}"]
        cell.value = v
        is_formula = isinstance(v, str) and v.startswith("=")
        color = INPUT if (is_input and not is_formula and isinstance(v, (int, float))) else "222222"
        cell.font = f(size, bold, color)
        cell.alignment = align
        cell.border = BORDER
        cell.fill = fill("FFFFFF" if not zebra else "FBF7F9")
        if fmt:
            cell.number_format = fmt
        if notes and notes[i]:
            cell.comment = Comment(notes[i], "Comparison")
    ws.row_dimensions[row].height = height or 21


def scale(ws, rng, low_good=True):
    good, mid, bad = "C8E6C9", "FFF4CC", "F8C8C8"
    lo, hi = (good, bad) if low_good else (bad, good)
    ws.conditional_formatting.add(rng, ColorScaleRule(
        start_type="min", start_color=lo, mid_type="percentile", mid_value=50,
        mid_color=mid, end_type="max", end_color=hi))


def rowscale(ws, r, low_good=True):
    scale(ws, f"B{r}:{LAST}{r}", low_good)


def footnote(ws, row, text):
    ws.merge_cells(f"A{row}:{LAST}{row}")
    ws[f"A{row}"] = text
    ws[f"A{row}"].font = f(9, italic=True, color=MUTED)
    ws[f"A{row}"].alignment = Alignment(wrap_text=True, vertical="top", indent=1)
    ws.row_dimensions[row].height = max(18, 15 * (len(text) // 180 + 1))


FIRST = 7  # first data row (row 5 = tour names, row 6 = destination tags)

# Sheets (Summary first, filled last)
ws_sum = wb.active
ws_sum.title = "Summary"
ws_price = wb.create_sheet("Price")
ws_hidden = wb.create_sheet("Hidden Costs")
ws_days = wb.create_sheet("Days & Flights")
ws_hot = wb.create_sheet("Hotels")
ws_meal = wb.create_sheet("Meals")
ws_terms = wb.create_sheet("Terms")
ws_sight = wb.create_sheet("Sightseeing")
ws_op = wb.create_sheet("Sightseeing Opinion")
ws_notes = wb.create_sheet("Notes")

tab_colors = [BLOSSOM, NAVY, "D9534F", NAVY, NAVY, NAVY, NAVY, "8E5BB5", "8E5BB5", "9CA3AF"]
for ws, tc in zip(wb.worksheets, tab_colors):
    ws.sheet_properties.tabColor = tc

# ---------------------------------------------------------------- Notes
ws = ws_notes
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 44
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 100
ws.merge_cells("A1:C1")
ws["A1"] = "Notes & Assumptions"
ws["A1"].font = f(20, True, NAVY)
ws["A1"].alignment = Alignment(vertical="center", indent=1)
ws.row_dimensions[1].height = 36
ws.merge_cells("A2:C2")
ws["A2"] = "Inputs the formulas depend on. Change a yellow value and every sheet updates."
ws["A2"].font = f(10, italic=True, color=MUTED)
ws["A2"].alignment = Alignment(vertical="center", indent=1)
for c in "ABC":
    ws[f"{c}3"].fill = fill(BLOSSOM)
ws.row_dimensions[3].height = 4
hdr = 5
for c, t in zip("ABC", ["Assumption", "Value", "Source / reason"]):
    ws[f"{c}{hdr}"] = t
    ws[f"{c}{hdr}"].font = f(11, True, "FFFFFF")
    ws[f"{c}{hdr}"].fill = fill(NAVY)
    ws[f"{c}{hdr}"].alignment = WRAP_L
    ws[f"{c}{hdr}"].border = BORDER
assumptions = [
    ("USD → IDR exchange rate", 16500, '#,##0', "Assumption for converting USD amounts (Obaja & Panorama tipping, Golden Rama's USD 2/day tipping and USD 200 shop fine). Check the current rate."),
    ("JPY → IDR exchange rate", 106, '#,##0', "Assumption for converting Golden Rama's Japan tipping of JPY 500 per person per day. Check the current rate."),
    ("Korea tipping estimate when not quoted (IDR)", 950000, '"Rp "#,##0', "Aviatour and Golden Rama Korea do not quote tipping. Estimated at what the other Korea operators charge (IDR 0.9–1.0 M). Ask them."),
    ("Japan visa cost used (IDR)", 300000, '"Rp "#,##0', "E-passport visa-waiver route, inferred from the agent's Golden Route quote (32,188,000 = price + 300,000). Set to 2,100,000 (printed regular-passport visa) if you don't have an e-passport."),
    ("Obaja PPN rate", 0.011, PCT, "Obaja lists PPN as excluded without a rate. Assumed 1.1%, the rate every other operator uses."),
    ("Cost of a meal you buy yourself (IDR)", 175000, '"Rp "#,##0', "Estimate for a casual restaurant meal in Korea (about KRW 12,000–15,000); Japan is similar (about ¥1,200–1,500). Used on the Hidden Costs sheet."),
    ("Spending per free day (IDR)", 750000, '"Rp "#,##0', "Estimate for subway/taxi, one paid attraction and snacks on a no-bus, no-guide day (Obaja, Panorama, all Golden Rama tours)."),
    ("eSIM / mobile data for the trip (IDR)", 150000, '"Rp "#,##0', "Estimate for a 5–8 day data eSIM. Bayu Buana and Obaja include a travel SIM."),
    ("Travel insurance if not included (IDR)", 450000, '"Rp "#,##0', "Estimate for a 1-week Asia travel policy. Panorama's brochure does not say whether insurance is included: ask them."),
    ("Low-cost airline meals, both flights (IDR)", 300000, '"Rp "#,##0', "Rotama and Golden Rama Korea fly Trinity Airways (ex-T'way), a low-cost carrier where meals are usually paid. Two ~7 h flights."),
    ("Low-cost airline checked bag, return (IDR)", 750000, '"Rp "#,##0', "Only if the low-cost group fare has no checked bag (\"per airline rules\"). Shown as a risk, not added to the estimate."),
    ("Lotte World ticket if not included (IDR)", 730000, '"Rp "#,##0', "About KRW 62,000 for a 1-day adult pass. Wita implies entry is included; shown as a risk only."),
    ("Japan regular-passport visa (IDR)", 2100000, '"Rp "#,##0', "Printed on both Golden Rama Japan brochures. Used for the 'no e-passport' risk on the Hidden Costs sheet."),
]
NOTE_ROW = {}
for i, (lab, val, fmt, src) in enumerate(assumptions):
    r = hdr + 1 + i
    ws[f"A{r}"] = lab
    ws[f"B{r}"] = val
    ws[f"C{r}"] = src
    ws[f"A{r}"].font = f(11, True, NAVY)
    ws[f"B{r}"].font = f(11, True, INPUT)
    ws[f"B{r}"].fill = fill("FFF8D6")
    ws[f"B{r}"].number_format = fmt
    ws[f"C{r}"].font = f(10, color="333333")
    for c in "ABC":
        ws[f"{c}{r}"].border = BORDER
        ws[f"{c}{r}"].alignment = WRAP_L
    ws.row_dimensions[r].height = 32
    NOTE_ROW[lab] = r


def A(lab):
    return f"Notes!$B${NOTE_ROW[lab]}"


FX = A("USD → IDR exchange rate")
JPY = A("JPY → IDR exchange rate")
KR_TIP = A("Korea tipping estimate when not quoted (IDR)")
JP_VISA = A("Japan visa cost used (IDR)")
JP_VISA_REG = A("Japan regular-passport visa (IDR)")
OBAJA_PPN = A("Obaja PPN rate")
A_MEAL = A("Cost of a meal you buy yourself (IDR)")
A_FREE = A("Spending per free day (IDR)")
A_SIM = A("eSIM / mobile data for the trip (IDR)")
A_INS = A("Travel insurance if not included (IDR)")
A_LCC_MEAL = A("Low-cost airline meals, both flights (IDR)")
A_LCC_BAG = A("Low-cost airline checked bag, return (IDR)")
A_LOTTE = A("Lotte World ticket if not included (IDR)")


def notes_band(r, text):
    ws.merge_cells(f"A{r}:C{r}")
    ws[f"A{r}"] = text
    ws[f"A{r}"].font = f(11, True, BLOSSOM)
    ws[f"A{r}"].fill = fill(BAND)
    ws[f"A{r}"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[r].height = 22


r = hdr + len(assumptions) + 2
notes_band(r, "Legend")
legend = [
    ("Blue numbers", "Figures typed in from the brochures (inputs)."),
    ("Black numbers", "Formulas: totals, all-in prices, per-day ratios, counts."),
    ("Yellow cells", "Assumptions on this sheet: change them to re-run the comparison."),
    ("Green → red shading", "Better → worse within a row (cheaper / more meals / more sights is greener)."),
    ("Cell comments (red corner)", "Extra detail from the brochure, e.g. hotel notes or handwritten agent quotes."),
    ("JAPAN tag", "The two Golden Rama JP tours are Japan tours: they are compared on the same measures, but they are not like-for-like alternatives to the Korea tours."),
]
for i, (k, v) in enumerate(legend):
    rr = r + 1 + i
    ws[f"A{rr}"] = k
    ws[f"A{rr}"].font = f(11, True, NAVY)
    ws.merge_cells(f"B{rr}:C{rr}")
    ws[f"B{rr}"] = v
    ws[f"B{rr}"].font = f(10)
    ws[f"A{rr}"].alignment = WRAP_L
    ws[f"B{rr}"].alignment = WRAP_L
r = r + len(legend) + 2
notes_band(r, "Sources & caveats")
cav = [
    "Nine brochures: Aviatour, Bayu Buana, Obaja, Panorama JTB, Wita (Leisure Holiday), Golden Rama Korea, Rotama, Golden Rama Japan Golden Route and Golden Rama Japan Shirakawago. Full transcriptions are in the itineraries/ folder.",
    "Handwritten all-in quotes by the agents (Bayu Buana, Panorama, Wita, Rotama, Golden Rama Japan Golden Route) are shown on the Price sheet as a cross-check against the calculated all-in. Confirm them in writing.",
    "Bayu Buana page 3 (inclusions, exclusions, 07 Apr prices) was too blurred to read. Its handwritten quote is ambiguous; only Rp 28.58 M fits the printed prices.",
    "Wita's inclusions list says CGK-ICN-CGK but the itinerary flies into Busan; Lotte World entry is implied but not stated. Wita's year is not printed (presumed 2027).",
    "Golden Rama Japan visa: both brochures print Rp 2.1 M for a regular passport. The agent's Golden Route quote (32,188,000 = price + 300,000) suggests the cheaper e-passport visa-waiver route, used for both Japan tours via the yellow cell above.",
    "Golden Rama Japan tipping: the Shirakawago brochure states JPY 500 + USD 2 per person per day, which matches the handwritten note on the Golden Route flyer. Applied to both Japan tours × total tour days.",
    "Golden Rama Korea and Golden Route flyers print few terms; Golden Rama's standard terms (on the Shirakawago brochure) are IDR 15 M + visa deposit, full payment 14 days before, 75% charge at 30–15 days, 100% under 14 days. Confirm they apply.",
    "Rotama's only departure (11 Nov 2026) has already passed; ask for a later date before comparing it seriously.",
    "Bloom dates vary every year; season notes describe typical windows only.",
]
for i, t in enumerate(cav):
    rr = r + 1 + i
    ws.merge_cells(f"A{rr}:C{rr}")
    ws[f"A{rr}"] = "•  " + t
    ws[f"A{rr}"].font = f(10)
    ws[f"A{rr}"].alignment = WRAP_L
    ws.row_dimensions[rr].height = 32

# ---------------------------------------------------------------- Days & Flights
ws = ws_days
setup(ws, "Days & Flights", "Trip length, timing at the destination and flight details for each package.")
tour_header(ws, 5)
D = {}
r = FIRST
section(ws, r, "Dates & length"); r += 1
rows = [
    ("Departure", ["04 Apr 2027 (also 08 Apr)", "05 / 06 / 07 Apr 2027", "16 Mar 2027", "16 Mar 2027", "26 Mar (2027, presumed)", "13 Mar 2027",
                   "11 Nov 2026 (already passed)", "17 / 18 Mar 2027", "23 / 24 / 30 Mar or 03 Apr 2027"], None, False),
    ("Dates at destination", ["5 – 10 Apr", "7 – 12 Apr (06 Apr dep.)", "17 – 22 Mar", "17 – 23 Mar", "27 Mar – 1 Apr", "14 – 19 Mar", "12 – 15 Nov",
                              "19 – 25 Mar (18 Mar dep.)", "e.g. 31 Mar – 4 Apr (30 Mar dep.)"], None, False),
    ("Total days", [7, 7, 7, 8, 7, 7, 5, 8, 7], "0", True),
    ("Hotel nights", [5, 5, 5, 6, 5, 5, 3, 6, 4], "0", True),
    ("Guided touring days", [5, 5, 4, 5, 5, 4, 3, 5, 4], "0", True),
    ("Free days (no bus / guide)", [0, 0, 1, 1, 0, 1, 0, 1, 1], '0;-0;"–"', True),
]
for lab, vals, fmt, inp in rows:
    row_(ws, r, lab, vals, fmt, is_input=inp, height=32 if fmt is None else None)
    D[lab] = r
    r += 1
rowscale(ws, D["Hotel nights"], low_good=False)
section(ws, r, "Flights"); r += 1
flight_rows = [
    ("Airline", ["Singapore Airlines", "Singapore Airlines", "Singapore Airlines", "Singapore Airlines", "Singapore Airlines",
                 "Trinity Airways (TW, ex-T'way)", "Trinity Airways (TW, ex-T'way)", "Malaysia Airlines", "Malaysia Airlines"]),
    ("Outbound", ["SQ965 CGK–SIN 19:20–22:05\nSQ608 SIN–ICN 00:20–07:45",
                  "SQ963 CGK–SIN 18:05–20:55\nSQ616 SIN–PUS 23:15–06:50",
                  "SQ965 CGK–SIN 19:20–22:05\nSQ616 SIN–PUS 23:05–06:20",
                  "SQ963 CGK–SIN 18:10–20:55\nSQ616 SIN–PUS 23:25–06:45",
                  "SQ963 CGK–SIN 18:10–20:55\nSQ616 SIN–PUS 23:30–06:45",
                  "TW156 CGK–ICN 21:50–07:10\n(direct)",
                  "TW156 CGK–ICN 21:50–07:05\n(direct)",
                  "MH716 CGK–KUL 12:15–15:20\nMH088 KUL–NRT 23:35–07:15",
                  "MH720 CGK–KUL 15:40–18:50\nMH052 KUL–KIX 22:40–05:50"]),
    ("Return", ["SQ607 ICN–SIN 09:00–14:20\nSQ962 SIN–CGK 16:15–17:10",
                "SQ611 ICN–SIN 11:05–16:35\nSQ966 SIN–CGK 18:30–19:20",
                "SQ607 ICN–SIN 09:00–14:20\nSQ962 SIN–CGK 16:15–17:10",
                "SQ607 ICN–SIN 08:50–14:25\nSQ962 SIN–CGK 16:10–17:05",
                "SQ607 ICN–SIN 09:00–14:20\nSQ962 SIN–CGK 16:15–17:10",
                "TW155 ICN–CGK 15:20–20:20\n(direct)",
                "TW155 ICN–CGK 14:50–20:10\n(direct)",
                "MH053 KIX–KUL 09:55–15:55\nMH725 KUL–CGK 17:55–19:05",
                "MH071 NRT–KUL 21:45–04:30\nMH711 KUL–CGK 09:00–10:15"]),
    ("Arrive", ["Day 2, 07:45 · Incheon", "Day 2, 06:50 · Busan", "Day 2, 06:20 · Busan", "Day 2, 06:45 · Busan", "Day 2, 06:45 · Busan",
                "Day 2, 07:10 · Incheon", "Day 2, 07:05 · Incheon", "Day 2, 07:15 · Tokyo Narita", "Day 2, 05:50 · Osaka Kansai"]),
    ("Leave", ["Day 7, 09:00 · Incheon", "Day 7, 11:05 · Incheon", "Day 7, 09:00 · Incheon", "Day 8, 08:50 · Incheon", "Day 7, 09:00 · Incheon",
               "Day 7, 15:20 · Incheon", "Day 5, 14:50 · Incheon", "Day 8, 09:55 · Osaka Kansai", "Day 6, 21:45 · Tokyo Narita (home Day 7, 10:15)"]),
    ("Routing", ["Incheon in & out; KTX train to Busan on Day 2", "Open-jaw: Busan in, Incheon out", "Open-jaw: Busan in, Incheon out",
                 "Open-jaw: Busan in, Incheon out", "Open-jaw: Busan in, Incheon out; KTX Busan → Seoul", "Direct, no transit", "Direct, no transit",
                 "Open-jaw: Tokyo in, Osaka out; Shinkansen Kyoto → Osaka", "Open-jaw: Osaka in, Tokyo out; coach via the Alps"]),
    ("Checked baggage", ["20 kg + 7 kg cabin", "Not legible (free cabin suitcase gift)", "25 kg + 7 kg cabin", "Not stated", "Per airline rules",
                         "Not stated (low-cost: check)", "Per airline rules (low-cost: check)", "Not stated (full-service airline)", "25 kg + small cabin bag"]),
    ("Watch out for", ["~3 h KTX transfer straight after the overnight flight", "Most relaxed last morning (11:05)", "Only 1 h connection in Singapore outbound",
                       "Early 08:50 departure", "Early 09:00 departure", "Low-cost carrier; relaxed 15:20 flight home", "Low-cost carrier; date already passed",
                       "~8 h layover in Kuala Lumpur outbound", "05:50 arrival; overnight flight home with a KL stop"]),
]
for lab, vals in flight_rows:
    row_(ws, r, lab, vals, height=62 if any("\n" in v for v in vals) else 44 if any(len(v) > 30 for v in vals) else 24)
    D[lab] = r
    r += 1
section(ws, r, "Transit (layover) time in another country"); r += 1
row_(ws, r, "Transit airport", ["Singapore (SIN)"] * 5 + ["None: direct flights", "None: direct flights", "Kuala Lumpur (KUL)", "Kuala Lumpur (KUL)"], height=32)
D["Transit airport"] = r; r += 1
T_IN = {  # (outbound: land at hub, next flight leaves) , (return: land at hub, next flight leaves) — local hub time, from the flight rows above
    "B": ((22, 5), (0, 20), (14, 20), (16, 15)),
    "C": ((20, 55), (23, 15), (16, 35), (18, 30)),
    "D": ((22, 5), (23, 5), (14, 20), (16, 15)),
    "E": ((20, 55), (23, 25), (14, 25), (16, 10)),
    "F": ((20, 55), (23, 30), (14, 20), (16, 15)),
    "I": ((15, 20), (23, 35), (15, 55), (17, 55)),
    "J": ((18, 50), (22, 40), (4, 30), (9, 0)),
}


def tval(c, k):
    return time(*T_IN[c][k]) if c in T_IN else None


for lab, k in [("Outbound: land at transit airport", 0), ("Outbound: next flight departs", 1),
               ("Return: land at transit airport", 2), ("Return: next flight departs", 3)]:
    row_(ws, r, lab, [tval(c, k) for c in COLS], HHMM, zebra=True)
    for c in COLS:
        if c in T_IN:
            ws[f"{c}{r}"].font = f(11, False, INPUT)
    D[lab] = r
    r += 1
lay = '=IF({c}{a}="",0,MOD({c}{b}-{c}{a},1))'
row_(ws, r, "Outbound layover", [lay.format(c=c, a=D["Outbound: land at transit airport"], b=D["Outbound: next flight departs"]) for c in COLS],
     DUR + ';;"Direct"', label_note="Next flight's departure minus landing time at the transit airport (MOD handles layovers past midnight).")
D["lay_out"] = r; r += 1
row_(ws, r, "Return layover", [lay.format(c=c, a=D["Return: land at transit airport"], b=D["Return: next flight departs"]) for c in COLS],
     DUR + ';;"Direct"')
D["lay_ret"] = r; r += 1
row_(ws, r, "TOTAL TRANSIT TIME (both ways)", [f"={c}{D['lay_out']}+{c}{D['lay_ret']}" for c in COLS], DUR + ';;"None (direct)"',
     bold=True, size=12, height=26,
     notes=[None] * 3 + [None] * 3 + [None, "Includes an 8 h 15 m wait in Kuala Lumpur on the way out", "Return layover is overnight in Kuala Lumpur (04:30–09:00)"])
D["transit"] = r
rowscale(ws, r)
r += 1
row_(ws, r, "Transit rank (1 = least waiting)", [f'=COUNTIF($B${D["transit"]}:${LAST}${D["transit"]},"<"&({c}{D["transit"]}-0.0001))+1' for c in COLS], "0")
D["transit_rank"] = r; r += 1
section(ws, r, "Season"); r += 1
row_(ws, r, "Typical season at travel time",
     ["Cherry blossom: Seoul Yeouido near peak; Busan may be fading",
      "Jinhae on 8 Apr is late in its peak window (riskier)",
      "Early spring: before cherry blossom",
      "Plum & sansuyu blossoms (what the tour is built for); no cherry blossom",
      "Jinhae on 28 Mar sits in its usual peak window; Seoul may be early",
      "Early spring: before cherry blossom",
      "Late autumn, cold; foliage likely past peak",
      "Tokyo cherry blossom usually opens ~20–25 Mar: early bloom possible; Kyoto & Osaka usually a little later",
      "Kyoto & Tokyo blossoms usually late Mar – early Apr: 30 Mar / 03 Apr departures fit best; 23/24 Mar may be early"], height=86)
D["Season"] = r
r += 2
footnote(ws, r, "Every tour spends night 1 on the plane and lands early on Day 2. Bloom dates vary each year.")
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Price
ws = ws_price
setup(ws, "Price", "Per adult, twin share, in IDR. Blue = brochure figures; black = formulas. All-in adds every compulsory extra.")
tour_header(ws, 5)
P = {}
r = FIRST
section(ws, r, "List prices (per person)"); r += 1
list_rows = [
    ("Adult twin share", [23390000, 26888000, 17900000, 23190000, 26350000, 11388000, 10290000, 31888000, 27888000]),
    ("Child twin share", [23390000, 26888000, 17900000, 23190000, 26350000, 11388000, 10290000, 31888000, 27888000]),
    ("Child extra bed / triple", [23390000, 26388000, 17900000, 22190000, 26350000, 11388000, 10290000, 31888000, 27888000]),
    ("Child no bed", [22890000, 25888000, 17500000, 21190000, 25350000, 11388000, 10290000, 27888000, 23888000]),
    ("Infant", [None, None, None, 6000000, None, None, None, None, None]),
    ("Single supplement", [6000000, 7000000, 8000000, 8000000, 7500000, 3500000, 3000000, 8000000, 6000000]),
]
for lab, vals in list_rows:
    row_(ws, r, lab, vals, IDR, is_input=True,
         notes=[None] * 7 + ["No bed: children up to 6 years only"] * 2 if lab == "Child no bed" else None)
    P[lab] = r
    r += 1
rowscale(ws, P["Single supplement"])

section(ws, r, "Compulsory extras on top of the adult price"); r += 1
row_(ws, r, "Airport tax / fuel surcharge", [1200000, 2300000, 0, 0, 0, 3200000, 0, 0, 0], IDR_INCL, is_input=True); P["tax"] = r; r += 1
jp_visa_note = ("Printed: Rp 2,100,000 for a regular passport. Uses the e-passport visa-waiver cost from the Notes sheet "
                "(inferred from the agent's Golden Route quote). Change it there if you don't have an e-passport.")
row_(ws, r, "Visa", [1150000, 1150000, 0, 1281000, 1315000, 0, 0, f"={JP_VISA}", f"={JP_VISA}"], IDR_INCL, is_input=True,
     notes=[None, None, "Free group visa", "IDR 1,270,000 + VAT = 1,281,000", None,
            "Group visa included. If you don't qualify for the group visa: individual visa IDR 1.1 M (10 working days) or 1.75 M (5 days)",
            "Group visa included", jp_visa_note, jp_visa_note]); P["visa"] = r; r += 1
row_(ws, r, "Tipping quoted in USD (total)", [None, None, 50, 56, None, None, None, None, None], '"USD "0', is_input=True); P["tip_usd"] = r; r += 1
row_(ws, r, "Tipping per person per day: JPY", [None] * 7 + [500, 500], '"JPY "#,##0', is_input=True,
     notes=[None] * 7 + ["Golden Rama Japan terms: JPY 500 + USD 2 per person per day (matches the agent's handwritten note)",
                         "Stated on the brochure: JPY 500 + USD 2 per person per day"]); P["tip_jpy_day"] = r; r += 1
row_(ws, r, "Tipping per person per day: USD", [None] * 7 + [2, 2], '"USD "0', is_input=True); P["tip_usd_day"] = r; r += 1
jp_tip = [f"=({c}{P['tip_jpy_day']}*{JPY}+{c}{P['tip_usd_day']}*{FX})*'Days & Flights'!{c}{D['Total days']}" for c in (JP1, JP2)]
tip_vals = [f"={KR_TIP}", 950000, f"=D{P['tip_usd']}*{FX}", f"=E{P['tip_usd']}*{FX}", 1000000, f"={KR_TIP}", 900000] + jp_tip
row_(ws, r, "Tipping (IDR)", tip_vals, IDR, is_input=True,
     notes=["Not quoted by Aviatour: estimate from the Notes sheet", None, "USD 50 × exchange rate (Notes sheet)",
            "USD 56 × exchange rate (Notes sheet)", "Paid in Jakarta", "Not quoted by Golden Rama: estimate from the Notes sheet",
            "Paid in Jakarta", "(JPY 500 + USD 2) × 8 tour days, converted at the Notes-sheet rates",
            "(JPY 500 + USD 2) × 7 tour days, converted at the Notes-sheet rates"]); P["tip"] = r; r += 1
row_(ws, r, "Extra insurance charge", [0, 0, 600000, 0, 0, 0, 0, 0, 0], IDR, is_input=True,
     notes=["Group insurance included (≤69 y)", "Included, up to USD 50,000", "Mandatory, not included in tour price",
            "Not stated in brochure", "Group insurance included (≤69 y)", "Travel insurance included",
            "Zurich group insurance included (≤65 y)", "Travel insurance included", "Group insurance included (≤69 y; pre-existing conditions excluded)"]); P["ins"] = r; r += 1
row_(ws, r, "PPN (VAT) rate", [0.011, 0.011, f"={OBAJA_PPN}", 0.011, 0.011, 0.011, 0.011, 0, 0], PCT_INCL, is_input=True,
     notes=[None, None, "Rate not stated: assumption on Notes sheet", None, None, None, None,
            "PPN included in the tour price", "PPN 1.1% included in the tour price"]); P["ppn_rate"] = r; r += 1
row_(ws, r, "PPN amount", [f"={c}{P['Adult twin share']}*{c}{P['ppn_rate']}" for c in COLS], IDR); P["ppn"] = r; r += 1
row_(ws, r, "Discount", [0, -3000000, 0, 0, 0, 0, 0, 0, 0], IDR, is_input=True,
     notes=[None, "Up to IDR 3,000,000, limited quota: confirm it still applies"] + [None] * 7); P["disc"] = r; r += 1

section(ws, r, "All-in cost per adult"); r += 1
allin = [f"={c}{P['Adult twin share']}+{c}{P['tax']}+{c}{P['visa']}+{c}{P['tip']}+{c}{P['ins']}+{c}{P['ppn']}+{c}{P['disc']}" for c in COLS]
row_(ws, r, "ALL-IN PRICE (calculated)", allin, IDR, bold=True, size=12, height=28); P["allin"] = r; r += 1
rowscale(ws, P["allin"])
row_(ws, r, "Agent's handwritten quote", [None, 28580718, None, 24726090, 28955000, None, 11305000, 32188000, None], IDR, is_input=True,
     notes=[None, "\"All in, Dep 6 Apr\" incl. tip, PPN, airport tax, with 3 M discount (handwriting ambiguous)",
            None, "Tour + PPN 1.1% + visa. Excludes the USD 56 tipping", "\"Nett (all in)\"", None, "\"Harga Tour Nett\"",
            "Replaces a crossed-out Rp 33,988,000 (price + regular visa). Excludes tipping", None]); P["quote"] = r; r += 1
row_(ws, r, "Calculated minus quote", [f'=IF({c}{P["quote"]}="","",{c}{P["allin"]}-{c}{P["quote"]})' for c in COLS],
     '"Rp "#,##0;-"Rp "#,##0;"Rp 0"',
     label_note="Small differences are rounding. Panorama's and Golden Rama Japan's differences are the tipping the agents left out."); P["diff"] = r; r += 1
row_(ws, r, "Price rank (1 = cheapest)", [f"=RANK({c}{P['allin']},$B${P['allin']}:${LAST}${P['allin']},1)" for c in COLS], "0", bold=True); P["rank"] = r; r += 1

section(ws, r, "Value for money"); r += 1
row_(ws, r, "Per day", [f"={c}{P['allin']}/'Days & Flights'!{c}{D['Total days']}" for c in COLS], IDR_M); P["per_day"] = r; r += 1
row_(ws, r, "Per hotel night", [f"={c}{P['allin']}/'Days & Flights'!{c}{D['Hotel nights']}" for c in COLS], IDR_M); P["per_night"] = r; r += 1
row_(ws, r, "Per guided touring day", [f"={c}{P['allin']}/'Days & Flights'!{c}{D['Guided touring days']}" for c in COLS], IDR_M); P["per_guided"] = r; r += 1
for k in ["per_day", "per_night", "per_guided"]:
    rowscale(ws, P[k])
r += 1
footnote(ws, r, "Rotama is a 5-day Seoul-only trip and its date has passed; the two Golden Rama JP tours are Japan tours. Compare those with care. Currencies converted at the rates on the Notes sheet.")
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Hotels
ws = ws_hot
setup(ws, "Hotels", "Where you sleep each night. Hover over a cell with a red corner for brochure notes.")
tour_header(ws, 5)
H = {}
r = FIRST
hotel_rows = [
    ("Hotel class", ["3★ or equivalent", "\"Superior Class\" (no stars stated)", "3★", "Not stated (named hotels)", "4★", "3★", "3★", "3★", "3★ (some tatami rooms)"]),
    ("Nights by city", ["Busan 1 · Jeonju 1 · Seoul 3", "Busan 2 · Seoul 3", "Busan 1 · Seoul area 4", "Busan 1 · Jeonju 1 · Seoul 4", "Busan 2 · Seoul 3",
                        "Seoul / Gyeonggi / Incheon 5", "Gyeonggi 3", "Tokyo 2 · Kawaguchi 1 · Toyohashi 1 · Osaka 2", "Gifu 1 · Matsumoto 1 · Tokyo 2"]),
    ("Hotel names", ["Not named", "Not named", "Busan Tourist Hotel · Anyang Samwon Hotel", "Griffin Busan · Nabijam Jeonju Hanok Hotel · Baiton Dongdaemun",
                     "Layers Hotel Busan · Migliore Hotel", "Not named", "Samwon Plaza Hotel", "Not named", "Not named"]),
    ("Location", ["Seoul hotel may be outside the city", "Unknown: ask the agent", "Anyang, a satellite city south of Seoul", "Seoul city centre (\"Hotel City Centre\")",
                  "A Hotel Migliore operates in Myeongdong, central Seoul (confirm)", "\"Seoul / Gyeonggi / Incheon\": may be outside Seoul every night",
                  "Gyeonggi, outside Seoul", "Kawaguchi night near Mt Fuji, with yukata & onsen if possible", "Regional Gifu & Matsumoto, then Tokyo"]),
    ("Watch out for", ["No hotel names given", "No hotel names or stars legible", "No hotel porter; commute on free day", "Hanok night = floor bedding",
                       "Most expensive Korea tour", "Triple rooms may get a sofa / ondol bed", "Commute into Seoul each day",
                       "Hotel changes 4 times; small Japanese 3★ rooms", "Only 4 hotel nights (2 nights on planes); tatami rooms possible"]),
]
section(ws, r, "Accommodation"); r += 1
for lab, vals in hotel_rows:
    row_(ws, r, lab, vals, height=48)
    H[lab] = r
    r += 1
row_(ws, r, "Hotel ranking (1 = best)", [5, 9, 3, 2, 1, 8, 4, 6, 7], "0", is_input=True, bold=True,
     label_note="Judgement based on class, location, number of nights and how much the brochure discloses.")
H["rank"] = r
rowscale(ws, r)
r += 2
footnote(ws, r, "All hotels are \"or equivalent\" (atau setaraf) and may be swapped for similar hotels if fully booked.")
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Meals
ws = ws_meal
setup(ws, "Meals", "B = breakfast · L = lunch · D = dinner · – = no meal. Totals are counted by formula from the daily grid.")
tour_header(ws, 5)
M = {}
grid = {
    "Aviatour":                    ["–", "L · D", "B · L · D", "B · L", "B · L", "B · L", "B", None],
    "Bayu Buana":                  ["–", "L", "B · L", "B · L", "B · L", "B · L", "B", None],
    "Obaja":                       ["–", "L", "B · L", "B · L", "B", "B", "B", None],
    "Panorama":                    ["–", "L · D", "B · L · D", "B · L · D", "B · L", "B · L", "B", "B"],
    "Wita":                        ["–", "L · D", "B · L · D", "B · L", "B · L", "B", "B", None],
    "Golden Rama KR":              ["–", "L · D", "B · L", "B · L", "B · L", "B", "B", None],
    "Rotama":                      ["–", "–", "B", "B", "B", None, None, None],
    "Golden Rama JP Golden Route": ["–", "–", "B", "B · D", "B", "B", "B", "B"],
    "Golden Rama JP Shirakawago":  ["–", "–", "B · D", "B", "B", "B", "–", None],
}
r = FIRST
section(ws, r, "Day by day"); r += 1
first = r
for d in range(8):
    vals = [grid[t][d] for t in TOURS]
    row_(ws, r, f"Day {d + 1}", vals, zebra=(d % 2 == 1))
    for c, v in zip(COLS, vals):
        if v is None:
            ws[f"{c}{r}"].fill = fill("F1F1F1")
    r += 1
last = r - 1
ws[f"E{first + 4}"].comment = Comment("Day 5 lunch: Samgyetang at Tosokchon / Gobong · Day 8: breakfast box", "Comparison")
ws[f"{JP1}{first + 3}"].comment = Comment("Day 4 dinner at Kawaguchi (yukata & onsen if possible)", "Comparison")
ws[f"{JP2}{first + 2}"].comment = Comment("Day 3 dinner in Matsumoto · Day 7: landing in Jakarta 10:15", "Comparison")
section(ws, r, "Totals"); r += 1
for lab, letter in [("Breakfasts", "B"), ("Lunches", "L"), ("Dinners", "D")]:
    row_(ws, r, lab, [f'=COUNTIF({c}{first}:{c}{last},"*{letter}*")' for c in COLS], "0")
    M[lab] = r
    r += 1
row_(ws, r, "TOTAL MEALS", [f"=SUM({c}{M['Breakfasts']}:{c}{M['Dinners']})" for c in COLS], "0", bold=True, size=12, height=26)
M["total"] = r
rowscale(ws, r, low_good=False)
r += 1
row_(ws, r, "Meals you pay for yourself (approx.)",
     [f"='Days & Flights'!{c}{D['Hotel nights']}*3-{c}{M['total']}+3" for c in COLS], "0",
     label_note="Rough estimate: 3 meals per day on the ground (hotel nights + 1 day) minus included meals. Excludes in-flight meals.")
M["self"] = r
rowscale(ws, r)
r += 1
row_(ws, r, "Food extras",
     ["Gimbap making · BIFF Street food",
      "Shabu-shabu buffet · ramyeon making at Han River · kimchi making",
      "Kimbap making · 1 bottle of water per day",
      "Samgyetang at Tosokchon · kimbap making · strawberry picking · water",
      "Kimbap making · Gwangjang & Jagalchi markets",
      "Gimbap making · kimchi making · Hyanggoro Street food",
      "Kimchi making",
      "Nakamise Street snacks · Kuromon Ichiba Market · onsen dinner at Kawaguchi",
      "Takayama old town (home-made sake, snacks) · Nakamise Street · dinner in Matsumoto"], height=58)
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Terms
ws = ws_terms
setup(ws, "Terms & Shopping", "Compulsory shop stops, fines, deposits and what's thrown in.")
tour_header(ws, 5)
T = {}
r = FIRST
GR_STD = "Not stated on flyer (Golden Rama standard: see Shirakawago)"
section(ws, r, "Shopping"); r += 1
row_(ws, r, "Compulsory shop stops",
     ["Ginseng & Cosmetic · Red Pine & DFS · Grocery market",
      "Ginseng · Cosmetic · Red Pine · DFS · Lotte Premium Outlet · Cookies",
      "Ginseng · Cosmetic · DFS · Red Pine & Amethyst · Grocery",
      "Ginseng & Cosmetic · Red Pine & DFS",
      "Ginseng · Cosmetic · Red Pine · DFS",
      "National Ginseng Outlet · Cosmetic · Red Pine · DFS · food & souvenir supermarket",
      "Ginseng · Cosmetic · Red Pine · DFS",
      "None stated (Gotemba Premium Outlets visit is optional shopping)",
      "None stated (Gotemba Premium Outlets visit is optional shopping)"], height=58); T["shops"] = r; r += 1
row_(ws, r, "Number of shop stops", [5, 6, 5, 4, 4, 5, 4, 0, 0], '0;-0;"None"', is_input=True); T["n_shops"] = r
rowscale(ws, r); r += 1
row_(ws, r, "Fine for skipping a shop", [None, None, 1000000, None, 3000000, f"=200*{FX}", 4000000, None, None], '"Rp "#,##0',
     is_input=True, notes=[None, None, "Per person, per shop", None, "Per person", "USD 200 per person × exchange rate", "Per person", None, None]); T["fine"] = r; r += 1
section(ws, r, "Booking terms"); r += 1
row_(ws, r, "Minimum group size", ["20", "20 adults", "20 adults", "20 adults", "20 adults", "20 adults", "20", "20 adults", "20 adults"]); r += 1
row_(ws, r, "Non-refundable deposit", ["IDR 13 M + visa", "Not legible", "IDR 8 M (high season, Asia)", "Not stated", "IDR 10 M (tour < 30 M)", GR_STD,
                                       "IDR 10 M (tour < 30 M)", GR_STD, "Min. IDR 15 M + visa"], height=44); r += 1
row_(ws, r, "Final payment due", ["1 month before", "Not legible", "30 days before", "Not stated", "21 days (low) / 30 days (peak) before", GR_STD,
                                  "21 days (low) / 30 days (peak) before", GR_STD, "14 days before"], height=44); r += 1
row_(ws, r, "Cancellation charges", ["Deposit forfeited", "Not legible", "50% at 45–30 days · 75% at 30–20 · 100% ≤19", "Not stated",
                                     "80% at 45–30 working days · 100% ≤29", GR_STD, "80% at 45–30 working days · 100% ≤29", GR_STD,
                                     "Deposit forfeited · 75% at 30–15 days · 100% <14 days"], height=48); r += 1
row_(ws, r, "Visa fallback", ["–", "–", "–", "–", "–", "Individual visa IDR 1.1 M (10 working days) / 1.75 M (5 days) if not eligible for group visa", "–",
                              "Regular passport: visa Rp 2.1 M instead of the e-passport waiver", "Regular passport: visa Rp 2.1 M instead of the e-passport waiver"], height=58); r += 1
section(ws, r, "Included extras"); r += 1
row_(ws, r, "Bonuses", ["Group travel insurance", "Travel SIM · free cabin suitcase · insurance", "Travel SIM · water · Jakarta airport handling · free group visa",
                        "Mineral water", "Insurance · Lotte World (entry implied, confirm)", "Travel insurance · group visa", "Free group visa · insurance",
                        "Travel insurance · kimono · Shinkansen ride", "Group travel insurance · 25 kg bag"], height=48); r += 1
row_(ws, r, "Tour leader from Jakarta", ["Yes", "Yes", "Yes", "Not stated", "Yes", "Not stated", "Yes", "Not stated", "Yes"]); r += 2
footnote(ws, r, "Wita and Rotama brochures share the same office footer and word-for-word terms, so they look like the same company group. Golden Rama's Korea and Golden Route flyers print few terms; "
         "its standard terms (Shirakawago brochure) are a min. IDR 15 M + visa deposit, full payment 14 days before, 75% charge at 30–15 days and 100% under 14 days. Confirm they apply.")
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Hidden Costs
ws = ws_hidden
setup(ws, "Hidden Costs",
      "What each tour does NOT cover, and roughly how much you'd spend on it yourself. Estimates use the yellow assumptions on the Notes sheet.")
tour_header(ws, 5, "Cost item")
HC = {}
STATUS_STYLE = {
    "Included": ("E3F4E4", "2E7D32"),
    "Extra": ("FFF1CC", "8A6100"),
    "Not included": ("FBE0E0", "B23B3B"),
    "Not stated": ("EDEDED", "555555"),
    "Only if": ("EEF2FA", "3B5998"),
}


def status_row(ws, r, label, vals, height=36):
    row_(ws, r, label, vals, height=height)
    for c, v in zip(COLS, vals):
        for key, (bg, ink) in STATUS_STYLE.items():
            if v.startswith(key):
                ws[f"{c}{r}"].fill = fill(bg)
                ws[f"{c}{r}"].font = f(10, True, ink)
                break


r = FIRST
section(ws, r, "A. Coverage check: who pays for what"); r += 1
SQ = "Included (Singapore Airlines)"
JP_VISA_TXT = "Extra · ~Rp 0.3M e-passport / Rp 2.1M regular"
JP_TIP_TXT = "Extra · JPY 500 + USD 2 per day"
coverage = [
    ("Airport tax & fuel surcharge", ["Extra · Rp 1.2M", "Extra · Rp 2.3M", "Included", "Included", "Included", "Extra · Rp 3.2M", "Included", "Included", "Included"]),
    ("Visa", ["Extra · Rp 1.15M", "Extra · Rp 1.15M", "Included (group visa)", "Extra · Rp 1.28M", "Extra · Rp 1.315M", "Included (group visa)",
              "Included (group visa)", JP_VISA_TXT, JP_VISA_TXT]),
    ("Tipping (guide, driver, tour leader)", ["Not stated · est. Rp 950k", "Extra · Rp 950k", "Extra · USD 50", "Extra · USD 56", "Extra · Rp 1.0M",
                                              "Not stated · est. Rp 950k", "Extra · Rp 900k", JP_TIP_TXT, JP_TIP_TXT]),
    ("PPN / VAT 1.1%", ["Extra", "Extra", "Extra (rate not stated)", "Extra", "Extra", "Extra", "Extra", "Included", "Included"]),
    ("Travel insurance", ["Included (group, ≤69 y)", "Included (up to USD 50k)", "Extra · Rp 600k (mandatory)", "Not stated", "Included (group, ≤69 y)",
                          "Included", "Included (Zurich, ≤65 y)", "Included", "Included (group, ≤69 y)"]),
    ("Checked baggage", ["Included · 20 kg", "Included (SQ fare; amount unreadable)", "Included · 25 kg", "Included (SQ fare; amount not stated)",
                         "Included (SQ fare, per airline rules)", "Not stated · low-cost airline, check", "Not stated · low-cost airline, check",
                         "Included (Malaysia Airlines fare; amount not stated)", "Included · 25 kg"]),
    ("Meals on the plane", [SQ, SQ, SQ, SQ, SQ, "Not included · low-cost airline", "Not included · low-cost airline",
                            "Included (Malaysia Airlines)", "Included (Malaysia Airlines)"]),
    ("Meals at destination", ["Not included · 6 meals", "Not included · 8 meals (no dinners)", "Not included · 10 meals (no dinners)", "Not included · 7 meals",
                              "Not included · 7 meals", "Not included · 8 meals", "Not included · 9 meals (breakfast only)", "Not included · 14 meals (no lunches)",
                              "Not included · 10 meals (no lunches)"]),
    ("Free day (no bus, no guide)", ["Included · every day guided", "Included · every day guided", "Not included · 1 day self-funded", "Not included · 1 day self-funded",
                                     "Included · every day guided", "Not included · 1 day self-funded", "Included · every day guided",
                                     "Not included · 1 day self-funded, no transport", "Not included · 1 day self-funded, no transport"]),
    ("Mobile data / SIM", ["Not included", "Included (travel SIM)", "Included (travel SIM)"] + ["Not included"] * 6),
    ("Hotel & airport porters", ["Not included", "Not included", "Not included (no porter)"] + ["Not included"] * 6),
    ("Optional tours", ["Not included"] * N),
    ("Excess baggage & customs duty", ["Not included"] * N),
    ("Single room", ["Only if solo · Rp 6.0M", "Only if solo · Rp 7.0M", "Only if solo · Rp 8.0M", "Only if solo · Rp 8.0M", "Only if solo · Rp 7.5M",
                     "Only if solo · Rp 3.5M", "Only if solo · Rp 3.0M", "Only if solo · Rp 8.0M", "Only if solo · Rp 6.0M"]),
    ("Fine for skipping a compulsory shop", ["Not stated", "Not stated", "Only if skipped · Rp 1M per shop", "Not stated (visits compulsory)", "Only if skipped · Rp 3M",
                                             "Only if skipped · USD 200", "Only if skipped · Rp 4M", "Included · no compulsory shops", "Included · no compulsory shops"]),
]
for lab, vals in coverage:
    status_row(ws, r, lab, vals)
    r += 1

section(ws, r, "B. Already counted in the all-in price (Price sheet)"); r += 1
for lab, key in [("Airport tax & fuel", "tax"), ("Visa", "visa"), ("Tipping", "tip"),
                 ("Mandatory insurance", "ins"), ("PPN / VAT", "ppn"), ("Discount", "disc")]:
    row_(ws, r, lab, [f"=Price!{c}{P[key]}" for c in COLS], IDR)
    HC[key] = r
    r += 1
row_(ws, r, "Extras on top of the list price", [f"=SUM({c}{HC['tax']}:{c}{HC['disc']})" for c in COLS], IDR, bold=True)
HC["counted"] = r
rowscale(ws, r)
r += 1

section(ws, r, "C. Value NOT covered: estimated extra spend"); r += 1
row_(ws, r, "Meals you buy at the destination", [f"=Meals!{c}{M['self']}*{A_MEAL}" for c in COLS], IDR,
     label_note="Self-paid meals (Meals sheet) × cost per meal (Notes sheet).")
HC["meals"] = r; r += 1
row_(ws, r, "Free-day spending", [f"='Days & Flights'!{c}{D['Free days (no bus / guide)']}*{A_FREE}" for c in COLS], IDR,
     label_note="Free days × spending per free day (Notes sheet).")
HC["free"] = r; r += 1
row_(ws, r, "Mobile data / eSIM", [f"={A_SIM}", 0, 0] + [f"={A_SIM}"] * 6, IDR,
     notes=[None, "Travel SIM included", "Travel SIM included"] + [None] * 6)
HC["sim"] = r; r += 1
row_(ws, r, "Travel insurance (not stated)", [0, 0, 0, f"={A_INS}", 0, 0, 0, 0, 0], IDR,
     notes=[None, None, "Rp 600k mandatory insurance already counted in the all-in price", "Not stated in brochure: ask Panorama"] + [None] * 5)
HC["ins_extra"] = r; r += 1
row_(ws, r, "Meals on the plane", [0, 0, 0, 0, 0, f"={A_LCC_MEAL}", f"={A_LCC_MEAL}", 0, 0], IDR,
     notes=[None] * 5 + ["Low-cost airline: meals usually paid", "Low-cost airline: meals usually paid", None, None])
HC["lcc_meal"] = r; r += 1
row_(ws, r, "ESTIMATED HIDDEN COSTS", [f"=SUM({c}{HC['meals']}:{c}{HC['lcc_meal']})" for c in COLS], IDR, bold=True, size=12, height=28)
HC["hidden"] = r
rowscale(ws, r)
r += 1

section(ws, r, "D. True trip cost per adult"); r += 1
row_(ws, r, "All-in price (Price sheet)", [f"=Price!{c}{P['allin']}" for c in COLS], IDR)
HC["allin"] = r; r += 1
row_(ws, r, "+ Estimated hidden costs", [f"={c}{HC['hidden']}" for c in COLS], IDR)
r += 1
row_(ws, r, "TRUE TRIP COST", [f"={c}{HC['allin']}+{c}{HC['hidden']}" for c in COLS], IDR, bold=True, size=13, height=30)
HC["true"] = r
rowscale(ws, r)
r += 1
row_(ws, r, "True cost rank (1 = cheapest)", [f"=RANK({c}{HC['true']},$B${HC['true']}:${LAST}${HC['true']},1)" for c in COLS], "0", bold=True)
HC["rank"] = r; r += 1
row_(ws, r, "True cost per day", [f"={c}{HC['true']}/'Days & Flights'!{c}{D['Total days']}" for c in COLS], IDR_M)
HC["per_day"] = r
rowscale(ws, r)
r += 1
row_(ws, r, "Hidden costs as % of all-in", [f"={c}{HC['hidden']}/{c}{HC['allin']}" for c in COLS], PCT)
HC["pct"] = r
rowscale(ws, r)
r += 1
row_(ws, r, "Gap to cheapest 7–8 day Korea tour",
     [f"={c}{HC['true']}-MIN($B${HC['true']}:${KR_FULL[-1]}${HC['true']})" for c in KR_FULL] + ["n/a (5-day trip)", "n/a (Japan)", "n/a (Japan)"], IDR,
     label_note="Compared with the cheapest of the six 7–8 day Korea tours. Rotama (5 days) and the Japan tours are different products.")
r += 1
row_(ws, r, "Gap between the two Japan tours", ["–"] * 7 + [f"={JP1}{HC['true']}-{JP2}{HC['true']}", 0], IDR,
     label_note="How much more the Golden Route costs than Shirakawago, in true trip cost.")
r += 1

section(ws, r, "E. Risks: only if they happen (not added above)"); r += 1
row_(ws, r, "Discount sold out", [0, 3000000, 0, 0, 0, 0, 0, 0, 0], IDR, is_input=True,
     notes=[None, "The Rp 3M discount has a limited quota"] + [None] * 7)
HC["risk1"] = r; r += 1
row_(ws, r, "Checked bag not in group fare", [0, 0, 0, 0, 0, f"={A_LCC_BAG}", f"={A_LCC_BAG}", 0, 0], IDR,
     notes=[None] * 5 + ["\"Per airline rules\" on a low-cost carrier", "\"Bagasi sesuai ketentuan airlines\" on a low-cost carrier", None, None])
r += 1
row_(ws, r, "Lotte World entry not included", [0, 0, 0, 0, f"={A_LOTTE}", 0, 0, 0, 0], IDR,
     notes=[None] * 4 + ["Brochure implies entry is included: confirm"] + [None] * 4)
r += 1
row_(ws, r, "Visa: group visa refused / no e-passport", [0, 0, 0, 0, 0, 1100000, 0, f"={JP_VISA_REG}-{JP_VISA}", f"={JP_VISA_REG}-{JP_VISA}"], IDR, is_input=True,
     notes=[None] * 5 + ["Individual visa IDR 1.1 M (normal, 10 working days); 1.75 M express", None,
                         "Regular-passport visa instead of the e-passport waiver (Notes sheet)", "Regular-passport visa instead of the e-passport waiver (Notes sheet)"])
r += 1
row_(ws, r, "Tipping higher than estimate", ["Unknown: ask Aviatour", "–", "–", "–", "–", "Unknown: ask Golden Rama", "–", "–", "–"], height=32)
r += 1
row_(ws, r, "WORST CASE (true cost + risks)", [f"={c}{HC['true']}+SUM({c}{HC['risk1']}:{c}{r - 2})" for c in COLS], IDR, bold=True, height=26)
HC["worst"] = r
rowscale(ws, r)
r += 2
footnote(ws, r, "Not estimated because they depend on you: shopping, optional tours, excess baggage, single room, porter tips and drinks. Every operator excludes these, so they don't change the ranking. "
         "Change the yellow assumptions on the Notes sheet (meal cost, free-day spending, eSIM, insurance, exchange rates) to match your own habits. Japan prices for meals and transport can run a little higher than Korea.")
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Sightseeing
ws = ws_sight
setup(ws, "Sightseeing: What Each Tour Visits",
      "Facts only. ✓ = included (counted) · Photo stop = drive-by or photo only · – = not included. See 'Sightseeing Opinion' for the subjective view.")
tour_header(ws, 5, "Attraction / experience")
S = {}
YES, PH, NO = "✓", "Photo stop", "–"
K = [NO, NO]  # the two Japan columns on a Korea row
matrix = [
    ("Busan", None),
    ("Gamcheon Culture Village", [YES, YES, YES, YES, YES, NO, NO] + K),
    ("BIFF Street / Square", [YES, YES, YES, YES, YES, NO, NO] + K),
    ("Haedong Yonggungsa Temple", [YES, NO, YES, YES, YES, NO, NO] + K),
    ("Haeundae Sky Capsule Train", ["✓ (or Beach Train)", YES, NO, YES, NO, NO, NO] + K),
    ("Haeundae Beach & The Bay 101", [NO, NO, NO, NO, YES, NO, NO] + K),
    ("Cheongsapo Station", [YES, NO, NO, NO, NO, NO, NO] + K),
    ("Oryukdo Skywalk", [NO, YES, NO, NO, YES, NO, NO] + K),
    ("Jagalchi Fish Market", [NO, YES, NO, NO, YES, NO, NO] + K),
    ("Gwangandaegyo Bridge", [NO, NO, NO, PH, NO, NO, NO] + K),
    ("Korea: spring flowers", None),
    ("Jinhae cherry blossom", [NO, "✓ (8 Apr)", NO, NO, "✓ (28 Mar)", NO, NO] + K),
    ("Yeouido cherry blossom (Seoul)", [YES, NO, NO, NO, NO, NO, NO] + K),
    ("Maehwa (plum) Village", [NO, NO, NO, YES, NO, NO, NO] + K),
    ("Gurye Sansuyu Village", [NO, NO, NO, YES, NO, NO, NO] + K),
    ("Korea: Jeonju & countryside", None),
    ("Jeonju Hanok Village", [YES, NO, NO, "✓ + overnight", NO, NO, NO] + K),
    ("Gyeonggijeon Shrine", [YES, NO, NO, NO, NO, NO, NO] + K),
    ("Jeonju Cathedral", [PH, NO, NO, PH, NO, NO, NO] + K),
    ("Jaman Mural Village", [YES, NO, NO, NO, NO, NO, NO] + K),
    ("Nami Island", [NO, YES, YES, NO, NO, YES, NO] + K),
    ("Suwon Hwaseong Fortress (UNESCO)", [NO, NO, NO, NO, NO, YES, NO] + K),
    ("Strawberry picking", [NO, NO, NO, YES, NO, NO, NO] + K),
    ("Korea: Seoul & Incheon", None),
    ("Gyeongbokgung Palace", [YES, "✓ in hanbok", "✓ in hanbok", YES, "✓ in hanbok", "✓ in hanbok", YES] + K),
    ("The Blue House", [PH, NO, NO, NO, PH, PH, NO] + K),
    ("Gwanghwamun Square", [NO, NO, NO, NO, YES, NO, NO] + K),
    ("Gwangjang Market", [NO, NO, NO, NO, YES, NO, NO] + K),
    ("Eunpyeong Hanok Village", [NO, NO, NO, NO, YES, YES, NO] + K),
    ("National Folk Museum", [NO, NO, NO, NO, NO, PH, YES] + K),
    ("Cheonggyecheon Stream", [NO, NO, NO, NO, NO, YES, NO] + K),
    ("Starfield Library (COEX)", [YES, YES, NO, YES, YES, YES, YES] + K),
    ("Lotte World", [NO, NO, NO, NO, YES, NO, NO] + K),
    ("N Seoul Tower", ["✓ cable car (outside view)", NO, NO, "✓ cable car", NO, "✓ by electric vehicle", YES] + K),
    ("Love Lock area", [YES, NO, NO, YES, NO, NO, YES] + K),
    ("Han River Park", ["(see Yeouido)", YES, NO, NO, NO, NO, YES] + K),
    ("Myeongdong", [YES, YES, YES, YES, YES, YES, YES] + K),
    ("Hongdae", [YES, NO, NO, NO, "✓ free time", NO, NO] + K),
    ("Hyanggoro Street", [NO, NO, NO, NO, NO, YES, NO] + K),
    ("Seongsu (\"Brooklyn of Seoul\")", [NO, YES, NO, YES, NO, NO, YES] + K),
    ("Dongdaemun Market", [NO, NO, YES, YES, NO, YES, YES] + K),
    ("Seaweed Museum", [NO, NO, NO, YES, NO, NO, NO] + K),
    ("Samgyetang at Tosokchon", [NO, NO, NO, YES, NO, NO, NO] + K),
    ("Songwol-dong Fairy Tale Village", [NO, NO, NO, NO, NO, NO, YES] + K),
    ("Inspire Aurora Square", [NO, NO, NO, NO, NO, NO, YES] + K),
    ("Japan: Tokyo", None),
    ("Tokyo Skytree", [NO] * 7 + [PH, NO]),
    ("Asakusa Kannon Temple (Senso-ji)", [NO] * 7 + [YES, YES]),
    ("Nakamise Street", [NO] * 7 + [YES, YES]),
    ("Shibuya Crossing & Hachiko", [NO] * 7 + [YES, NO]),
    ("Odaiba", [NO] * 7 + [NO, YES]),
    ("Japan: Mt Fuji area & Japan Alps", None),
    ("Iyashi no Sato (thatched village)", [NO] * 7 + [YES, NO]),
    ("Gotemba Premium Outlets", [NO] * 7 + ["Shopping", "Shopping"]),
    ("Mt Fuji 5th Station", [NO] * 7 + ["✓ (weather permitting)", NO]),
    ("Oshino Hakkai", [NO] * 7 + [YES, YES]),
    ("Shirakawago (gassho-zukuri village, UNESCO)", [NO] * 7 + [NO, YES]),
    ("Takayama Old Town (Edo-era streets)", [NO] * 7 + [NO, YES]),
    ("Japan: Kyoto & Osaka", None),
    ("Arashiyama Bamboo Forest", [NO] * 7 + [YES, NO]),
    ("Kiyomizu-dera Temple (UNESCO)", [NO] * 7 + [NO, YES]),
    ("Fushimi Inari Shrine", [NO] * 7 + [YES, YES]),
    ("Osaka Castle", [NO] * 7 + [PH, NO]),
    ("Kuromon Ichiba Market", [NO] * 7 + [YES, NO]),
    ("Shinsaibashi", [NO] * 7 + [YES, YES]),
    ("Hands-on experiences", None),
    ("Traditional dress", ["✓ hanbok (Jeonju)", "✓ hanbok (Gyeongbok)", "✓ hanbok (Gyeongbok)", "✓ hanbok (Jeonju)", "✓ hanbok (Gyeongbok)",
                           "✓ hanbok (Gyeongbok)", "✓ hanbok", "✓ kimono", NO]),
    ("Kimbap making", [YES, NO, YES, YES, YES, YES, NO, NO, NO]),
    ("Kimchi making", [NO, YES, NO, NO, NO, YES, YES, NO, NO]),
    ("Ramyeon making", [NO, YES, NO, NO, NO, NO, NO, NO, NO]),
    ("Bullet train ride", ["✓ KTX", NO, NO, NO, "✓ KTX", NO, NO, "✓ Shinkansen", NO]),
    ("Yukata & onsen", [NO] * 7 + ["✓ (if possible)", NO]),
    ("Free day", [NO, NO, "Free day", "Free day", NO, "Free day", NO, "Free day (Tokyo)", "Free day (Tokyo)"]),
]
r = FIRST
first = r
zebra = False
for lab, vals in matrix:
    if vals is None:
        section(ws, r, lab)
        zebra = False
    else:
        row_(ws, r, lab, vals, zebra=zebra, height=20)
        for c, v in zip(COLS, vals):
            cell = ws[f"{c}{r}"]
            if v.startswith("✓"):
                cell.font = f(11, True, "2E7D32")
                cell.fill = fill("EAF5EA")
            elif v == PH:
                cell.font = f(10, False, "8A6100", italic=True)
            elif v == NO:
                cell.font = f(11, False, "C0C0C0")
            else:
                cell.font = f(10, False, MUTED, italic=True)
        zebra = not zebra
    r += 1
last = r - 1
section(ws, r, "Counts"); r += 1
row_(ws, r, "Sights & experiences included", [f'=COUNTIF({c}{first}:{c}{last},"✓*")' for c in COLS], "0", bold=True, size=12, height=26)
S["count"] = r
rowscale(ws, r, low_good=False)
r += 1
row_(ws, r, "Photo stops / drive-bys", [f'=COUNTIF({c}{first}:{c}{last},"{PH}")' for c in COLS], "0")
r += 1
row_(ws, r, "Sights per guided day", [f"={c}{S['count']}/'Days & Flights'!{c}{D['Guided touring days']}" for c in COLS], "0.0")
S["per_day"] = r
rowscale(ws, r, low_good=False)
r += 2
footnote(ws, r, "Counts include hands-on experiences but exclude shop stops and free days. Seoul cherry blossom is counted under Yeouido, not again under Han River Park.")
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Sightseeing Opinion
ws = ws_op
setup(ws, "Sightseeing: Subjective View",
      "Opinion, not fact. Scores are out of 5. Change any blue score and the stars, averages and ranking update. The Japan tours are scored on their own merits.")
tour_header(ws, 5, "Criterion")
O = {}
scores = [
    ("Variety of sights", [5, 4, 2, 5, 4, 3, 3, 5, 4]),
    ("Cherry blossom chance", [4, 3, 1, 1, 5, 1, 0, 3, 4]),
    ("Culture & tradition", [5, 3, 3, 5, 4, 4, 3, 5, 5]),
    ("Nature & scenery", [4, 4, 3, 5, 4, 3, 2, 5, 4]),
    ("Hands-on / fun", [3, 5, 2, 4, 4, 4, 3, 4, 1]),
    ("Low shopping pressure", [3, 2, 2, 4, 3, 2, 3, 5, 5]),
    ("Uniqueness of itinerary", [3, 4, 2, 5, 4, 3, 3, 4, 5]),
]
r = FIRST
section(ws, r, "Scores (1–5)"); r += 1
s_first = r
for lab, vals in scores:
    row_(ws, r, lab, vals, "0", is_input=True,
         notes=[None, None, None, "Plum & sansuyu blossoms instead: 4/5 for spring flowers", None, "Mid-March: before cherry blossom", "November: no blossoms",
                "Tokyo's first blooms usually open around 20–25 Mar: early bloom possible",
                "30 Mar / 03 Apr departures fall in the usual Kyoto & Tokyo peak; 23/24 Mar may be early"] if lab == "Cherry blossom chance" else None)
    O[lab] = r
    r += 1
s_last = r - 1
row_(ws, r, "AVERAGE SCORE", [f"=AVERAGE({c}{s_first}:{c}{s_last})" for c in COLS], "0.0", bold=True, size=12, height=26)
O["avg"] = r
rowscale(ws, r, low_good=False)
r += 1
row_(ws, r, "Rank (1 = best)", [f"=RANK({c}{O['avg']},$B${O['avg']}:${LAST}${O['avg']},0)" for c in COLS], "0", bold=True)
O["rank"] = r
r += 1
section(ws, r, "As stars"); r += 1
for lab, _ in scores:
    row_(ws, r, lab, [f'=REPT("★",{c}{O[lab]})&REPT("☆",5-{c}{O[lab]})' for c in COLS], size=13)
    for c in COLS:
        ws[f"{c}{r}"].font = f(13, False, "D4A017")
    r += 1
section(ws, r, "In a nutshell"); r += 1
row_(ws, r, "Feels like",
     ["A well-paced \"best of Korea\" sampler",
      "A romantic spring trip with plenty of retail time",
      "A no-frills sampler: price comes first",
      "A slower, experiential spring trip out of the cities",
      "A comfortable, Busan-focused cherry blossom trip with a playful Seoul end",
      "A budget Seoul-area tour with a dash of history",
      "A quick Seoul getaway, not a full Korea tour",
      "Japan's classic first-timer Golden Route: Tokyo → Fuji → Kyoto → Osaka",
      "A short Japan loop: Kyoto, the Japan Alps villages, then Tokyo"], height=48)
r += 1
row_(ws, r, "Strengths",
     ["Coastal Busan, a full Jeonju day, Yeouido blossoms, Namsan cable car, Hongdae",
      "Jinhae, Oryukdo Skywalk, Jagalchi, Nami Island, hanbok at Gyeongbok, 3 food activities",
      "Must-sees at the lowest price; a free day",
      "Plum & sansuyu villages, hanok overnight, strawberries, N Seoul Tower, fewest shops",
      "Best-timed Jinhae, fullest Busan, Gwangjang Market, Eunpyeong Hanok, Lotte World",
      "Suwon Fortress (UNESCO), Nami, Eunpyeong Hanok, hanbok at Gyeongbok, gimbap & kimchi; direct flights",
      "Aurora Square, Fairy Tale Village, Folk Museum, direct flights",
      "Mt Fuji, Oshino Hakkai, Arashiyama, Fushimi Inari, Shibuya, Asakusa, Shinkansen, kimono; no compulsory shops",
      "Shirakawago & Takayama, Kiyomizu-dera & Fushimi Inari, Oshino Hakkai, Asakusa; best blossom timing; 25 kg bags; no compulsory shops"], height=70)
r += 1
row_(ws, r, "Weaknesses",
     ["KTX transfer right after the overnight flight; tower outside view only",
      "Heaviest shopping; no Jeonju or N Seoul Tower; Jinhae timing late",
      "Thinnest programme (~9 sights); no blossoms; hotel in Anyang",
      "No cherry blossom; busy first Busan day; floor bedding in Jeonju",
      "No Nami, Jeonju or N Seoul Tower; Lotte World takes most of a day",
      "No Busan; mid-March, no blossoms; hotels possibly in Incheon; USD 200 shop fine",
      "No Busan or countryside; date already passed; different product",
      "Breakfast-only most days; 8 h KL layover; 4 hotel changes; Tokyo free day without transport",
      "Only 4 hotel nights; 5 meals included; no Mt Fuji 5th Station, kimono or Shinkansen; 05:50 arrival & overnight flight home"], height=70)
ws.freeze_panes = f"B{FIRST}"

# ---------------------------------------------------------------- Summary
ws = ws_sum
setup(ws, "Korea & Japan Tour Comparison: 9 Packages",
      "Side-by-side summary. Every number here is linked to the detail sheets, so edits there flow through. The two Golden Rama JP tours are Japan tours; Rotama's date has passed.")
tour_header(ws, 5)
r = FIRST
section(ws, r, "The trip"); r += 1
row_(ws, r, "Departure", [f"='Days & Flights'!{c}{D['Departure']}" for c in COLS], height=32); r += 1
row_(ws, r, "Days / hotel nights", [f"='Days & Flights'!{c}{D['Total days']}&\"D / \"&'Days & Flights'!{c}{D['Hotel nights']}&\"N\"" for c in COLS]); r += 1
row_(ws, r, "Guided touring days", [f"='Days & Flights'!{c}{D['Guided touring days']}" for c in COLS], "0"); r += 1
row_(ws, r, "Places", ["Busan · Jeonju · Seoul", "Busan · Jinhae · Nami · Seoul", "Busan · Nami · Seoul", "Busan · Maehwa · Gurye · Jeonju · Seoul", "Busan · Jinhae · Seoul",
                       "Nami · Seoul · Suwon · Gyeonggi / Incheon", "Seoul area only", "Tokyo · Mt Fuji · Toyohashi · Kyoto · Osaka",
                       "Osaka · Kyoto · Gifu · Shirakawago · Takayama · Matsumoto · Tokyo"], height=44); r += 1
row_(ws, r, "Airline", [f"='Days & Flights'!{c}{D['Airline']}" for c in COLS], height=32); r += 1
row_(ws, r, "Routing", [f"='Days & Flights'!{c}{D['Routing']}" for c in COLS], height=48); r += 1
row_(ws, r, "Transit time (out + back)", [f"='Days & Flights'!{c}{D['transit']}" for c in COLS], DUR + ';;"None (direct)"', bold=True)
rowscale(ws, r); r += 1
row_(ws, r, "Transit airport", [f"='Days & Flights'!{c}{D['Transit airport']}" for c in COLS], height=32); r += 1
row_(ws, r, "Season", [f"='Days & Flights'!{c}{D['Season']}" for c in COLS], height=86); r += 1

section(ws, r, "Money"); r += 1
row_(ws, r, "List price (adult twin)", [f"=Price!{c}{P['Adult twin share']}" for c in COLS], IDR); r += 1
row_(ws, r, "ALL-IN PRICE PER ADULT", [f"=Price!{c}{P['allin']}" for c in COLS], IDR, bold=True, size=13, height=30)
rowscale(ws, r); r += 1
row_(ws, r, "Price rank (1 = cheapest)", [f"=Price!{c}{P['rank']}" for c in COLS], "0"); r += 1
row_(ws, r, "Cost per day", [f"=Price!{c}{P['per_day']}" for c in COLS], IDR_M)
rowscale(ws, r); r += 1
row_(ws, r, "Single supplement", [f"=Price!{c}{P['Single supplement']}" for c in COLS], IDR)
rowscale(ws, r); r += 1
row_(ws, r, "Estimated hidden costs", [f"='Hidden Costs'!{c}{HC['hidden']}" for c in COLS], IDR)
rowscale(ws, r); r += 1
row_(ws, r, "TRUE TRIP COST (all-in + hidden)", [f"='Hidden Costs'!{c}{HC['true']}" for c in COLS], IDR, bold=True, size=13, height=30)
rowscale(ws, r); r += 1
row_(ws, r, "True cost rank (1 = cheapest)", [f"='Hidden Costs'!{c}{HC['rank']}" for c in COLS], "0"); r += 1

section(ws, r, "Comfort"); r += 1
row_(ws, r, "Hotel class", [f"=Hotels!{c}{H['Hotel class']}" for c in COLS], height=32); r += 1
row_(ws, r, "Hotel nights by city", [f"=Hotels!{c}{H['Nights by city']}" for c in COLS], height=44); r += 1
row_(ws, r, "Hotel ranking (1 = best)", [f"=Hotels!{c}{H['rank']}" for c in COLS], "0")
rowscale(ws, r); r += 1
row_(ws, r, "Meals included", [f"=Meals!{c}{M['total']}" for c in COLS], "0", bold=True)
rowscale(ws, r, low_good=False); r += 1
row_(ws, r, "Checked baggage", [f"='Days & Flights'!{c}{D['Checked baggage']}" for c in COLS], height=32); r += 1
row_(ws, r, "Compulsory shop stops", [f"=Terms!{c}{T['n_shops']}" for c in COLS], '0;-0;"None"')
rowscale(ws, r); r += 1

section(ws, r, "Sightseeing"); r += 1
row_(ws, r, "Sights & experiences", [f"=Sightseeing!{c}{S['count']}" for c in COLS], "0", bold=True)
rowscale(ws, r, low_good=False); r += 1
row_(ws, r, "Subjective score (out of 5)", [f"='Sightseeing Opinion'!{c}{O['avg']}" for c in COLS], "0.0")
rowscale(ws, r, low_good=False); r += 1
r += 1

section(ws, r, "Bottom line"); r += 1
picks = [
    ("Lowest cost, 7-day Korea", "Golden Rama Korea (no Busan, low-cost airline) · Obaja (with Busan, Singapore Airlines)"),
    ("Most for the money", "Panorama: 8 days, 14 meals, city-centre hotels"),
    ("Best hotels", "Wita (only 4★) · Panorama (city centre + hanok night)"),
    ("Jinhae / Busan cherry blossom", "Wita (28 Mar, best timing)"),
    ("Seoul cherry blossom, lower price", "Aviatour (Yeouido, 9 Apr)"),
    ("Most relaxed flight home", "Golden Rama Korea (15:20, direct) · Bayu Buana (11:05)"),
    ("Least time in transit", "Golden Rama Korea & Rotama (direct) · Obaja (2 h 55 m) · others via Singapore ~4–4.5 h · Japan via Kuala Lumpur 8–10 h"),
    ("Japan: cherry blossom & cheaper", "Golden Rama JP Shirakawago (30 Mar or 03 Apr departure): Kyoto, Shirakawago, Takayama, Tokyo; but only 4 hotel nights and 5 meals"),
    ("Japan: more nights & Mt Fuji", "Golden Rama JP Golden Route: 6 nights, Mt Fuji 5th Station, kimono, Shinkansen; highest price, mid-March (early for blossoms)"),
    ("Overall without cherry blossom", "Panorama"),
]
for lab, txt in picks:
    ws[f"A{r}"] = lab
    ws[f"A{r}"].font = f(11, True, NAVY)
    ws[f"A{r}"].fill = fill(CREAM)
    ws[f"A{r}"].alignment = WRAP_L
    ws[f"A{r}"].border = BORDER
    ws.merge_cells(f"B{r}:{LAST}{r}")
    ws[f"B{r}"] = txt
    ws[f"B{r}"].font = f(11, True, BLOSSOM)
    ws[f"B{r}"].alignment = WRAP_L
    for c in COLS:
        ws[f"{c}{r}"].border = BORDER
    ws.row_dimensions[r].height = 22
    r += 1
r += 1
footnote(ws, r, "Before booking: confirm the agents' handwritten quotes in writing; ask Aviatour and Golden Rama Korea for tipping, Bayu Buana for hotel names and page 3, Wita about the Busan routing and Lotte World ticket, "
         "Golden Rama for hotel names and whether its standard terms apply to the sale flyers, and Rotama for a new date (11 Nov has passed).")
ws.freeze_panes = f"B{FIRST}"

# Print setup
for w in wb.worksheets:
    w.page_setup.orientation = "landscape"
    w.page_setup.fitToWidth = 1
    w.page_setup.fitToHeight = 0
    w.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print("saved", OUT)
