"""Builds output/hotel_group_model.xlsx from the files in data/.
Every result in the workbook is an Excel formula; the inputs are typed in blue,
links to another sheet in green.
Step 1: KPIs. Step 2: Data, Mapping, Contract, P&L, Checks.
Step 3: Fixed assets (register, net book value, journal entry), Returns (working capital, days, ROCE).
Step 4: Due diligence (adjusted EBITDA, net debt and debt-like items, the multiple, the price bridge).
Step 5: Budget (2026 budget and forecast from real economic data; the variance split into volume and price)."""
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BLUE = Font(name="Arial", size=10, color="0000FF")
BLACK = Font(name="Arial", size=10)
GREEN = Font(name="Arial", size=10, color="008000")
RED_BOLD = Font(name="Arial", size=10, bold=True, color="C00000")
BOLD = Font(name="Arial", size=10, bold=True)
TITLE = Font(name="Arial", size=13, bold=True)
NOTE = Font(name="Arial", size=9, italic=True, color="555555")
HEAD_FILL = PatternFill("solid", start_color="DCEBF1")
TOP = Border(top=Side(style="thin"))

EUR = '€#,##0;(€#,##0);"-"'
EUR2 = '€#,##0.00;(€#,##0.00);"-"'
NUM = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'


def read_hotels(path="data/hotels.csv"):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def build_kpis(ws, hotels):
    ws["A1"] = "Step 1 · Hotel KPIs, 2025 (made-up hotels)"
    ws["A1"].font = TITLE
    ws["A2"] = "Blue = input you can change. Black = formula. Group KPIs: add up first, then divide."
    ws["A2"].font = NOTE

    heads = ["Hotel", "Location", "Rooms", "Days open", "Occupancy", "ADR (€)",
             "Available room-nights", "Sold room-nights", "Rooms revenue (€)", "RevPAR (€)"]
    for c, h in enumerate(heads, start=1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font = BOLD
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    first = 5
    for i, h in enumerate(hotels):
        r = first + i
        ws.cell(r, 1, h["hotel"]).font = BLACK
        ws.cell(r, 2, h["location"]).font = BLACK
        ws.cell(r, 3, int(h["rooms"])).font = BLUE
        ws.cell(r, 4, int(h["days_open"])).font = BLUE
        ws.cell(r, 5, float(h["occupancy"])).font = BLUE
        ws.cell(r, 6, float(h["adr_eur"])).font = BLUE
        ws.cell(r, 7, f"=C{r}*D{r}")            # available room-nights
        ws.cell(r, 8, f"=G{r}*E{r}")            # sold room-nights
        ws.cell(r, 9, f"=H{r}*F{r}")            # rooms revenue
        ws.cell(r, 10, f"=IF(G{r}=0,0,I{r}/G{r})")  # RevPAR
    last = first + len(hotels) - 1
    g = last + 1  # group row

    ws.cell(g, 1, "Group").font = BOLD
    ws.cell(g, 2, "add up, then divide").font = NOTE
    ws.cell(g, 3, f"=SUM(C{first}:C{last})")
    ws.cell(g, 5, f"=IF(G{g}=0,0,H{g}/G{g})")   # group occupancy
    ws.cell(g, 6, f"=IF(H{g}=0,0,I{g}/H{g})")   # group ADR
    ws.cell(g, 7, f"=SUM(G{first}:G{last})")
    ws.cell(g, 8, f"=SUM(H{first}:H{last})")
    ws.cell(g, 9, f"=SUM(I{first}:I{last})")
    ws.cell(g, 10, f"=IF(G{g}=0,0,I{g}/G{g})")  # group RevPAR

    fmts = {3: NUM, 4: NUM, 5: PCT, 6: EUR, 7: NUM, 8: NUM, 9: EUR, 10: EUR2}
    for r in range(first, g + 1):
        for c, f in fmts.items():
            ws.cell(r, c).number_format = f
            if r == g:
                ws.cell(r, c).font = BOLD
                ws.cell(r, c).border = TOP
    ws.cell(g, 1).border = TOP
    ws.cell(g, 2).border = TOP

    # Comparison and checks
    c0 = g + 2
    ws.cell(c0, 1, "For comparison only (the wrong way)").font = BOLD
    ws.cell(c0 + 1, 1, "Simple average occupancy")
    ws.cell(c0 + 1, 5, f"=AVERAGE(E{first}:E{last})").number_format = PCT
    ws.cell(c0 + 2, 1, "Simple average ADR")
    ws.cell(c0 + 2, 6, f"=AVERAGE(F{first}:F{last})").number_format = EUR2

    k0 = c0 + 4
    ws.cell(k0, 1, "Checks (0 = pass)").font = BOLD
    ws.cell(k0 + 1, 1, "Group RevPAR − group occupancy × group ADR")
    ws.cell(k0 + 1, 10, f"=ROUND(J{g}-E{g}*F{g},6)").number_format = '0.000000'
    ws.cell(k0 + 2, 1, "Sum of hotel revenues − group revenue")
    ws.cell(k0 + 2, 10, f"=ROUND(SUMPRODUCT(C{first}:C{last},D{first}:D{last},E{first}:E{last},F{first}:F{last})-I{g},2)").number_format = '0.00'

    n0 = k0 + 4
    ws.cell(n0, 1, "Source: hotel numbers are made up (round numbers in a realistic range for Greece). "
                   "Formulas: available = rooms × days open; sold = available × occupancy; "
                   "revenue = sold × ADR; RevPAR = revenue ÷ available.").font = NOTE

    widths = {"A": 34, "B": 28, "C": 8, "D": 9, "E": 11, "F": 9, "G": 12, "H": 12, "I": 15, "J": 11}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[4].height = 30
    ws.freeze_panes = "C5"
    return {"first": first, "last": last, "group": g, "checks": (k0 + 1, k0 + 2)}


# ---------------------------------------------------------------- Step 2
PNL_LINES = [  # (label, kind) kind: "map" = SUMIFS from Data; others are formulas
    ("Rooms revenue", "map"), ("F&B and other revenue", "map"), ("Total revenue", "sum_rev"),
    ("Staff costs", "map"), ("Food and beverage cost", "map"), ("Utilities and energy", "map"),
    ("Sales and marketing", "map"), ("Repairs and maintenance", "map"), ("Other operating costs", "map"),
    ("Total operating costs", "sum_cost"), ("GOP (gross operating profit)", "gop"), ("GOP margin", "gop_m"),
    ("Management fee (as invoiced)", "map_fee"), ("EBITDA", "ebitda"), ("EBITDA margin", "ebitda_m"),
    ("Depreciation", "map"), ("EBIT", "ebit"), ("Share of group GOP", "gop_share"),
]
HOTELS = ["City", "Resort", "Island"]


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def head_row(ws, row, heads):
    for c, h in enumerate(heads, start=1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font = BOLD
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")


def build_data(ws, ledger):
    ws["A1"] = "Step 2 · The accounting export, 2025 (made up; one line per hotel and account)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Columns A–E are the export as received (blue). F–I are formulas: F counts this hotel+account so far, "
                "G flags a repeat, H looks up the P&L line, I is the amount used (0 for a duplicate).")
    ws["A2"].font = NOTE
    head_row(ws, 4, ["Line", "Hotel", "Account", "Account name", "Amount (€)",
                     "Count so far", "Duplicate?", "P&L line (from Mapping)", "Amount used (€)"])
    first = 5
    for i, r in enumerate(ledger):
        row = first + i
        ws.cell(row, 1, int(r["line"])).font = BLUE
        ws.cell(row, 2, r["hotel"]).font = BLUE
        ws.cell(row, 3, int(r["account"])).font = BLUE
        ws.cell(row, 4, r["account_name"]).font = BLUE
        ws.cell(row, 5, float(r["amount_eur"])).font = BLUE
        ws.cell(row, 6, f"=COUNTIFS($B${first}:B{row},B{row},$C${first}:C{row},C{row})")
        ws.cell(row, 7, f'=IF(F{row}>1,"DUPLICATE","")')
        ws.cell(row, 8, f'=IFERROR(INDEX(Mapping!$C$5:$C$19,MATCH(C{row},Mapping!$A$5:$A$19,0)),"UNMAPPED")').font = GREEN
        ws.cell(row, 9, f'=IF(G{row}="DUPLICATE",0,E{row})')
        ws.cell(row, 5).number_format = NUM
        ws.cell(row, 9).number_format = NUM
    last = first + len(ledger) - 1
    widths = {"A": 6, "B": 9, "C": 9, "D": 30, "E": 13, "F": 8, "G": 12, "H": 28, "I": 14}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[4].height = 30
    ws.freeze_panes = "A5"
    return first, last


def build_mapping(ws, mapping):
    ws["A1"] = "Step 2 · Mapping: which account feeds which P&L line"
    ws["A1"].font = TITLE
    ws["A2"] = "Every account in the export must appear here once. Blue = input you can change."
    ws["A2"].font = NOTE
    head_row(ws, 4, ["Account", "Account name", "P&L line"])
    for i, m in enumerate(mapping):
        r = 5 + i
        ws.cell(r, 1, int(m["account"])).font = BLUE
        ws.cell(r, 2, m["account_name"]).font = BLUE
        ws.cell(r, 3, m["pnl_line"]).font = BLUE
    for col, w in {"A": 9, "B": 32, "C": 28}.items():
        ws.column_dimensions[col].width = w


def build_contract(ws, terms):
    ws["A1"] = "Step 2 · Management agreement (made-up contract terms)"
    ws["A1"].font = TITLE
    head_row(ws, 4, ["Term", "Value", "Source / note"])
    t = {r["term"]: r for r in terms}
    rows = [("Base fee, % of total revenue", "base_fee_pct_of_revenue"),
            ("Incentive fee, % of GOP", "incentive_fee_pct_of_gop")]
    for i, (label, key) in enumerate(rows):
        r = 5 + i
        ws.cell(r, 1, label)
        c = ws.cell(r, 2, float(t[key]["value"]))
        c.font = BLUE
        c.number_format = PCT
        c.fill = PatternFill("solid", start_color="FFFF00")
        ws.cell(r, 3, t[key]["note"]).font = NOTE
        ws.cell(r, 3).alignment = Alignment(wrap_text=False)
    ws["A8"] = "Fee per contract = base % × total revenue + incentive % × GOP. Real contracts often use GOP after the base fee (adjusted GOP); this model uses plain GOP."
    ws["A8"].font = NOTE
    for col, w in {"A": 30, "B": 14, "C": 14, "D": 14, "E": 14, "F": 16}.items():
        ws.column_dimensions[col].width = w


def build_fee_parts(ws, prow):
    """Contract sheet, rows 10-13: the fee each hotel should pay under the contract, in its two parts."""
    ws["A10"] = "Fee per contract, in parts"
    ws["A10"].font = BOLD
    head_row(ws, 11, ["Hotel", "Total revenue (€)", "GOP (€)", "Base fee (€)", "Incentive fee (€)", "Fee per contract (€)"])
    for i, h in enumerate(HOTELS):
        r = 12 + i
        ws.cell(r, 1, h)
        for col, label in ((2, "Total revenue"), (3, "GOP (gross operating profit)")):
            c = ws.cell(r, col, f"=INDEX('P&L'!$B${prow[label]}:$D${prow[label]},MATCH($A{r},'P&L'!$B$3:$D$3,0))")
            c.font = GREEN
            c.number_format = EUR
        ws.cell(r, 4, f"=$B$5*B{r}").number_format = EUR
        ws.cell(r, 5, f"=$B$6*C{r}").number_format = EUR
        ws.cell(r, 6, f"=D{r}+E{r}").number_format = EUR


def build_pnl(ws, d_first, d_last):
    ws["A1"] = "Step 2 · Hotel P&L, 2025 (€)"
    ws["A1"].font = TITLE
    ws["A2"] = "Each mapped line is one SUMIFS over Data: amount used, where hotel = column head and P&L line = row label."
    ws["A2"].font = NOTE
    head_row(ws, 3, ["P&L line"] + HOTELS + ["Group"])
    rows = {}
    r = 4
    amt = f"Data!$I${d_first}:$I${d_last}"
    hot = f"Data!$B${d_first}:$B${d_last}"
    lin = f"Data!$H${d_first}:$H${d_last}"
    for label, kind in PNL_LINES:
        rows[label] = r
        ws.cell(r, 1, label)
        for j in range(4):
            col = 2 + j
            L = "BCDE"[j]
            if kind in ("map", "map_fee"):
                key = "Management fee" if kind == "map_fee" else label
                f = f'=SUMIFS({amt},{hot},{L}$3,{lin},"{key}")' if j < 3 else f"=SUM(B{r}:D{r})"
            elif kind == "sum_rev":
                f = f"={L}{rows['Rooms revenue']}+{L}{rows['F&B and other revenue']}"
            elif kind == "sum_cost":
                f = f"=SUM({L}{rows['Staff costs']}:{L}{rows['Other operating costs']})"
            elif kind == "gop":
                f = f"={L}{rows['Total revenue']}-{L}{rows['Total operating costs']}"
            elif kind == "gop_m":
                f = f"=IF({L}{rows['Total revenue']}=0,0,{L}{rows['GOP (gross operating profit)']}/{L}{rows['Total revenue']})"
            elif kind == "ebitda":
                f = f"={L}{rows['GOP (gross operating profit)']}-{L}{rows['Management fee (as invoiced)']}"
            elif kind == "ebitda_m":
                f = f"=IF({L}{rows['Total revenue']}=0,0,{L}{rows['EBITDA']}/{L}{rows['Total revenue']})"
            elif kind == "ebit":
                f = f"={L}{rows['EBITDA']}-{L}{rows['Depreciation']}"
            elif kind == "gop_share":
                f = f"=IF($E{rows['GOP (gross operating profit)']}=0,0,{L}{rows['GOP (gross operating profit)']}/$E{rows['GOP (gross operating profit)']})"
            c = ws.cell(r, col, f)
            c.number_format = PCT if (kind.endswith("_m") or kind == "gop_share") else EUR
            if kind in ("map", "map_fee") and j < 3:
                c.font = GREEN
        if kind in ("sum_rev", "sum_cost", "gop", "ebitda", "ebit"):
            for col in range(1, 6):
                ws.cell(r, col).font = BOLD
                ws.cell(r, col).border = TOP
        if kind.endswith("_m") or kind == "gop_share":
            ws.cell(r, 1).font = NOTE
        r += 1
    for col, w in {"A": 32, "B": 14, "C": 14, "D": 14, "E": 14}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B4"
    return rows


def build_checks(ws, d_first, d_last, prow, fa, dd, bud):
    ws["A1"] = "Step 2 · Checks before anyone sees the numbers"
    ws["A1"].font = TITLE
    ws["A2"] = "OK = passes. FLAG = needs action (a problem found and handled, or money to claim back)."
    ws["A2"].font = NOTE
    head_row(ws, 4, ["Check", "City", "Resort", "Island", "Group / result", "Status"])
    D = lambda c: f"Data!${c}${d_first}:${c}${d_last}"
    P = lambda col, label: f"'P&L'!{col}{prow[label]}"
    # 1. mapping complete + totals tie
    ws.cell(5, 1, "1a. Accounts in the export with no P&L line")
    ws.cell(5, 5, f'=COUNTIF({D("H")},"UNMAPPED")').number_format = NUM
    ws.cell(5, 6, '=IF(E5=0,"OK","FLAG")')
    ws.cell(6, 1, "1b. Export total (amounts used) − P&L total")
    ws.cell(6, 5, f"=ROUND(SUM({D('I')})-({P('E','Total revenue')}+{P('E','Total operating costs')}"
                  f"+{P('E','Management fee (as invoiced)')}+{P('E','Depreciation')}),2)").number_format = EUR
    ws.cell(6, 6, '=IF(ABS(E6)<0.5,"OK","FLAG")')
    # 2. duplicates
    ws.cell(7, 1, "2a. Duplicate lines found (removed from the totals)")
    ws.cell(7, 5, f'=COUNTIF({D("G")},"DUPLICATE")').number_format = NUM
    ws.cell(7, 6, '=IF(E7=0,"OK","FLAG")')
    ws.cell(8, 1, "2b. Amount removed as duplicate (€)")
    ws.cell(8, 5, f'=SUMIFS({D("E")},{D("G")},"DUPLICATE")').number_format = EUR
    ws.cell(9, 1, "2c. First duplicate: export line")
    ws.cell(9, 5, f'=IFERROR(INDEX({D("A")},MATCH("DUPLICATE",{D("G")},0)),"none")')
    # 3. rooms revenue tie-out with Step 1
    ws.cell(10, 1, "3. Rooms revenue: ledger − Step 1 KPIs (€)")
    for j, L in enumerate("BCD"):
        c = ws.cell(10, 2 + j, f"=ROUND({P(L,'Rooms revenue')}-KPIs!I{5 + j},2)")
        c.number_format = EUR
        c.font = GREEN
    ws.cell(10, 5, "=SUMPRODUCT(ABS(B10:D10))").number_format = EUR
    ws.cell(10, 6, '=IF(E10<0.5,"OK","FLAG")')
    # 4. management fee
    ws.cell(11, 1, "4a. Fee per contract (€)")
    ws.cell(12, 1, "4b. Fee as invoiced (€)")
    ws.cell(13, 1, "4c. Invoiced − contract: to claim back (€)")
    for j, L in enumerate("BCD"):
        col = 2 + j
        c = ws.cell(11, col, f"=Contract!$B$5*{P(L,'Total revenue')}+Contract!$B$6*{P(L,'GOP (gross operating profit)')}")
        c.number_format = EUR; c.font = GREEN
        c = ws.cell(12, col, f"={P(L,'Management fee (as invoiced)')}")
        c.number_format = EUR; c.font = GREEN
        ws.cell(13, col, f"=ROUND({L}12-{L}11,2)").number_format = EUR
    ws.cell(11, 5, "=SUM(B11:D11)").number_format = EUR
    ws.cell(12, 5, "=SUM(B12:D12)").number_format = EUR
    ws.cell(13, 5, "=SUM(B13:D13)").number_format = EUR
    ws.cell(13, 6, '=IF(SUMPRODUCT(ABS(B13:D13))<0.5,"OK","FLAG")')
    # 5. register depreciation = ledger depreciation
    ws.cell(14, 1, "5. Depreciation: fixed-asset register − ledger (€)")
    for j, L in enumerate("BCD"):
        c = ws.cell(14, 2 + j, f"=ROUND({FA}!G{fa['summary'][HOTELS[j]]}-{P(L,'Depreciation')},2)")
        c.number_format = EUR
        c.font = GREEN
    ws.cell(14, 5, "=SUMPRODUCT(ABS(B14:D14))").number_format = EUR
    ws.cell(14, 6, '=IF(E14<0.5,"OK","FLAG")')
    # 6. journal entry balances
    ws.cell(15, 1, "6. Journal entry: total debits − total credits (€)")
    c = ws.cell(15, 5, f"=ROUND({FA}!C{fa['je_total']}-{FA}!D{fa['je_total']},2)")
    c.number_format = EUR
    c.font = GREEN
    ws.cell(15, 6, '=IF(ABS(E15)<0.5,"OK","FLAG")')
    ws.cell(16, 1, "4d. EBITDA if the overcharge is recovered (€)")
    for j, L in enumerate("BCD"):
        c = ws.cell(16, 2 + j, f"={P(L,'EBITDA')}+{L}13")
        c.number_format = EUR
        c.font = GREEN
    ws.cell(16, 5, "=SUM(B16:D16)").number_format = EUR
    for r in (5, 6, 7, 10, 13, 14, 15):
        ws.cell(r, 6).font = BOLD
    # 7. reported EBITDA on the Due diligence sheet = P&L EBITDA
    ws.cell(17, 1, "7. Reported EBITDA: Due diligence − P&L (€)")
    for j, L in enumerate("BCD"):
        c = ws.cell(17, 2 + j, f"=ROUND({DD}!{L}{dd['reported']}-{P(L,'EBITDA')},2)")
        c.number_format = EUR
        c.font = GREEN
    ws.cell(17, 5, "=SUMPRODUCT(ABS(B17:D17))").number_format = EUR
    ws.cell(17, 6, '=IF(E17<0.5,"OK","FLAG")')
    # 8. adjusted EBITDA = reported (P&L) + adjustments taken from their sources (fee check 4c + the input rows)
    ws.cell(18, 1, "8. Adjusted EBITDA added up over the hotels − (P&L EBITDA + 4c + input adjustments) (€)")
    c = ws.cell(18, 5, f"=ROUND(SUM({DD}!B{dd['adjusted']}:D{dd['adjusted']})-({P('E','EBITDA')}+E13+SUM({DD}!D{dd['in_first']}:D{dd['in_last']})),2)")
    c.number_format = EUR
    c.font = GREEN
    ws.cell(18, 6, '=IF(ABS(E18)<0.5,"OK","FLAG")')
    # 9. budget variance: volume effect + price effect = rooms revenue variance
    v = bud["variance"]
    ws.cell(19, 1, "9. Budget: volume + price effects − rooms revenue variance (€)")
    for j, L in enumerate("BCD"):
        c = ws.cell(19, 2 + j, f"=ROUND(Budget!{L}{v['Volume effect (rooms revenue)']}+Budget!{L}{v['Price effect (rooms revenue)']}"
                               f"-Budget!{L}{v['Rooms revenue']},2)")
        c.number_format = EUR
        c.font = GREEN
    ws.cell(19, 5, "=SUMPRODUCT(ABS(B19:D19))").number_format = EUR
    ws.cell(19, 6, '=IF(E19<0.5,"OK","FLAG")')
    for r in (17, 18, 19):
        ws.cell(r, 6).font = BOLD
    ws["A21"] = ("Both problems flagged here were planted on purpose in the made-up data, to show that the checks work: "
                 "export line 40 repeats line 37 (Island electricity), and the City's operator invoiced the base fee at 4% instead of 3%.")
    ws["A21"].font = NOTE
    for col, w in {"A": 46, "B": 13, "C": 13, "D": 13, "E": 15, "F": 9}.items():
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- Step 3
FA = "'Fixed assets'"


def build_fixed_assets(ws, assets):
    ws["A1"] = "Step 3 · Fixed-asset register, net book value and the depreciation journal entry (made-up assets)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Depreciation per year = cost ÷ useful life (land: life 0 = never depreciated). Years in use = year end − first year + 1 "
                "(in use from 1 January). Depreciation so far = per year × years, never more than cost. Net book value = cost − depreciation so far.")
    ws["A2"].font = NOTE
    ws["A3"] = "Year end"
    ws["B3"] = 2025
    ws["B3"].font = BLUE
    head_row(ws, 5, ["Hotel", "Asset", "Cost (€)", "Useful life (years)", "In use from",
                     "Years in use", "Depreciation per year (€)", "Depreciation so far (€)", "Net book value (€)"])
    first = 6
    for i, a in enumerate(assets):
        r = first + i
        ws.cell(r, 1, a["hotel"]).font = BLUE
        ws.cell(r, 2, a["asset"]).font = BLUE
        ws.cell(r, 3, float(a["cost_eur"])).font = BLUE
        ws.cell(r, 4, int(a["useful_life_years"])).font = BLUE
        ws.cell(r, 5, int(a["in_use_from_year"])).font = BLUE
        ws.cell(r, 6, f"=$B$3-E{r}+1")
        ws.cell(r, 7, f"=IF(D{r}=0,0,C{r}/D{r})")
        ws.cell(r, 8, f"=MIN(G{r}*F{r},C{r})")
        ws.cell(r, 9, f"=C{r}-H{r}")
        for c in (3, 7, 8, 9):
            ws.cell(r, c).number_format = NUM
    last = first + len(assets) - 1

    s0 = last + 3  # summary by hotel
    ws.cell(s0 - 1, 1, "By hotel").font = BOLD
    head_row(ws, s0, ["Hotel", "", "Cost (€)", "", "", "", "Depreciation 2025 (€)", "Depreciation so far (€)", "Net book value (€)"])
    rng = lambda col: f"${col}${first}:${col}${last}"
    rows = {}
    for j, h in enumerate(HOTELS + ["Group"]):
        r = s0 + 1 + j
        rows[h] = r
        ws.cell(r, 1, h).font = BOLD if h == "Group" else BLACK
        for col in "CGHI":
            if h == "Group":
                f = f"=SUM({col}{s0 + 1}:{col}{s0 + 3})"
            else:
                f = f"=SUMIFS({rng(col)},{rng('A')},$A{r})"
            c = ws[f"{col}{r}"]
            c.value = f
            c.number_format = NUM
            if h == "Group":
                c.font = BOLD
                c.border = TOP

    j0 = rows["Group"] + 3  # journal entry
    ws.cell(j0 - 1, 1, "Journal entry, 31 Dec 2025: depreciation for the year (debits must equal credits)").font = BOLD
    head_row(ws, j0, ["Hotel", "Account", "Debit (€)", "Credit (€)"])
    r = j0 + 1
    for h in HOTELS:
        ws.cell(r, 1, h)
        ws.cell(r, 2, "7000 Depreciation expense (P&L)")
        ws.cell(r, 3, f"=G{rows[h]}").number_format = NUM
        ws.cell(r + 1, 1, h)
        ws.cell(r + 1, 2, "1990 Accumulated depreciation (balance sheet)")
        ws.cell(r + 1, 4, f"=G{rows[h]}").number_format = NUM
        r += 2
    ws.cell(r, 1, "Total").font = BOLD
    ws.cell(r, 3, f"=SUM(C{j0 + 1}:C{r - 1})").number_format = NUM
    ws.cell(r, 4, f"=SUM(D{j0 + 1}:D{r - 1})").number_format = NUM
    for col in (1, 3, 4):
        ws.cell(r, col).font = BOLD
        ws.cell(r, col).border = TOP
    ws.cell(r + 2, 1, "In larger systems such as SAP, a monthly depreciation run calculates and posts this entry automatically; "
                      "in smaller ones the accountant posts it by hand. Either way the entry is the same. Account codes are made up.").font = NOTE
    for col, w in {"A": 10, "B": 44, "C": 14, "D": 14, "E": 11, "F": 10, "G": 16, "H": 16, "I": 16}.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[5].height = 30
    return {"first": first, "last": last, "summary": rows, "je_total": r}


def build_returns(ws, balances, prow, fa):
    ws["A1"] = "Step 3 · Working capital, working-capital days and return on capital (31 Dec 2025)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Blue = year-end balances (made up). Green = links to P&L and Fixed assets. "
                "Supplier costs = operating costs − staff costs (staff are paid monthly, not on supplier credit).")
    ws["A2"].font = NOTE
    head_row(ws, 4, ["Measure"] + HOTELS + ["Group"])
    b = {r["hotel"]: r for r in balances}
    labels = ["Receivables (€)", "Inventory: food and drink (€)", "Payables to suppliers (€)", "Working capital (€)",
              "Revenue (€)", "Food and beverage cost (€)", "Supplier costs (€)",
              "DSO: days customers take to pay", "DIO: days stock sits", "DPO: days we take to pay", "Cash cycle (days)",
              "EBIT (€)", "Net book value (€)", "Capital employed (€)", "ROCE"]
    for i, lab in enumerate(labels):
        ws.cell(5 + i, 1, lab)
    P = lambda col, label: f"'P&L'!{col}{prow[label]}"
    for j, h in enumerate(HOTELS + ["Group"]):
        c = 2 + j
        L = "BCDE"[j]
        if h != "Group":
            for k, key in enumerate(["receivables_eur", "inventory_eur", "payables_eur"]):
                ws.cell(5 + k, c, float(b[h][key])).font = BLUE
            links = {9: P(L, "Total revenue"), 10: P(L, "Food and beverage cost"),
                     11: f"{P(L, 'Total operating costs')}-{P(L, 'Staff costs')}",
                     16: P(L, "EBIT"),
                     17: f"SUMIFS({FA}!$I${fa['summary']['City']}:$I${fa['summary']['Island']},{FA}!$A${fa['summary']['City']}:$A${fa['summary']['Island']},{L}$4)"}
            for r, f in links.items():
                ws.cell(r, c, "=" + f).font = GREEN
        else:
            for r in (5, 6, 7, 9, 10, 11, 16, 17):
                ws.cell(r, c, f"=SUM(B{r}:D{r})")
        ws.cell(8, c, f"={L}5+{L}6-{L}7")
        ws.cell(12, c, f"=IF({L}9=0,0,{L}5/{L}9*365)")
        ws.cell(13, c, f"=IF({L}10=0,0,{L}6/{L}10*365)")
        ws.cell(14, c, f"=IF({L}11=0,0,{L}7/{L}11*365)")
        ws.cell(15, c, f"={L}12+{L}13-{L}14")
        ws.cell(18, c, f"={L}17+{L}8")
        ws.cell(19, c, f"=IF({L}18=0,0,{L}16/{L}18)")
        for r in range(5, 20):
            ws.cell(r, c).number_format = PCT2 if r == 19 else ('0.0;(0.0);"-"' if 12 <= r <= 15 else EUR)
    for r in (8, 18, 19):
        for c in range(1, 6):
            ws.cell(r, c).font = BOLD
            ws.cell(r, c).border = TOP
    ws["A21"] = ("31 December is the off-season: the Resort is closed, so its receivables and stock are low. "
                 "A year-end snapshot can mislead for a seasonal business. Book values: land stays at what was paid for it.")
    ws["A21"].font = NOTE
    for col, w in {"A": 34, "B": 14, "C": 14, "D": 14, "E": 14}.items():
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- Step 4
DD = "'Due diligence'"
X = '0.0#"x"'


def build_due_diligence(ws, adjustments, net_debt, multiple, prow):
    ws["A1"] = "Step 4 · Due diligence, the buyer's seat: adjusted EBITDA, net debt and the price (2025, made up)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Blue = inputs from data/dd_adjustments.csv, data/net_debt_2025.csv and data/multiple.csv (all made up except the "
                "reference multiples, which name their sources). Green = links to P&L and Checks. A buyer pays only for earnings that repeat.")
    ws["A2"].font = NOTE
    P = lambda col, label: f"'P&L'!{col}{prow[label]}"
    rows = {}

    # adjustment inputs
    ws["A4"] = "Adjustment inputs: (b) one-off and (c) missing. (a) wrong is the fee check, linked below"
    ws["A4"].font = BOLD
    head_row(ws, 5, ["Hotel", "Account", "Kind", "Amount (€)", "Note"])
    first = 6
    for i, a in enumerate(adjustments):
        r = first + i
        for col, val in ((1, a["hotel"]), (2, a["account"]), (3, a["kind"]), (4, float(a["amount_eur"])), (5, a["note"])):
            ws.cell(r, col, val).font = BLUE
        ws.cell(r, 4).number_format = EUR
        ws.cell(r, 5).font = Font(name="Arial", size=9, italic=True, color="0000FF")
    last = first + len(adjustments) - 1
    rows["in_first"], rows["in_last"] = first, last
    rng = lambda col: f"${col}${first}:${col}${last}"

    # quality of earnings
    q = last + 2
    ws.cell(q, 1, "Quality of earnings: reported → adjusted EBITDA (€)").font = BOLD
    head_row(ws, q + 1, ["Line"] + HOTELS + ["Group"])
    lines = [("reported", "Reported EBITDA (P&L, Step 2)"), ("a", "(a) wrong: fee overcharge (Checks 4c)"),
             ("b", "(b) one-off: storm repair"), ("c", "(c) missing: owner costs"), ("total", "Total adjustments"),
             ("adjusted", "Adjusted EBITDA"), ("pct", "Adjustments as % of reported EBITDA")]
    for k, (key, label) in enumerate(lines):
        r = q + 2 + k
        rows[key] = r
        ws.cell(r, 1, label)
    hr = q + 1  # header row holds the hotel names used by SUMIFS
    for j, L in enumerate("BCDE"):
        col = 2 + j
        if j < 3:
            cells = {
                "reported": (f"={P(L, 'EBITDA')}", GREEN),
                "a": (f"=Checks!{L}13", GREEN),
                "b": (f'=SUMIFS({rng("D")},{rng("A")},{L}${hr},{rng("C")},"one-off")', BLACK),
                "c": (f'=SUMIFS({rng("D")},{rng("A")},{L}${hr},{rng("C")},"missing")', BLACK),
            }
        else:
            cells = {key: (f"=SUM(B{rows[key]}:D{rows[key]})", BLACK) for key in ("reported", "a", "b", "c")}
        cells["total"] = (f"=SUM({L}{rows['a']}:{L}{rows['c']})", BLACK)
        cells["adjusted"] = (f"={L}{rows['reported']}+{L}{rows['total']}", BLACK)
        cells["pct"] = (f"=IF({L}{rows['reported']}=0,0,{L}{rows['total']}/{L}{rows['reported']})", BLACK)
        for key, (f, font) in cells.items():
            c = ws.cell(rows[key], col, f)
            c.font = font
            c.number_format = PCT if key == "pct" else EUR
    for col in range(1, 6):
        ws.cell(rows["adjusted"], col).font = BOLD
        ws.cell(rows["adjusted"], col).border = TOP
    ws.cell(rows["pct"], 1).font = NOTE

    # net debt
    n = rows["pct"] + 2
    ws.cell(n, 1, "Net debt and debt-like items, 31 Dec 2025 (€)").font = BOLD
    head_row(ws, n + 1, ["Item"] + HOTELS + ["Group", "Note"])
    nd = {(x["item"], x["hotel"]): x for x in net_debt}
    rows["loan"], rows["cash"], rows["net_debt"], rows["bonuses"], rows["adj_net_debt"] = n + 2, n + 3, n + 4, n + 5, n + 6
    ws.cell(rows["loan"], 1, "Bank loan (the group's)")
    c = ws.cell(rows["loan"], 5, float(nd[("bank_loan", "Group")]["amount_eur"]))
    c.font = BLUE
    ws.cell(rows["loan"], 6, "The same loan is used in steps 7 (DCF with a loan) and 10 (swap on half of it).").font = NOTE
    ws.cell(rows["cash"], 1, "Cash")
    ws.cell(rows["bonuses"], 1, "Accrued 2025 bonuses, paid Feb 2026 (debt-like)")
    for j, h in enumerate(HOTELS):
        ws.cell(rows["cash"], 2 + j, float(nd[("cash", h)]["amount_eur"])).font = BLUE
        ws.cell(rows["bonuses"], 2 + j, float(nd[("accrued_bonuses", h)]["amount_eur"])).font = BLUE
    ws.cell(rows["cash"], 5, f"=SUM(B{rows['cash']}:D{rows['cash']})")
    ws.cell(rows["bonuses"], 5, f"=SUM(B{rows['bonuses']}:D{rows['bonuses']})")
    ws.cell(rows["bonuses"], 6, "Already an expense in 2025 staff costs, so no EBITDA adjustment: only the unpaid cash counts.").font = NOTE
    ws.cell(rows["net_debt"], 1, "Net debt = loan − cash")
    ws.cell(rows["net_debt"], 5, f"=E{rows['loan']}-E{rows['cash']}")
    ws.cell(rows["adj_net_debt"], 1, "Adjusted net debt = net debt + debt-like items")
    ws.cell(rows["adj_net_debt"], 5, f"=E{rows['net_debt']}+E{rows['bonuses']}")
    for r in range(rows["loan"], rows["adj_net_debt"] + 1):
        for col in range(2, 6):
            ws.cell(r, col).number_format = EUR
    for r in (rows["net_debt"], rows["adj_net_debt"]):
        for col in range(1, 6):
            ws.cell(r, col).font = BOLD
            ws.cell(r, col).border = TOP

    # the multiple
    m = rows["adj_net_debt"] + 2
    ws.cell(m, 1, "The multiple: enterprise value ÷ EBITDA").font = BOLD
    head_row(ws, m + 1, ["Item", "Value", "Source"])
    chosen = [x for x in multiple if x["item"] == "chosen"][0]
    refs = [x for x in multiple if x["item"] == "reference"]
    rows["multiple"] = m + 2
    ws.cell(rows["multiple"], 1, "Multiple used (made up)")
    c = ws.cell(rows["multiple"], 2, float(chosen["value"]))
    c.font = BLUE
    c.number_format = X
    c.fill = PatternFill("solid", start_color="FFFF00")
    ws.cell(rows["multiple"], 3, chosen["source"]).font = NOTE
    rows["ref_first"] = m + 3
    for i, x in enumerate(refs):
        r = m + 3 + i
        ws.cell(r, 1, "Reference point")
        c = ws.cell(r, 2, float(x["value"]))
        c.font = BLUE
        c.number_format = X
        ws.cell(r, 3, x["source"]).font = NOTE
    rows["ref_last"] = m + 2 + len(refs)
    rows["yield"] = rows["ref_last"] + 1
    ws.cell(rows["yield"], 1, "EBITDA yield = 1 ÷ multiple (not an IRR, not ROCE)")
    c = ws.cell(rows["yield"], 2, f"=IF(B{rows['multiple']}=0,0,1/B{rows['multiple']})")
    c.number_format = PCT

    # the price bridge
    b = rows["yield"] + 2
    ws.cell(b, 1, "The price bridge (€)").font = BOLD
    head_row(ws, b + 1, ["Line", "On the reported numbers", "After due diligence"])
    M = f"$B${rows['multiple']}"
    keys = ["ebitda", "mult", "ev", "debt", "price"]
    labels = ["EBITDA", "× multiple", "Enterprise value", "− net debt", "Price for the shares"]
    for k, (key, label) in enumerate(zip(keys, labels)):
        rows[key] = b + 2 + k
        ws.cell(rows[key], 1, label)
    ws.cell(rows["ebitda"], 2, f"=E{rows['reported']}")
    ws.cell(rows["ebitda"], 3, f"=E{rows['adjusted']}")
    ws.cell(rows["debt"], 2, f"=E{rows['net_debt']}")
    ws.cell(rows["debt"], 3, f"=E{rows['adj_net_debt']}")
    for L in "BC":
        col = 2 if L == "B" else 3
        ws.cell(rows["mult"], col, f"={M}").number_format = X
        ws.cell(rows["ev"], col, f"={L}{rows['ebitda']}*{L}{rows['mult']}")
        ws.cell(rows["price"], col, f"={L}{rows['ev']}-{L}{rows['debt']}")
        for key in ("ebitda", "ev", "debt", "price"):
            ws.cell(rows[key], col).number_format = EUR
    for col in range(1, 4):
        ws.cell(rows["price"], col).font = BOLD
        ws.cell(rows["price"], col).border = TOP
    rows["gap"], rows["gap_ebitda"], rows["gap_debt"] = rows["price"] + 2, rows["price"] + 3, rows["price"] + 4
    ws.cell(rows["gap"], 1, "Due diligence takes off the price")
    ws.cell(rows["gap"], 3, f"=B{rows['price']}-C{rows['price']}")
    ws.cell(rows["gap_ebitda"], 1, "   of which: lower EBITDA × multiple")
    ws.cell(rows["gap_ebitda"], 3, f"=(B{rows['ebitda']}-C{rows['ebitda']})*{M}")
    ws.cell(rows["gap_debt"], 1, "   of which: debt-like items")
    ws.cell(rows["gap_debt"], 3, f"=C{rows['debt']}-B{rows['debt']}")
    for key in ("gap", "gap_ebitda", "gap_debt"):
        ws.cell(rows[key], 3).number_format = EUR
    ws.cell(rows["gap"], 1).font = BOLD
    ws.cell(rows["gap"], 3).font = BOLD

    # each adjustment's effect on the price
    e = rows["gap_debt"] + 2
    ws.cell(e, 1, "Each item's effect on the price for the shares (€): EBITDA items × the multiple, debt euro for euro").font = BOLD
    head_row(ws, e + 1, ["Item", "Group amount (€)", "Effect on the price (€)"])
    rows["eff_first"] = e + 2
    for k, key in enumerate(("a", "b", "c")):
        r = e + 2 + k
        rows[f"eff_{key}"] = r
        ws.cell(r, 1, ws.cell(rows[key], 1).value)
        ws.cell(r, 2, f"=E{rows[key]}").number_format = EUR
        ws.cell(r, 3, f"=B{r}*{M}").number_format = EUR
    rows["eff_last"] = e + 4
    rows["eff_bonus"] = e + 5
    ws.cell(rows["eff_bonus"], 1, "Debt-like: accrued bonuses")
    ws.cell(rows["eff_bonus"], 2, f"=E{rows['bonuses']}").number_format = EUR
    ws.cell(rows["eff_bonus"], 3, f"=-B{rows['eff_bonus']}").number_format = EUR

    w = rows["eff_bonus"] + 2
    ws.cell(w, 1, ("Not in the price: working capital against a normal level. The deal is assumed to close at a normal December level, "
                   "so there is no working-capital adjustment (Lesson 4, step 6). Guests' advance deposits are not modelled.")).font = NOTE
    for col, wd in {"A": 46, "B": 17, "C": 17, "D": 15, "E": 15, "F": 60}.items():
        ws.column_dimensions[col].width = wd
    ws.row_dimensions[5].height = 18
    return rows


# ---------------------------------------------------------------- Step 5
BUD = "Budget"
PLAN_LINES = ["Available room-nights", "Occupancy", "ADR (€)", "Sold room-nights", "Rooms revenue",
              "F&B and other revenue", "Total revenue", "Staff costs", "Food and beverage cost",
              "Utilities and energy", "Sales and marketing", "Repairs and maintenance", "Other operating costs",
              "Total operating costs", "GOP (gross operating profit)", "Management fee", "EBITDA"]
VARIABLE = ["Food and beverage cost", "Sales and marketing"]          # come with guests: keep their 2025 share of revenue
FIXED = ["Staff costs", "Utilities and energy", "Repairs and maintenance", "Other operating costs"]  # grow with price
CHANGE_LINES = ["Total revenue: change vs 2025", "EBITDA: change vs 2025"]
EFFECT_LINES = ["Volume effect (rooms revenue)", "Price effect (rooms revenue)"]
LINE_FMT = {"Available room-nights": NUM, "Occupancy": PCT2, "ADR (€)": EUR2, "Sold room-nights": NUM}
TOTAL_LINES = ("Total revenue", "Total operating costs", "GOP (gross operating profit)", "EBITDA")


def build_budget(ws, assumptions, prow, kpi):
    ws["A1"] = "Step 5 · Budget and forecast 2026: next year's P&L from real economic data (made-up hotels)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Blue = inputs from data/economic_assumptions.csv. Green = links to KPIs, P&L and Contract. Black = formulas. "
                "Four blocks with the same rows: 2025 actual, budget, forecast, variance. Column F says each formula in plain words.")
    ws["A2"].font = NOTE
    rows = {"assump": {}}

    # assumptions
    ws["A4"] = "Assumptions: real economic data for Greece (source and date in column F)"
    ws["A4"].font = BOLD
    head_row(ws, 5, ["Driver", "Budget 2026 (set Dec 2025)", "Forecast 2026 (Nov 2026)", "", "", "Source and date"])
    a = {(x["case"], x["driver"]): x for x in assumptions}
    drivers = [("price", "Price: ADR and fixed costs grow by HICP inflation 2026"),
               ("volume", "Volume: occupancy grows by non-resident arrivals (Jan–Sep)"),
               ("gdp", "Context, not used: real GDP growth 2026"),
               ("receipts", "Context, not used: travel receipts (Jan–Sep)")]
    for i, (key, label) in enumerate(drivers):
        r = 6 + i
        rows["assump"][key] = r
        ws.cell(r, 1, label).font = NOTE if key in ("gdp", "receipts") else BLACK
        notes = []
        for col, case in ((2, "budget"), (3, "forecast")):
            if (case, key) in a:
                c = ws.cell(r, col, float(a[(case, key)]["value"]))
                c.font = BLUE
                c.number_format = PCT
                if key in ("price", "volume"):
                    c.fill = PatternFill("solid", start_color="FFFF00")
                notes.append(f"{case.capitalize()}: {a[(case, key)]['source']} ({a[(case, key)]['date']})")
            else:
                ws.cell(r, col, "forecast only").font = NOTE
        ws.cell(r, 6, " · ".join(notes)).font = NOTE
    PRICE = {"budget": "$B$6", "forecast": "$C$6"}
    VOL = {"budget": "$B$7", "forecast": "$C$7"}

    def block(title, start, labels):
        ws.cell(start, 1, title).font = BOLD
        head_row(ws, start + 1, ["Line"] + HOTELS + ["Group", "Formula (in plain words)"])
        rr = {}
        for k, label in enumerate(labels):
            rr[label] = start + 2 + k
            ws.cell(rr[label], 1, label)
        return rr

    def style(r, label, kind=""):
        for col in range(2, 6):
            c = ws.cell(r, col)
            c.number_format = PCT if kind == "change" else LINE_FMT.get(label, EUR)
        if label in TOTAL_LINES or kind == "effect":
            for col in range(1, 6):
                ws.cell(r, col).font = Font(name="Arial", size=10, bold=True, color=ws.cell(r, col).font.color)
                ws.cell(r, col).border = TOP

    # 2025 actual: links only
    a25 = block("2025 actual: links to KPIs (Step 1) and P&L (Step 2)", 11, PLAN_LINES)
    rows["2025"] = a25
    kcol = {"Available room-nights": "G", "Occupancy": "E", "ADR (€)": "F", "Sold room-nights": "H"}
    pnl_label = {"Management fee": "Management fee (as invoiced)"}
    for j, L in enumerate("BCDE"):
        kr = kpi["first"] + j if j < 3 else kpi["group"]
        for label in PLAN_LINES:
            if label in kcol:
                f = f"=KPIs!{kcol[label]}{kr}"
            else:
                f = f"='P&L'!{L}{prow[pnl_label.get(label, label)]}"
            ws.cell(a25[label], 2 + j, f).font = GREEN
    for label in PLAN_LINES:
        ws.cell(a25[label], 6, "link to KPIs" if label in kcol else
                ("link to P&L: as invoiced (the City at 4%)" if label == "Management fee" else "link to P&L")).font = NOTE
        style(a25[label], label)

    rule = {
        "Available room-nights": "same as 2025: rooms × days open don't change",
        "Occupancy": "2025 occupancy × (1 + volume); Group: sold ÷ available",
        "ADR (€)": "2025 ADR × (1 + price); Group: rooms revenue ÷ sold",
        "Sold room-nights": "available × occupancy",
        "Rooms revenue": "sold room-nights × ADR",
        "F&B and other revenue": "rooms revenue × 2025 ratio (F&B and other ÷ rooms revenue)",
        "Total revenue": "rooms revenue + F&B and other revenue",
        "Total operating costs": "sum of the six costs",
        "GOP (gross operating profit)": "total revenue − total operating costs",
        "Management fee": "per contract: base % × total revenue + incentive % × GOP",
        "EBITDA": "GOP − management fee",
        "Total revenue: change vs 2025": "this year ÷ 2025 − 1",
        "EBITDA: change vs 2025": "this year ÷ 2025 − 1 (2025 still has the City's overcharge)",
    }
    for c_ in VARIABLE:
        rule[c_] = "variable: total revenue × 2025 share (2025 cost ÷ 2025 total revenue)"
    for c_ in FIXED:
        rule[c_] = "fixed: 2025 × (1 + price)"

    def plan_block(case, title, start):
        rr = block(title, start, PLAN_LINES + CHANGE_LINES)
        p, v = PRICE[case], VOL[case]
        for j, L in enumerate("BCDE"):
            g = j == 3
            f = {}
            f["Available room-nights"] = f"={L}{a25['Available room-nights']}"
            f["Sold room-nights"] = f"={L}{rr['Available room-nights']}*{L}{rr['Occupancy']}"
            if g:
                f["Occupancy"] = f"=IF(E{rr['Available room-nights']}=0,0,E{rr['Sold room-nights']}/E{rr['Available room-nights']})"
                f["ADR (€)"] = f"=IF(E{rr['Sold room-nights']}=0,0,E{rr['Rooms revenue']}/E{rr['Sold room-nights']})"
                f["Available room-nights"] = f"=SUM(B{rr['Available room-nights']}:D{rr['Available room-nights']})"
                f["Sold room-nights"] = f"=SUM(B{rr['Sold room-nights']}:D{rr['Sold room-nights']})"
                for label in ["Rooms revenue", "F&B and other revenue", "Total revenue"] + FIXED + VARIABLE + [
                        "Total operating costs", "GOP (gross operating profit)", "Management fee", "EBITDA"]:
                    f[label] = f"=SUM(B{rr[label]}:D{rr[label]})"
            else:
                f["Occupancy"] = f"={L}{a25['Occupancy']}*(1+{v})"
                f["ADR (€)"] = f"={L}{a25['ADR (€)']}*(1+{p})"
                f["Rooms revenue"] = f"={L}{rr['Sold room-nights']}*{L}{rr['ADR (€)']}"
                f["F&B and other revenue"] = (f"=IF({L}{a25['Rooms revenue']}=0,0,{L}{rr['Rooms revenue']}"
                                              f"*{L}{a25['F&B and other revenue']}/{L}{a25['Rooms revenue']})")
                f["Total revenue"] = f"={L}{rr['Rooms revenue']}+{L}{rr['F&B and other revenue']}"
                for c_ in FIXED:
                    f[c_] = f"={L}{a25[c_]}*(1+{p})"
                for c_ in VARIABLE:
                    f[c_] = f"=IF({L}{a25['Total revenue']}=0,0,{L}{rr['Total revenue']}*{L}{a25[c_]}/{L}{a25['Total revenue']})"
                f["Total operating costs"] = f"=SUM({L}{rr['Staff costs']}:{L}{rr['Other operating costs']})"
                f["GOP (gross operating profit)"] = f"={L}{rr['Total revenue']}-{L}{rr['Total operating costs']}"
                f["Management fee"] = f"=Contract!$B$5*{L}{rr['Total revenue']}+Contract!$B$6*{L}{rr['GOP (gross operating profit)']}"
                f["EBITDA"] = f"={L}{rr['GOP (gross operating profit)']}-{L}{rr['Management fee']}"
            f["Total revenue: change vs 2025"] = f"=IF({L}{a25['Total revenue']}=0,0,{L}{rr['Total revenue']}/{L}{a25['Total revenue']}-1)"
            f["EBITDA: change vs 2025"] = f"=IF({L}{a25['EBITDA']}=0,0,{L}{rr['EBITDA']}/{L}{a25['EBITDA']}-1)"
            for label, formula in f.items():
                c = ws.cell(rr[label], 2 + j, formula)
                if label == "Management fee" and not g:
                    c.font = GREEN
        for label in PLAN_LINES + CHANGE_LINES:
            ws.cell(rr[label], 6, rule[label]).font = NOTE
            style(rr[label], label, "change" if label in CHANGE_LINES else "")
        return rr

    rows["budget"] = plan_block("budget", "Budget 2026, set in December 2025 (column B of the assumptions)", a25["EBITDA"] + 2)
    rows["forecast"] = plan_block("forecast", "Forecast 2026 (latest estimate), November 2026: the same rules, column C of the assumptions",
                                  rows["budget"]["EBITDA: change vs 2025"] + 2)
    b, fc = rows["budget"], rows["forecast"]

    # variance
    vr = block("Variance: forecast − budget", fc["EBITDA: change vs 2025"] + 2, PLAN_LINES + EFFECT_LINES)
    rows["variance"] = vr
    for j, L in enumerate("BCDE"):
        for label in PLAN_LINES:
            ws.cell(vr[label], 2 + j, f"={L}{fc[label]}-{L}{b[label]}")
        if j < 3:
            ws.cell(vr["Volume effect (rooms revenue)"], 2 + j,
                    f"=({L}{fc['Sold room-nights']}-{L}{b['Sold room-nights']})*{L}{b['ADR (€)']}")
            ws.cell(vr["Price effect (rooms revenue)"], 2 + j,
                    f"=({L}{fc['ADR (€)']}-{L}{b['ADR (€)']})*{L}{fc['Sold room-nights']}")
        else:
            for label in EFFECT_LINES:
                ws.cell(vr[label], 5, f"=SUM(B{vr[label]}:D{vr[label]})")
    for label in PLAN_LINES:
        ws.cell(vr[label], 6, "forecast − budget (occupancy in percentage points)" if label == "Occupancy" else "forecast − budget").font = NOTE
        style(vr[label], label)
    ws.cell(vr["Volume effect (rooms revenue)"], 6, "(sold room-nights forecast − budget) × budget ADR").font = NOTE
    ws.cell(vr["Price effect (rooms revenue)"], 6, "(forecast ADR − budget ADR) × forecast sold room-nights").font = NOTE
    for label in EFFECT_LINES:
        style(vr[label], label, "effect")
    n = vr["Price effect (rooms revenue)"] + 2
    ws.cell(n, 1, ("Volume effect + price effect = rooms revenue variance (Checks 9). Depreciation is unchanged (no new assets), "
                   "so the plan stops at EBITDA. Lesson only, not here: spending per trip and the quiz numbers.")).font = NOTE
    for col, w in {"A": 46, "B": 15, "C": 15, "D": 15, "E": 15, "F": 62}.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[5].height = 30
    ws.freeze_panes = "B6"
    return rows


def main():
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    layout = build_kpis(ws, read_hotels())
    d_first, d_last = build_data(wb.create_sheet("Data"), read_csv("data/ledger_extract.csv"))
    build_mapping(wb.create_sheet("Mapping"), read_csv("data/account_mapping.csv"))
    build_contract(wb.create_sheet("Contract"), read_csv("data/management_agreement.csv"))
    prow = build_pnl(wb.create_sheet("P&L"), d_first, d_last)
    build_fee_parts(wb["Contract"], prow)
    fa = build_fixed_assets(wb.create_sheet("Fixed assets"), read_csv("data/fixed_assets.csv"))
    build_returns(wb.create_sheet("Returns"), read_csv("data/balances_2025.csv"), prow, fa)
    dd = build_due_diligence(wb.create_sheet("Due diligence"), read_csv("data/dd_adjustments.csv"),
                             read_csv("data/net_debt_2025.csv"), read_csv("data/multiple.csv"), prow)
    bud = build_budget(wb.create_sheet("Budget"), read_csv("data/economic_assumptions.csv"), prow, layout)
    build_checks(wb.create_sheet("Checks"), d_first, d_last, prow, fa, dd, bud)
    wb.save("output/hotel_group_model.xlsx")
    print("Saved output/hotel_group_model.xlsx; budget rows: assumptions", bud["assump"], "; variance block starts", min(bud["variance"].values()) - 2)


if __name__ == "__main__":
    main()
