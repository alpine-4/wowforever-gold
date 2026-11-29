#!/usr/bin/env python3
"""Build WoWForever_Gold.xlsx: price trends, timing heatmaps, disenchant and crafting profit.

    /usr/bin/python3 -m pip install --user openpyxl
    /usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --out WoWForever_Gold.xlsx

Use the macOS system Python (/usr/bin/python3): with Homebrew installed, plain python3/pip3
are Homebrew's Python, which refuses `pip install --user` and won't see openpyxl.

--history  history.csv written by logger/tsm_logger.py. Its rows become the cached data
           in the Data sheet; Excel replaces them on Data > Refresh All.
           Default: workbook/demo_history.csv (real Normal-Alliance snapshots, Nov 15-29 2026).
The Power Query URL is built from config.json (github_owner / github_repo / data_branch).

Prices are shown in silver. Formulas stick to functions LibreOffice can also evaluate
(SUMIFS/AVERAGEIFS/MAXIFS/INDEX/MATCH), so the file can be checked headlessly.
"""

import argparse
import csv
import json
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
import pq_inject  # noqa: E402

# ----------------------------------------------------------------- style
FONT = "Arial"
NAVY = "1F2A44"
GOLD = "B8860B"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
F_SUB = Font(name=FONT, size=10, italic=True, color="555555")
F_HDR = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_SECTION = Font(name=FONT, size=12, bold=True, color=NAVY)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_GREY = Font(name=FONT, size=9, color="808080")
FILL_HDR = PatternFill("solid", start_color=NAVY)
FILL_INPUT = PatternFill("solid", start_color="FFF2CC")
FILL_BAND = PatternFill("solid", start_color="F3F4F6")
FILL_GOLD = PatternFill("solid", start_color="FBF3DB")
THIN = Side(style="thin", color="D1D5DB")
BOTTOM = Border(bottom=Side(style="medium", color=GOLD))
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

SILVER = '#,##0.00;-#,##0.00;"-"'
PCT = '+0%;-0%;0%'
PCT_PLAIN = '0%'
IDX = '0.00'
DT = 'ddd m/d h:mm AM/PM;;"-"'
DAY = 'ddd m/d'
COUNT = '#,##0'

BASIS_OPTIONS = ["Recent", "Min Buyout", "Market Value", "Historical", "Region Market"]
DE_TYPES = ["Green Armor", "Green Weapon", "Blue"]
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
BLOCKS = ["12a-3a", "3a-6a", "6a-9a", "9a-12p", "12p-3p", "3p-6p", "6p-9p", "9p-12a"]
HISTORY_COLUMNS = ["snapshot_local", "date_local", "weekday_num", "weekday", "block", "block_label",
                   "hour_local", "item_id", "name", "category", "recent", "min_buyout", "market_value",
                   "historical", "baseline", "idx", "region_market", "region_avg_sale",
                   "region_sale_rate", "region_sold_per_day", "ah", "snapshot_utc"]

DE_MATERIALS = [  # (item_id, swap_with_id, ratio, note)
    (10940, None, None, ""), (11083, None, None, ""), (11137, None, None, ""),
    (11176, None, None, ""), (16204, None, None, ""),
    (10938, 10939, 1 / 3, "3 lesser combine into 1 greater"), (10939, 10938, 3, "1 greater splits into 3 lesser"),
    (10998, 11082, 1 / 3, "3 lesser combine into 1 greater"), (11082, 10998, 3, "1 greater splits into 3 lesser"),
    (11134, 11135, 1 / 3, "3 lesser combine into 1 greater"), (11135, 11134, 3, "1 greater splits into 3 lesser"),
    (11174, 11175, 1 / 3, "3 lesser combine into 1 greater"), (11175, 11174, 3, "1 greater splits into 3 lesser"),
    (16202, 16203, 1 / 3, "3 lesser combine into 1 greater"), (16203, 16202, 3, "1 greater splits into 3 lesser"),
    (10978, None, None, ""), (11084, None, None, ""), (11138, None, None, ""), (11139, None, None, ""),
    (11177, None, None, ""), (11178, None, None, ""), (14343, None, None, ""), (14344, None, None, ""),
    (20725, None, None, ""),
]


def hdr(ws, row, col, labels, widths=None, height=30):
    for i, label in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=label)
        c.font, c.fill, c.alignment = F_HDR, FILL_HDR, CENTER
    ws.row_dimensions[row].height = height
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(col + i)].width = w


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    ws.row_dimensions[1].height = 26
    if sub:
        ws["A2"] = sub
        ws["A2"].font = F_SUB


def section(ws, ref, text):
    ws[ref] = text
    ws[ref].font = F_SECTION
    ws[ref].border = BOTTOM


def as_input(cell, fmt=None):
    cell.font, cell.fill = F_INPUT, FILL_INPUT
    if fmt:
        cell.number_format = fmt


def name(wb, nm, ref):
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)


def m_code(cfg):
    url = (f"https://raw.githubusercontent.com/{cfg['github_owner']}/{cfg['github_repo']}/"
           f"{cfg.get('data_branch', 'data')}/history.csv")
    types = {
        "snapshot_local": "type datetime", "date_local": "type date", "weekday_num": "Int64.Type",
        "weekday": "type text", "block": "Int64.Type", "block_label": "type text", "hour_local": "Int64.Type",
        "item_id": "Int64.Type", "name": "type text", "category": "type text", "ah": "type text",
        "snapshot_utc": "type text",
    }
    pairs = ", ".join('{"%s", %s}' % (c, types.get(c, "type number")) for c in HISTORY_COLUMNS)
    code = f'''let
    Source = Csv.Document(Web.Contents("{url}"), [Delimiter=",", Columns={len(HISTORY_COLUMNS)}, Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    BlanksToNull = Table.ReplaceValue(Promoted, "", null, Replacer.ReplaceValue, Table.ColumnNames(Promoted)),
    Typed = Table.TransformColumnTypes(BlanksToNull, {{{pairs}}}, "en-US")
in
    Typed'''
    return url, code


# ----------------------------------------------------------------- sheets

def build_data(wb, history_rows):
    ws = wb.create_sheet("Data")
    ws.append(HISTORY_COLUMNS)
    ints = {"weekday_num", "block", "hour_local", "item_id", "recent", "min_buyout", "market_value",
            "historical", "baseline", "region_market", "region_avg_sale"}
    floats = {"idx", "region_sale_rate", "region_sold_per_day"}
    for r in history_rows:
        out = []
        for c in HISTORY_COLUMNS:
            v = r.get(c, "")
            if v in ("", None):
                out.append(None)
            elif c == "snapshot_local":
                out.append(datetime.strptime(v, "%Y-%m-%d %H:%M"))
            elif c == "date_local":
                out.append(datetime.strptime(v, "%Y-%m-%d").date())
            elif c in ints:
                out.append(int(float(v)))
            elif c in floats:
                out.append(float(v))
            else:
                out.append(v)
        ws.append(out)
    n = max(len(history_rows), 1)
    if not history_rows:
        ws.append([None] * len(HISTORY_COLUMNS))
    tbl = Table(displayName="PriceHistory", ref=f"A1:{get_column_letter(len(HISTORY_COLUMNS))}{n + 1}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tbl)
    for col in ("A",):
        for row in ws.iter_rows(min_row=2, max_row=n + 1, min_col=1, max_col=1):
            row[0].number_format = "yyyy-mm-dd hh:mm"
    for row in ws.iter_rows(min_row=2, max_row=n + 1, min_col=2, max_col=2):
        row[0].number_format = "yyyy-mm-dd"
    widths = [16, 11, 6, 6, 6, 8, 6, 8, 24, 13, 9, 9, 9, 9, 9, 7, 9, 9, 8, 9, 22, 21]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = "9CA3AF"
    return ws


def build_settings(wb, cfg, url):
    ws = wb.create_sheet("Settings")
    title(ws, "Settings", "Blue cells on yellow are yours to change. Everything else is calculated.")
    hdr(ws, 3, 2, ["Setting", "Value", "What it does"], [34, 24, 95])
    ws.column_dimensions["A"].width = 3
    rows = [
        (4, "Price basis for calculators", "Recent", None,
         "Recent = TSM's value from the latest scan only (best for timing). Min Buyout = cheapest listing now. "
         "Market Value = TSM's smoothed ~2-week value. Region Market = US-wide daily value."),
        (5, "Auction house cut", 0.05, PCT_PLAIN, "Classic AH cut. Applied to everything you sell."),
        (6, "Arcane Salvager in use", "Yes", None, "Yes adds the Salvager bonus to green disenchants and charges its cost."),
        (7, "Salvager extra-material chance", 0.5, PCT_PLAIN,
         "Chance of +1 dust or essence per disenchant. From the original sheet author's 7,000+ disenchant test. "
         "Shards are not affected."),
        (8, "Disenchants per Salvager placement", 100, COUNT,
         "Your estimate. Each placement costs 2 Vision Dust + 1 Lesser Nether Essence; this spreads that cost per disenchant."),
        (9, "Target margin on disenchant buys", 0.2, PCT_PLAIN,
         "Max Buy = expected value x (1 - margin). 20% leaves room for RNG and undercutting."),
        (10, "Cheap / Pricey signal threshold", 0.1, PCT_PLAIN,
         "Prices tab flags an item Cheap or Pricey when Recent is this far from its 7-day average."),
        (11, "Min observations per timing cell", 3, COUNT,
         "Timing cells stay blank until they have this many snapshots. Raise it once you have more data."),
    ]
    for r, label, val, fmt, note in rows:
        ws.cell(row=r, column=2, value=label).font = F_BOLD
        c = ws.cell(row=r, column=3, value=val)
        as_input(c, fmt)
        ws.cell(row=r, column=4, value=note).alignment = WRAP
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
        ws.cell(row=r, column=3).alignment = Alignment(vertical="top", horizontal="left")
        ws.row_dimensions[r].height = 15 * max(1, -(-len(note) // 105))
    info = [
        (12, "Auction house", f"{cfg['auction_house']} ({cfg['region'].upper()})", "Set in the logger's config.json."),
        (13, "Time zone for weekday / time of day", cfg["timezone"], "Set in the logger's config.json."),
        (14, "Data URL (Power Query)", url,
         "Change in Data > Queries & Connections > PriceHistory > Edit > Advanced Editor, or rebuild with build_workbook.py."),
    ]
    for r, label, val, note in info:
        ws.cell(row=r, column=2, value=label).font = F_BOLD
        ws.cell(row=r, column=3, value=val).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=r, column=4, value=note).alignment = WRAP
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
        ws.row_dimensions[r].height = 30 if r == 14 else 15
    ws.row_dimensions[14].height = 54
    section(ws, "B16", "Calculated")
    calc = [
        (17, "Price basis number", "=MATCH(PriceBasis,$F$4:$F$8,0)", "0"),
        (18, "Salvager cost per placement (s)",
         "=IFERROR(2*INDEX(PriceUsed,MATCH(11137,PriceIDs,0))+INDEX(PriceUsed,MATCH(11174,PriceIDs,0)),0)", SILVER),
        (19, "Salvager cost per disenchant (s)", '=IF(SalvagerOn="Yes",IFERROR(C18/DEsPerSalvager,0),0)', SILVER),
        (20, "Latest snapshot in data", "=MAX(Data!$A:$A)", DT),
        (21, "Data rows", "=COUNT(Data!$H:$H)", COUNT),
        (22, "Data mode", '=IF(COUNTIF(Data!$U:$U,"*DEMO*")>0,"DEMO","LIVE")', None),
    ]
    for r, label, f, fmt in calc:
        ws.cell(row=r, column=2, value=label).font = F_BOLD
        c = ws.cell(row=r, column=3, value=f)
        if fmt:
            c.number_format = fmt
    ws["D18"] = "2 x Vision Dust + 1 x Lesser Nether Essence at the price basis above."
    # dropdown lists
    ws["F3"], ws["G3"], ws["H3"] = "Price basis options", "Yes/No", "Disenchant types"
    for c in ("F3", "G3", "H3"):
        ws[c].font = F_GREY
    for i, v in enumerate(BASIS_OPTIONS):
        ws.cell(row=4 + i, column=6, value=v).font = F_GREY
    for i, v in enumerate(["Yes", "No"]):
        ws.cell(row=4 + i, column=7, value=v).font = F_GREY
    for i, v in enumerate(DE_TYPES):
        ws.cell(row=4 + i, column=8, value=v).font = F_GREY
    for col, w in (("F", 16), ("G", 8), ("H", 14)):
        ws.column_dimensions[col].width = w
    dv = DataValidation(type="list", formula1="=$F$4:$F$8", allow_blank=False)
    dv2 = DataValidation(type="list", formula1="=$G$4:$G$5", allow_blank=False)
    ws.add_data_validation(dv)
    ws.add_data_validation(dv2)
    dv.add("C4")
    dv2.add("C6")
    for nm, ref in (("PriceBasis", "C4"), ("AHCut", "C5"), ("SalvagerOn", "C6"), ("SalvagerChance", "C7"),
                    ("DEsPerSalvager", "C8"), ("TargetMargin", "C9"), ("SignalThreshold", "C10"),
                    ("MinObs", "C11"), ("BasisNum", "C17"), ("SalvagerCostPerDE", "C19")):
        name(wb, nm, f"Settings!${ref[0]}${ref[1:]}")
    ws.sheet_properties.tabColor = "6B7280"
    return ws


def build_prices(wb, watch):
    ws = wb.create_sheet("Prices")
    title(ws, "Prices (silver)", None)
    ws["A2"] = ('="Calculators use: "&PriceBasis&"   |   Latest snapshot: "&TEXT(Settings!$C$20,"ddd m/d h:mm AM/PM")'
                '&"   |   "&IF(Settings!$C$22="DEMO","DEMO DATA until your logger runs","Live data")')
    ws["A2"].font = F_SUB
    heads = ["Item ID", "Item", "Category", "Recent", "Min Buyout", "Market Value", "Historical",
             "Region Market", "Region Sold / Day", "Region Sale Rate", "Price Used", "Manual Override",
             "7-Day Avg (Recent)", "Now vs 7-Day", "Signal", "Last Snapshot"]
    widths = [8, 26, 13, 10, 10, 10, 10, 10, 10, 9, 10, 10, 11, 10, 10, 19]
    hdr(ws, 4, 1, heads, widths, height=32)
    ws["L3"] = "type here to override"
    ws["L3"].font = F_GREY
    r0 = 5
    for i, (iid, (nm, cat)) in enumerate(watch.items()):
        r = r0 + i
        ws.cell(row=r, column=1, value=iid)
        ws.cell(row=r, column=2, value=nm)
        ws.cell(row=r, column=3, value=cat)
        P = f"$P{r}"
        ws.cell(row=r, column=16, value=f"=_xlfn.MAXIFS(Data!$A:$A,Data!$H:$H,$A{r})").number_format = DT
        for col, src in ((4, "K"), (5, "L"), (6, "M"), (7, "N"), (8, "Q")):
            ws.cell(row=r, column=col,
                    value=f"=IF({P}=0,0,SUMIFS(Data!${src}:${src},Data!$H:$H,$A{r},Data!$A:$A,{P})/100)").number_format = SILVER
        ws.cell(row=r, column=9, value=f"=IF({P}=0,0,SUMIFS(Data!$T:$T,Data!$H:$H,$A{r},Data!$A:$A,{P}))").number_format = '#,##0;-#,##0;"-"'
        ws.cell(row=r, column=10, value=f"=IF({P}=0,0,SUMIFS(Data!$S:$S,Data!$H:$H,$A{r},Data!$A:$A,{P}))").number_format = '0%;-0%;"-"'
        pick = f"CHOOSE(BasisNum,$D{r},$E{r},$F{r},$G{r},$H{r})"
        ws.cell(row=r, column=11, value=f'=IF($L{r}<>"",$L{r},IF({pick}>0,{pick},$H{r}))').number_format = SILVER
        as_input(ws.cell(row=r, column=12), SILVER)
        ws.cell(row=r, column=13,
                value=f'=IFERROR(AVERAGEIFS(Data!$K:$K,Data!$H:$H,$A{r},Data!$A:$A,">="&({P}-7))/100,0)').number_format = SILVER
        ws.cell(row=r, column=14, value=f'=IF(AND($D{r}>0,$M{r}>0),$D{r}/$M{r}-1,"")').number_format = PCT
        ws.cell(row=r, column=15,
                value=f'=IF($N{r}="","",IF($N{r}<=-SignalThreshold,"Cheap",IF($N{r}>=SignalThreshold,"Pricey","Normal")))')
        ws.cell(row=r, column=11).font = F_BOLD
    last = r0 + len(watch) - 1
    ws.cell(row=last + 2, column=1, value="Add items: put the item ID in a blank row here and in watchlist.csv "
                                         "(the logger only collects watchlist items).").font = F_GREY
    for cell_range, (txt, color) in {f"O{r0}:O{last}": ("Cheap", "C6EFCE"), f"O{r0}:O{last} ": ("Pricey", "FCE4D6")}.items():
        ws.conditional_formatting.add(cell_range.strip(), CellIsRule(operator="equal", formula=[f'"{txt}"'],
                                                                     fill=PatternFill("solid", start_color=color)))
    ws.conditional_formatting.add(f"K{r0}:K{last}", FormulaRule(formula=[f'$L{r0}<>""'],
                                                                fill=PatternFill("solid", start_color="FFF2CC")))
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:P{last}"
    name(wb, "PriceIDs", "Prices!$A$5:$A$200")
    name(wb, "PriceNames", "Prices!$B$5:$B$200")
    name(wb, "PriceUsed", "Prices!$K$5:$K$200")
    name(wb, "SoldPerDay", "Prices!$I$5:$I$200")
    ws.sheet_properties.tabColor = GOLD
    return ws, r0, last


def build_de_table(wb, watch, de_rows):
    ws = wb.create_sheet("DE Table")
    title(ws, "Disenchant odds and material values",
          "The calculator on the Disenchant tab reads this sheet. Blue cells are editable if you see different results in-game.")
    section(ws, "A4", "Material values (silver)")
    hdr(ws, 5, 1, ["Material", "Item ID", "AH Price", "Swaps With (ID)", "Swap Ratio", "Effective Value", "Why"],
        [26, 9, 10, 12, 9, 11, 34])
    r = 6
    for iid, swap, ratio, note in DE_MATERIALS:
        ws.cell(row=r, column=1, value=watch[iid][0])
        ws.cell(row=r, column=2, value=iid)
        ws.cell(row=r, column=3, value=f"=IFERROR(INDEX(PriceUsed,MATCH($B{r},PriceIDs,0)),0)").number_format = SILVER
        if swap:
            ws.cell(row=r, column=4, value=swap)
            c = ws.cell(row=r, column=5, value=ratio)
            as_input(c, "0.000")
            ws.cell(row=r, column=6,
                    value=f"=MAX($C{r},$E{r}*IFERROR(INDEX(PriceUsed,MATCH($D{r},PriceIDs,0)),0))").number_format = SILVER
        else:
            ws.cell(row=r, column=6, value=f"=$C{r}").number_format = SILVER
        ws.cell(row=r, column=6).font = F_BOLD
        ws.cell(row=r, column=7, value=note)
        r += 1
    mat_last = r - 1
    name(wb, "DEMatID", f"'DE Table'!$B$6:$B${mat_last}")
    name(wb, "DEMatValue", f"'DE Table'!$F$6:$F${mat_last}")
    ws.cell(row=mat_last + 1, column=1,
            value="Effective Value = the better of selling as-is or converting (essences only).").font = F_GREY

    o_hdr = mat_last + 4
    section(ws, f"A{o_hdr - 1}", "Outcomes per disenchant")
    hdr(ws, o_hdr, 1, ["Type", "Req Lvl From", "Req Lvl To", "~Item Level", "Item ID", "Chance", "Material",
                       "Min Qty", "Max Qty", "Salvager Bonus?", "Avg Qty", "Expected Qty / DE",
                       "Value Each (s)", "EV / DE after cut (s)", "Source"], height=32)
    for col, w in zip("HIJKLMNO", [8, 8, 10, 8, 11, 10, 12, 70]):
        ws.column_dimensions[col].width = w
    r = o_hdr + 1
    first = r
    for d in de_rows:
        ws.cell(row=r, column=1, value=d["type"])
        ws.cell(row=r, column=2, value=int(d["req_min"]))
        ws.cell(row=r, column=3, value=int(d["req_max"]))
        ws.cell(row=r, column=4, value=d["ilvl_approx"])
        ws.cell(row=r, column=5, value=int(d["item_id"]))
        as_input(ws.cell(row=r, column=6, value=float(d["chance"])), "0.0%")
        ws.cell(row=r, column=7, value=d["material"])
        as_input(ws.cell(row=r, column=8, value=int(d["min_qty"])), "0")
        as_input(ws.cell(row=r, column=9, value=int(d["max_qty"])), "0")
        as_input(ws.cell(row=r, column=10, value=d["salvager_bonus"]))
        ws.cell(row=r, column=11, value=f"=($H{r}+$I{r})/2").number_format = "0.0"
        ws.cell(row=r, column=12,
                value=f'=$F{r}*($K{r}+IF(AND(SalvagerOn="Yes",$J{r}="Y"),SalvagerChance,0))').number_format = "0.000"
        ws.cell(row=r, column=13, value=f"=IFERROR(INDEX(DEMatValue,MATCH($E{r},DEMatID,0)),0)").number_format = SILVER
        ws.cell(row=r, column=14, value=f"=$L{r}*$M{r}*(1-AHCut)").number_format = SILVER
        ws.cell(row=r, column=15, value=d["source"]).font = F_GREY
        for col in (2, 3, 4, 5):
            ws.cell(row=r, column=col).alignment = Alignment(horizontal="center")
        r += 1
    last = r - 1
    end = last + 40  # room to add rows
    dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"J{first}:J{end}")
    for nm, col in (("DE_Type", "A"), ("DE_Req", "B"), ("DE_Chance", "F"), ("DE_Salv", "J"),
                    ("DE_Val", "M"), ("DE_EV", "N")):
        name(wb, nm, f"'DE Table'!${col}${first}:${col}${end}")
    ws.freeze_panes = None
    ws.sheet_properties.tabColor = "8B5CF6"
    return ws


def build_disenchant(wb, brackets):
    ws = wb.create_sheet("Disenchant", 1)
    title(ws, "Disenchant profit", None)
    ws["A2"] = ('="Salvager: "&SalvagerOn&"   |   Price basis: "&PriceBasis&"   |   AH cut: "&TEXT(AHCut,"0%")'
                '&"   |   Target margin: "&TEXT(TargetMargin,"0%")&"   |   Salvager cost per DE: "&TEXT(SalvagerCostPerDE,"0.00")&"s"')
    ws["A2"].font = F_SUB
    section(ws, "A4", "Expected value per disenchant, by the item's required level (silver, after AH cut)")
    heads = ["Required Level", "~Item Level", "Green Armor", "Green Weapon", "Blue",
             "Max Buy: Green Armor", "Max Buy: Green Weapon", "Max Buy: Blue", "Salvager Net Gain / DE (armor)"]
    hdr(ws, 6, 1, heads, height=42)
    ws["L6"] = "req min"
    r0 = 7
    for i, (rmin, rmax, il) in enumerate(brackets):
        r = r0 + i
        ws.cell(row=r, column=1, value=f"{rmin}-{rmax}").alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=il).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=12, value=rmin)
        ws.cell(row=r, column=3, value=f'=SUMIFS(DE_EV,DE_Type,"Green Armor",DE_Req,$L{r})-SalvagerCostPerDE')
        ws.cell(row=r, column=4, value=f'=SUMIFS(DE_EV,DE_Type,"Green Weapon",DE_Req,$L{r})-SalvagerCostPerDE')
        ws.cell(row=r, column=5, value=f'=SUMIFS(DE_EV,DE_Type,"Blue",DE_Req,$L{r})')
        for j, src in enumerate("CDE"):
            ws.cell(row=r, column=6 + j, value=f"=MAX(0,{src}{r}*(1-TargetMargin))")
        ws.cell(row=r, column=9,
                value=(f'=IF(SalvagerOn="Yes",SUMPRODUCT((DE_Type="Green Armor")*(DE_Req=$L{r})*(DE_Salv="Y")'
                       f'*DE_Chance*DE_Val)*SalvagerChance*(1-AHCut)-SalvagerCostPerDE,"off")'))
        for col in range(3, 10):
            ws.cell(row=r, column=col).number_format = SILVER
        for col in (6, 7, 8):
            ws.cell(row=r, column=col).font = F_BOLD
        if i % 2:
            for col in range(1, 10):
                ws.cell(row=r, column=col).fill = FILL_BAND
    last = r0 + len(brackets) - 1
    ws.column_dimensions["L"].hidden = True
    ws.cell(row=last + 1, column=1,
            value="Green values subtract the Salvager cost per DE when the Salvager is on. Blues get no Salvager bonus "
                  "(it only adds dust/essence). Level = Required Level on the tooltip.").font = F_GREY
    ws.conditional_formatting.add(f"I{r0}:I{last}", CellIsRule(operator="lessThan", formula=["0"],
                                                               fill=PatternFill("solid", start_color="FCE4D6")))

    d_hdr = last + 5
    section(ws, f"A{d_hdr - 2}", "Deal checker: type in AH listings you're looking at")
    ws.cell(row=d_hdr - 1, column=1, value="Blue cells are inputs. Row 1 is an example; overwrite it.").font = F_GREY
    hdr(ws, d_hdr, 1, ["Item", "Type", "Req Level", "Buy Price Each (s)", "Qty", "EV Each (s)", "Max Buy (s)",
                       "Expected Profit (s)", "ROI", "Verdict"], height=32)
    for col, w in zip("ABCDEFGHIJ", [30, 14, 12, 13, 13, 13, 13, 13, 15, 12]):
        ws.column_dimensions[col].width = w
    dv = DataValidation(type="list", formula1="=Settings!$H$4:$H$6", allow_blank=True)
    ws.add_data_validation(dv)
    rows = 15
    for k in range(rows):
        r = d_hdr + 1 + k
        for col in (1, 2, 3, 4, 5):
            as_input(ws.cell(row=r, column=col))
        ws.cell(row=r, column=4).number_format = SILVER
        dv.add(f"B{r}")
        ws.cell(row=r, column=6,
                value=(f'=IF(OR($B{r}="",$C{r}=""),"",INDEX($C${r0}:$E${last},MATCH($C{r},$L${r0}:$L${last},1),'
                       f'MATCH($B{r},{{"Green Armor","Green Weapon","Blue"}},0)))')).number_format = SILVER
        ws.cell(row=r, column=7, value=f'=IF($F{r}="","",$F{r}*(1-TargetMargin))').number_format = SILVER
        ws.cell(row=r, column=8,
                value=f'=IF(OR($F{r}="",$D{r}=""),"",($F{r}-$D{r})*IF($E{r}="",1,$E{r}))').number_format = SILVER
        ws.cell(row=r, column=9, value=f'=IF(OR($F{r}="",$D{r}="",$D{r}=0),"",$F{r}/$D{r}-1)').number_format = PCT
        ws.cell(row=r, column=10,
                value=f'=IF(OR($F{r}="",$D{r}=""),"",IF($D{r}<=$G{r},"BUY",IF($D{r}<$F{r},"Thin margin","PASS")))')
        ws.cell(row=r, column=10).font = F_BOLD
    ex = d_hdr + 1
    ws.cell(row=ex, column=1, value="Example: green cloth pants")
    ws.cell(row=ex, column=2, value="Green Armor")
    ws.cell(row=ex, column=3, value=23)
    ws.cell(row=ex, column=4, value=10)
    ws.cell(row=ex, column=5, value=5)
    rng = f"J{ex}:J{ex + rows - 1}"
    for txt, color in (("BUY", "C6EFCE"), ("PASS", "FFC7CE"), ("Thin margin", "FFEB9C")):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'],
                                                      fill=PatternFill("solid", start_color=color)))
    ws.freeze_panes = "A7"
    ws.sheet_properties.tabColor = "8B5CF6"
    return ws


def build_crafting(wb, recipes):
    ws = wb.create_sheet("Crafting", 2)
    title(ws, "Crafting and smelting profit (silver)",
          "If farmed: craft it, or sell your mats raw?  If buying: does buying the mats to craft make money?")
    heads = ["Profession", "Recipe", "Skill", "Output ID", "Output", "Out Qty", "Reagent 1 ID", "Reagent 1", "Qty",
             "Reagent 2 ID", "Reagent 2", "Qty", "Mat Cost", "Output Value after cut", "Profit if Buying Mats",
             "Margin", "Gain vs Selling Mats Raw", "Output Sold / Day", "If You Farmed the Mats",
             "If You Buy the Mats", "Note"]
    widths = [13, 26, 6, 8, 22, 6, 8, 22, 5, 8, 18, 5, 10, 11, 11, 8, 12, 11, 14, 12, 40]
    hdr(ws, 4, 1, heads, widths, height=42)

    def price(ref):
        return f"IFERROR(INDEX(PriceUsed,MATCH({ref},PriceIDs,0)),0)"

    def nm(ref):
        return f'=IF({ref}="","",IFERROR(INDEX(PriceNames,MATCH({ref},PriceIDs,0)),"not in Prices"))'

    r0 = 5
    spare = 10
    for i in range(len(recipes) + spare):
        r = r0 + i
        if i < len(recipes):
            rec = recipes[i]
            vals = {1: rec["profession"], 2: rec["recipe"], 3: int(rec["skill"]), 4: int(rec["output_id"]),
                    6: int(rec["output_qty"]), 7: int(rec["reagent1_id"]), 9: int(rec["reagent1_qty"]),
                    21: rec["note"]}
            if rec["reagent2_id"]:
                vals[10] = int(rec["reagent2_id"])
                vals[12] = int(rec["reagent2_qty"])
            for col, v in vals.items():
                ws.cell(row=r, column=col, value=v)
        for col in (1, 2, 3, 4, 6, 7, 9, 10, 12):
            as_input(ws.cell(row=r, column=col))
        ws.cell(row=r, column=5, value=nm(f"$D{r}"))
        ws.cell(row=r, column=8, value=nm(f"$G{r}"))
        ws.cell(row=r, column=11, value=nm(f"$J{r}"))
        g = f'IF($D{r}="","",'
        ws.cell(row=r, column=13, value=f'={g}$I{r}*{price(f"$G{r}")}+IF($J{r}="",0,$L{r}*{price(f"$J{r}")}))')
        ws.cell(row=r, column=14, value=f'={g}$F{r}*{price(f"$D{r}")}*(1-AHCut))')
        ws.cell(row=r, column=15, value=f'={g}$N{r}-$M{r})')
        ws.cell(row=r, column=16, value=f'={g}IF($M{r}>0,$O{r}/$M{r},""))').number_format = PCT
        ws.cell(row=r, column=17, value=f'={g}$N{r}-$M{r}*(1-AHCut))')
        ws.cell(row=r, column=18, value=f'={g}IFERROR(INDEX(SoldPerDay,MATCH($D{r},PriceIDs,0)),""))').number_format = '#,##0'
        # within 3% of the raw value counts as a wash: not worth the time
        ws.cell(row=r, column=19,
                value=(f'={g}IF({price(f"$D{r}")}=0,"No price",IF(ABS($Q{r})<=0.03*$M{r},"About even",'
                       f'IF($Q{r}>0,"Craft it","Sell raw"))))'))
        ws.cell(row=r, column=20,
                value=(f'={g}IF({price(f"$D{r}")}=0,"",IF(ABS($O{r})<=0.03*$M{r},"About even",'
                       f'IF($O{r}>0,"Profit","Loss"))))'))
        for col in (13, 14, 15, 17):
            ws.cell(row=r, column=col).number_format = SILVER
        for col in (19, 20):
            ws.cell(row=r, column=col).font = F_BOLD
    last = r0 + len(recipes) + spare - 1
    for rng, txts in ((f"S{r0}:S{last}", (("Craft it", "C6EFCE"), ("Sell raw", "FCE4D6"), ("About even", "FFEB9C"))),
                      (f"T{r0}:T{last}", (("Profit", "C6EFCE"), ("Loss", "FCE4D6"), ("About even", "FFEB9C")))):
        for txt, color in txts:
            ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'],
                                                          fill=PatternFill("solid", start_color=color)))
    ws.cell(row=last + 2, column=1,
            value="Recipes and skill levels are Classic values; check reagents in-game. Blank rows at the bottom are for "
                  "your own recipes (item IDs must be on the Prices tab). Within 3% either way = About even.").font = F_GREY
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = "10B981"
    return ws


def build_trends(wb, default_item):
    ws = wb.create_sheet("Trends", 3)
    title(ws, "Price trends", None)
    ws["A3"], ws["A3"].font = "Item:", F_BOLD
    ws["B3"] = default_item
    as_input(ws["B3"])
    ws["C3"] = "=IFERROR(INDEX(PriceIDs,MATCH($B$3,PriceNames,0)),\"\")"
    ws["C3"].font = F_GREY
    ws["D3"], ws["D3"].font = "Latest day:", F_BOLD
    ws["E3"] = "=MAX(Data!$B:$B)"
    ws["E3"].number_format = DAY
    ws["A4"] = "Pick any item from the Prices tab in the yellow cell. Silver. Last 30 days ending on the latest day in the data."
    ws["A4"].font = F_SUB
    dv = DataValidation(type="list", formula1="=Prices!$B$5:$B$200", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B3")
    hdr(ws, 6, 1, ["Date", "Day", "Avg Recent", "Lowest Min Buyout", "Avg Market Value", "Snapshots",
                   "Region Sold / Day"], [11, 24, 11, 11, 11, 10, 11], height=32)
    r0 = 7
    for k in range(30):
        r = r0 + k
        ws.cell(row=r, column=1, value="=$E$3-29" if k == 0 else f"=A{r - 1}+1").number_format = DAY
        ws.cell(row=r, column=2, value=f'=TEXT(A{r},"dddd")')
        crit = f"Data!$H:$H,$C$3,Data!$B:$B,$A{r}"
        ws.cell(row=r, column=6, value=f"=COUNTIFS({crit})")
        ws.cell(row=r, column=3, value=f'=IF($F{r}=0,"",IFERROR(AVERAGEIFS(Data!$K:$K,{crit})/100,""))')
        ws.cell(row=r, column=4, value=f'=IF($F{r}=0,"",_xlfn.MINIFS(Data!$L:$L,{crit})/100)')
        ws.cell(row=r, column=5, value=f'=IF($F{r}=0,"",IFERROR(AVERAGEIFS(Data!$M:$M,{crit})/100,""))')
        ws.cell(row=r, column=7, value=f'=IF($F{r}=0,"",IFERROR(AVERAGEIFS(Data!$T:$T,{crit}),""))').number_format = '#,##0'
        for col in (3, 4, 5):
            ws.cell(row=r, column=col).number_format = SILVER
        # chart helpers (hidden): #N/A leaves a gap instead of plotting zero
        ws.cell(row=r, column=24, value=f'=IF(N(C{r})=0,NA(),C{r})')
        ws.cell(row=r, column=25, value=f'=IF(N(D{r})=0,NA(),D{r})')
        ws.cell(row=r, column=26, value=f'=IF(N(E{r})=0,NA(),E{r})')
    last = r0 + 29
    ws["X6"], ws["Y6"], ws["Z6"] = "Avg Recent", "Lowest Min Buyout", "Avg Market Value"
    for col in ("X", "Y", "Z"):
        ws.column_dimensions[col].hidden = True

    ch = LineChart()
    ch.title = None
    ch.height, ch.width = 8.5, 19
    ch.y_axis.title = "silver"
    ch.y_axis.number_format = "0.00"
    ch.x_axis.number_format = "m/d"
    ch.x_axis.tickLblSkip = 3
    data = Reference(ws, min_col=24, max_col=26, min_row=6, max_row=last)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=last))
    for s, color in zip(ch.series, (NAVY, "10B981", GOLD)):
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 22000
        s.smooth = False
    ch.series[2].graphicalProperties.line.dashStyle = "dash"
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.roundedCorners = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.display_blanks = "gap"
    ch.visible_cells_only = False
    ws.add_chart(ch, "I5")

    w0 = 26
    section(ws, f"I{w0 - 2}", "Weekly")
    hdr(ws, w0, 9, ["Week of (Mon)", "Avg Recent", "Low", "High", "vs Prior Week", "Snapshots"],
        [12, 10, 10, 10, 10, 10], height=32)
    for k in range(8):
        r = w0 + 1 + k
        ws.cell(row=r, column=9, value=("=$E$3-WEEKDAY($E$3,3)-49" if k == 0 else f"=I{r - 1}+7")).number_format = DAY
        crit = f'Data!$H:$H,$C$3,Data!$B:$B,">="&$I{r},Data!$B:$B,"<"&($I{r}+7)'
        ws.cell(row=r, column=14, value=f"=COUNTIFS({crit})")
        ws.cell(row=r, column=10, value=f'=IF($N{r}=0,"",IFERROR(AVERAGEIFS(Data!$K:$K,{crit})/100,""))')
        ws.cell(row=r, column=11, value=f'=IF($N{r}=0,"",_xlfn.MINIFS(Data!$K:$K,{crit})/100)')
        ws.cell(row=r, column=12, value=f'=IF($N{r}=0,"",_xlfn.MAXIFS(Data!$K:$K,{crit})/100)')
        ws.cell(row=r, column=13, value=("" if k == 0 else f'=IF(OR(J{r}="",J{r - 1}=""),"",J{r}/J{r - 1}-1)'))
        ws.cell(row=r, column=13).number_format = PCT
        for col in (10, 11, 12):
            ws.cell(row=r, column=col).number_format = SILVER
    ws.cell(row=w0 + 10, column=9, value="Low/High use each snapshot's Recent value.").font = F_GREY
    ws.freeze_panes = "A7"
    ws.sheet_properties.tabColor = "3B82F6"
    return ws


def build_timing(wb, items, default_item):
    ws = wb.create_sheet("Timing", 4)
    title(ws, "When to buy and when to post", None)
    ws["A2"] = ("Index = price / that item's average over the surrounding 7 days. 1.00 = normal, 0.93 = 7% cheaper "
                "than usual. Green = cheap (buy), orange = pricey (post). Blank = not enough snapshots yet (Settings).")
    ws["A2"].font = F_SUB
    ws["A3"] = ("TSM posts 3 to 4 snapshots a day, so the Day Avg column and All Days row fill in 1 to 2 weeks; the "
                "full day-by-time grid needs about 6 to 8 weeks.")
    ws["A3"].font = F_GREY
    ws["A4"], ws["A4"].font = "Item:", F_BOLD
    ws["B4"] = default_item
    as_input(ws["B4"])
    ws.merge_cells("B4:E4")
    ID = "$Z$4"
    ws["Z4"] = "=IFERROR(INDEX(PriceIDs,MATCH($B$4,PriceNames,0)),\"\")"
    dv = DataValidation(type="list", formula1="=Prices!$B$5:$B$200", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B4")
    hdr(ws, 6, 1, ["Day"] + BLOCKS + ["Day Avg", "Snapshots"], height=30)
    good = "Data!$P:$P,\">0\""
    for d in range(7):
        r = 7 + d
        wd = d + 1
        ws.cell(row=r, column=1, value=WEEKDAYS[d]).font = F_BOLD
        for b in range(8):
            crit = f"Data!$H:$H,{ID},Data!$C:$C,{wd},Data!$E:$E,{b}"
            ws.cell(row=r, column=2 + b,
                    value=f'=IF(COUNTIFS({crit},{good})>=MinObs,AVERAGEIFS(Data!$P:$P,{crit}),"")').number_format = IDX
        crit = f"Data!$H:$H,{ID},Data!$C:$C,{wd}"
        ws.cell(row=r, column=10, value=f'=IF(COUNTIFS({crit},{good})>=MinObs,AVERAGEIFS(Data!$P:$P,{crit}),"")').number_format = IDX
        ws.cell(row=r, column=11, value=f"=COUNTIFS({crit},{good})")
        ws.cell(row=r, column=27, value=f'=IF(J{r}="",0,J{r}-1)').number_format = PCT  # chart helper (hidden)
        ws.cell(row=r, column=10).font = F_BOLD
    ws.cell(row=14, column=1, value="All days").font = F_BOLD
    ws.cell(row=15, column=1, value="Snapshots").font = F_GREY
    for b in range(8):
        crit = f"Data!$H:$H,{ID},Data!$E:$E,{b}"
        ws.cell(row=14, column=2 + b,
                value=f'=IF(COUNTIFS({crit},{good})>=MinObs,AVERAGEIFS(Data!$P:$P,{crit}),"")').number_format = IDX
        ws.cell(row=15, column=2 + b, value=f"=COUNTIFS({crit},{good})").font = F_GREY
    ws["AA6"] = "vs normal"
    scale = ColorScaleRule(start_type="num", start_value=0.9, start_color="63BE7B",
                           mid_type="num", mid_value=1, mid_color="FFFFFF",
                           end_type="num", end_value=1.1, end_color="F8A35B")
    for rng in ("B7:I13", "J7:J13", "B14:I14"):
        ws.conditional_formatting.add(rng, scale)
    best = [
        (17, "Cheapest day (buy):", "$J$7:$J$13", "$A$7:$A$13"),
        (18, "Priciest day (post):", "$J$7:$J$13", "$A$7:$A$13"),
        (19, "Cheapest time of day:", "$B$14:$I$14", "$B$6:$I$6"),
        (20, "Priciest time of day:", "$B$14:$I$14", "$B$6:$I$6"),
    ]
    for r, label, vals, labels in best:
        fn = "MIN" if "Cheapest" in label else "MAX"
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        ws.cell(row=r, column=2, value=(f'=IFERROR(INDEX({labels},MATCH({fn}({vals}),{vals},0))&"  ("&'
                                        f'TEXT({fn}({vals})-1,"+0%;-0%;0%")&" vs normal)","not enough data yet")'))
    bc = BarChart()
    bc.type = "col"
    bc.height, bc.width = 6.5, 12
    bc.title = None
    bc.add_data(Reference(ws, min_col=27, min_row=6, max_row=13), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=1, min_row=7, max_row=13))
    bc.y_axis.number_format = "+0%;-0%;0%"
    bc.y_axis.title = "vs normal"
    bc.legend = None
    bc.roundedCorners = False
    bc.x_axis.delete = False
    bc.y_axis.delete = False
    bc.visible_cells_only = False
    bc.series[0].graphicalProperties.solidFill = NAVY
    ws.add_chart(bc, "M4")

    # every item: A item, B category, C..I weekdays, J..M summary, N gap, O..V blocks, W..X summary, Z item id
    h = 23
    section(ws, f"A{h - 1}", "Every item: price index by weekday and by time of day")
    heads = (["Item", "Category"] + WEEKDAYS + ["Cheapest Day", "Priciest Day", "Spread", "Snapshots", ""]
             + BLOCKS + ["Cheapest Time", "Priciest Time"])
    hdr(ws, h, 1, heads, height=32)
    ws.cell(row=h, column=14).fill = PatternFill(fill_type=None)
    widths = {1: 26, 2: 12, 10: 11, 11: 11, 12: 8, 13: 10, 14: 2, 23: 12, 24: 12}
    for col in range(3, 10):
        widths[col] = 9
    for col in range(15, 23):
        widths[col] = 8
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    for i, prow in enumerate(items):
        r = h + 1 + i
        ws.cell(row=r, column=1, value=f"=Prices!$B{prow}")
        ws.cell(row=r, column=2, value=f"=Prices!$C{prow}")
        ws.cell(row=r, column=26, value=f"=Prices!$A{prow}")
        for d in range(7):
            crit = f"Data!$H:$H,$Z{r},Data!$C:$C,{d + 1}"
            ws.cell(row=r, column=3 + d,
                    value=f'=IF(COUNTIFS({crit},{good})>=MinObs,AVERAGEIFS(Data!$P:$P,{crit}),"")').number_format = IDX
        ws.cell(row=r, column=10, value=f'=IFERROR(INDEX($C${h}:$I${h},MATCH(MIN($C{r}:$I{r}),$C{r}:$I{r},0)),"")')
        ws.cell(row=r, column=11, value=f'=IFERROR(INDEX($C${h}:$I${h},MATCH(MAX($C{r}:$I{r}),$C{r}:$I{r},0)),"")')
        ws.cell(row=r, column=12, value=f'=IF(COUNT($C{r}:$I{r})>=2,MAX($C{r}:$I{r})-MIN($C{r}:$I{r}),"")').number_format = PCT_PLAIN
        ws.cell(row=r, column=13, value=f"=COUNTIFS(Data!$H:$H,$Z{r},{good})")
        for b in range(8):
            crit = f"Data!$H:$H,$Z{r},Data!$E:$E,{b}"
            ws.cell(row=r, column=15 + b,
                    value=f'=IF(COUNTIFS({crit},{good})>=MinObs,AVERAGEIFS(Data!$P:$P,{crit}),"")').number_format = IDX
        ws.cell(row=r, column=23, value=f'=IFERROR(INDEX($O${h}:$V${h},MATCH(MIN($O{r}:$V{r}),$O{r}:$V{r},0)),"")')
        ws.cell(row=r, column=24, value=f'=IFERROR(INDEX($O${h}:$V${h},MATCH(MAX($O{r}:$V{r}),$O{r}:$V{r},0)),"")')
        for col in (10, 11, 23, 24):
            ws.cell(row=r, column=col).font = F_BOLD
    last = h + len(items)
    for rng in (f"C{h + 1}:I{last}", f"O{h + 1}:V{last}"):
        ws.conditional_formatting.add(rng, scale)
    ws.cell(row=last + 1, column=1, value="Spread = gap between the cheapest and priciest weekday, in index points "
                                          "(0.10 = 10% of the item's normal price).").font = F_GREY
    ws.auto_filter.ref = f"A{h}:X{last}"
    for col in ("Z", "AA"):
        ws.column_dimensions[col].hidden = True
    ws.sheet_properties.tabColor = "F59E0B"
    return ws


def build_start(wb, cfg, url):
    ws = wb.active
    ws.title = "Start Here"
    ws.sheet_properties.tabColor = NAVY
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 110
    ws["B1"] = "WoW Forever Gold Workbook"
    ws["B1"].font = F_TITLE
    ws["B2"] = f"{cfg['auction_house']} auction house, {cfg['region'].upper()} region. All prices in silver (100c = 1s, 100s = 1g)."
    ws["B2"].font = F_SUB
    ws["B3"] = ('=IF(Settings!$C$22="DEMO","DEMO DATA: real TSM snapshots from the Normal-Alliance house (Nov 15-29). '
                'Refresh after your logger has run to load your own.","Live data: "&TEXT(Settings!$C$21,"#,##0")&'
                '" rows, latest snapshot "&TEXT(Settings!$C$20,"ddd m/d h:mm AM/PM"))')
    ws["B3"].font = Font(name=FONT, size=11, bold=True, color="9A3412")
    ws["B3"].fill = FILL_GOLD
    ws.merge_cells("B3:C3")

    blocks = [
        ("Refresh", [
            ("Every time", "Data > Refresh All (Ctrl+Alt+F5). If Excel shows a yellow security bar, click Enable Content."),
            ("First refresh", "Excel asks how to connect to raw.githubusercontent.com: choose Anonymous, then Connect. "
                              "If it asks about privacy levels, choose Public."),
        ]),
        ("One-time setup", [
            ("1. GitHub", "Create a public repo named " + cfg["github_repo"] + " and set github_owner in config.json. "
                          "The data is TSM's public prices, so public is fine."),
            ("2. Mac mini", "Install the logger (mac-mini/install.sh). It checks TSM every 10 minutes and publishes "
                            "history.csv to the repo's data branch."),
            ("3. This file", "Rebuild it with workbook/build_workbook.py once github_owner is set (bakes in the URL), or edit "
                             "the URL: Data > Queries & Connections > PriceHistory > Edit > Advanced Editor."),
            ("Current URL", url),
        ]),
        ("Tabs", [
            ("Prices", "Latest price per item, the price the calculators use, and a Cheap / Pricey flag versus the last 7 days. "
                       "Type in Manual Override to force a price."),
            ("Disenchant", "Value per disenchant by required level for green armor, green weapons and blues, plus the most "
                           "you should pay. The Deal Checker turns AH listings into BUY / PASS."),
            ("Crafting", "Smelting, blacksmithing stones and cooking. 'If You Farmed' says craft or sell raw; 'If You Buy' "
                         "says whether buying mats to craft makes money."),
            ("Trends", "Pick an item: last 30 days, daily and weekly."),
            ("Timing", "Pick an item: weekday by time-of-day heatmap of the price index. Below it, every item's cheapest "
                       "and priciest weekday and 3-hour block."),
            ("DE Table", "Disenchant odds behind the calculator. Blue cells are editable."),
            ("Settings", "Price basis, AH cut, Salvager on/off, margins, signal threshold."),
            ("Data", "The history table Power Query fills. Don't edit it; refresh replaces it."),
        ]),
        ("Reading the data", [
            ("Price index", "1.00 = the item's normal price for the surrounding week; 0.93 = 7% cheaper than normal. Buy in "
                            "green cells, post in orange ones. This removes the market's overall drift, so a falling "
                            "market doesn't make every recent day look cheap."),
            ("How often", "TSM republishes the auction-house file every 3 to 9 hours (median 6 in November), so expect 3 "
                          "to 4 snapshots a day; the region file updates daily. Time of day is in 3-hour blocks for that "
                          "reason. Weekday patterns need 2 to 3 weeks of data; time-of-day needs 4+."),
            ("Price types", "Recent = market value of the latest scan (best for timing). Min Buyout = cheapest listing. "
                            "Market Value = TSM's smoothed value. Historical = longer smoothing."),
            ("Disenchanting", "Odds are WoW Forever's table by required level. The Salvager effect (+1 dust or essence 50% "
                              "of the time) comes from the original sheet author's 7,000+ disenchant test. Green armor "
                              "matches that sheet; weapon and blue odds are not yet tested in Forever. The original's "
                              "51-55 row skipped the 5% AH cut; this one applies it everywhere."),
            ("Source", "Prices from TradeSkillMaster's free public data (tradeskillmaster.com/public-data)."),
        ]),
    ]
    r = 5
    for head, lines in blocks:
        ws.cell(row=r, column=2, value=head).font = F_SECTION
        ws.cell(row=r, column=2).border = BOTTOM
        ws.cell(row=r, column=3).border = BOTTOM
        r += 1
        for label, text in lines:
            ws.cell(row=r, column=2, value=label).font = F_BOLD
            ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
            c = ws.cell(row=r, column=3, value=text)
            c.alignment = WRAP
            ws.row_dimensions[r].height = 15 * max(1, -(-len(text) // 120))
            r += 1
        r += 1
    ws.sheet_view.showGridLines = False
    return ws


# ----------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--history", default=str(HERE / "demo_history.csv"))
    ap.add_argument("--out", default="WoWForever_Gold.xlsx")
    ap.add_argument("--config", default=str(ROOT / "config.json"))
    ap.add_argument("--no-pq", action="store_true", help="skip embedding Power Query (for testing)")
    args = ap.parse_args()

    cfg = json.load(open(args.config, encoding="utf-8"))
    watch = {}
    for row in csv.DictReader(open(ROOT / "watchlist.csv", newline="", encoding="utf-8")):
        watch[int(row["item_id"])] = (row["name"], row["category"])
    de_rows = list(csv.DictReader(open(HERE / "de_table.csv", newline="", encoding="utf-8")))
    recipes = list(csv.DictReader(open(HERE / "recipes.csv", newline="", encoding="utf-8")))
    history = list(csv.DictReader(open(args.history, newline="", encoding="utf-8"))) if Path(args.history).exists() else []
    brackets = []
    for d in de_rows:
        b = (int(d["req_min"]), int(d["req_max"]), d["ilvl_approx"])
        if b not in brackets:
            brackets.append(b)

    url, mcode = m_code(cfg)
    wb = Workbook()
    wb._named_styles["Normal"].font = F_BASE
    build_start(wb, cfg, url)
    prices, p0, p_last = build_prices(wb, watch)
    build_de_table(wb, watch, de_rows)
    build_disenchant(wb, brackets)
    build_crafting(wb, recipes)
    build_trends(wb, "Bronze Bar")
    build_timing(wb, list(range(p0, p_last + 1)), "Copper Ore")
    build_settings(wb, cfg, url)
    build_data(wb, history)
    order = ["Start Here", "Prices", "Disenchant", "Crafting", "Trends", "Timing", "DE Table", "Settings", "Data"]
    wb._sheets = [wb[n] for n in order]
    for ws in wb.worksheets:
        if ws.title == "Data":
            continue
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(args.out)
    if not args.no_pq:
        info = pq_inject.inject(args.out, "PriceHistory", "PriceHistory", mcode)
        print("Power Query embedded:", info)
    print(f"wrote {args.out} ({len(history)} history rows, {len(watch)} items)")


if __name__ == "__main__":
    main()
