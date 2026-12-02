#!/usr/bin/env python3
"""Build WoWForever_Gold.xlsx: game plan, BoE sniping, farm routes, price trends, timing
heatmaps, disenchant and crafting profit.

    /usr/bin/python3 -m pip install --user openpyxl
    /usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --live
    /usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --out WoWForever_Gold.xlsx

Use the macOS system Python (/usr/bin/python3): with Homebrew installed, plain python3/pip3
are Homebrew's Python, which refuses `pip install --user` and won't see openpyxl.

--history  history.csv written by logger/tsm_logger.py. Its rows become the cached data
           in the Data sheet; Excel replaces them on Data > Refresh All.
           Default: workbook/demo_history.csv (real Normal-Alliance snapshots, Nov 15-29 2026).
--out      Where to write. If a workbook is already there, the blue input cells in it (Settings,
           price overrides, checkers, farm yields, the on-demand report) are carried into the
           new build, and the old file is copied to backups/ next to it first. Refuses to
           overwrite a file that is open in Excel (Excel's ~$ lock file is next to it) unless --force.
--live     Write to the live copy on the NAS: <live_dir_mac>/WoWForever_Gold.xlsx from config.local.json.

Power Query sources: prices from config.json (github_owner / github_repo / data_branch); the AI
report from config.local.json: report_url (a secret gist; works in Windows and Mac Excel), else
live_dir_pc (a Windows network path). config.local.json is gitignored.

Prices are shown in silver. Formulas stick to functions LibreOffice can also evaluate
(SUMIFS/AVERAGEIFS/MAXIFS/INDEX/MATCH/LARGE), so the file can be checked headlessly.
"""

import argparse
import csv
import glob
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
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

WORKBOOK_NAME = "WoWForever_Gold.xlsx"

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
FILL_GREEN = PatternFill("solid", start_color="C6EFCE")
FILL_RED = PatternFill("solid", start_color="FFC7CE")
FILL_YELLOW = PatternFill("solid", start_color="FFEB9C")
FILL_ORANGE = PatternFill("solid", start_color="FCE4D6")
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
RATE = '0.0;-0.0;"-"'

BASIS_OPTIONS = ["Recent", "Min Buyout", "Market Value", "Historical", "Region Market"]
DE_TYPES = ["Green Armor", "Green Weapon", "Blue"]
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
BLOCKS = ["12a-3a", "3a-6a", "6a-9a", "9a-12p", "12p-3p", "3p-6p", "6p-9p", "9p-12a"]
HISTORY_COLUMNS = ["snapshot_local", "date_local", "weekday_num", "weekday", "block", "block_label",
                   "hour_local", "item_id", "name", "category", "recent", "min_buyout", "market_value",
                   "historical", "baseline", "idx", "region_market", "region_avg_sale",
                   "region_sale_rate", "region_sold_per_day", "ah", "snapshot_utc"]
REPORT_COLUMNS = ["generated", "data_through", "section", "rank", "headline", "detail",
                  "profit_per_day_s", "sells", "confidence"]
# market.csv / movers.csv from the logger (same order as MARKET_COLUMNS / MOVERS_COLUMNS in tsm_logger.py)
MARKET_COLUMNS = ["snapshot_local", "date_local", "group", "items", "median_idx", "weighted_idx",
                  "share_up", "share_down", "snapshot_utc"]
MOVERS_COLUMNS = ["key", "direction", "rank", "item_id", "name", "category", "watched", "recent", "baseline",
                  "change_vs_7d", "change_vs_day_ago", "region_sold_per_day", "region_sale_rate",
                  "market_value", "snapshot_local"]
MARKET_TYPES = {"snapshot_local": "type datetime", "date_local": "type date", "group": "type text",
                "items": "Int64.Type", "snapshot_utc": "type text"}
MOVERS_TYPES = {"key": "type text", "direction": "type text", "rank": "Int64.Type", "item_id": "Int64.Type",
                "name": "type text", "category": "type text", "watched": "type text", "recent": "Int64.Type",
                "baseline": "Int64.Type", "market_value": "Int64.Type", "snapshot_local": "type datetime"}
MARKET_ALL = "All traded items"
MD, MV = "'Market Data'", "'Movers Data'"
# daily.csv from the logger: one row per watchlist item per day for ALL history (same order as tsm_logger.py)
DAILY_COLUMNS = ["date_local", "month", "item_id", "name", "category", "snapshots", "avg_recent",
                 "low_recent", "high_recent", "avg_market_value", "region_avg_sale", "region_sold_per_day"]
DAILY_TYPES = {"date_local": "type date", "month": "Int64.Type", "item_id": "Int64.Type", "name": "type text",
               "category": "type text", "snapshots": "Int64.Type", "avg_recent": "Int64.Type",
               "low_recent": "Int64.Type", "high_recent": "Int64.Type", "avg_market_value": "Int64.Type",
               "region_avg_sale": "Int64.Type"}
DD = "'Daily Data'"
LONG_MONTHS = 24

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

# Settings tab, top to bottom. ("input", name, label, default, number format, note); every input
# and calc gets a workbook-level name, so formulas (and report/report_inputs.py) read them by name.
SETTINGS = [
    ("section", "Your character"),
    ("input", "CharLevel", "Character level (your highest)", 33, "0",
     "The Farms tab picks routes where every mob is at least 'Levels above mobs' (Farming, below) under you, "
     "so you can walk through and get to a mailbox."),
    ("input", "NetGold", "Net gold on hand (g)", 15, "#,##0.00",
     "Your bankroll, in gold. The BoE Sniper tab sizes buys from it. Update it when it changes."),
    ("input", "SkillMining", "Mining skill", None, "0",
     "Which ore the Farms tab counts: Tin 65, Silver 75, Iron 125, Gold 155, Mithril 175, Truesilver 230, "
     "Thorium 245. Blank = not checked."),
    ("input", "SkillBlacksmithing", "Blacksmithing skill", None, "0", "The Crafting tab marks the recipes you can make."),
    ("input", "SkillEnchanting", "Enchanting skill", None, "0",
     "Any item can be disenchanted from skill 1 in Forever. The Arcane Salvager needs 140."),
    ("input", "SkillFishing", "Fishing skill", None, "0",
     "Gates fishing routes on the Farms tab. Zone fishing levels there are approximate."),
    ("input", "SkillCooking", "Cooking skill", None, "0", "The Crafting tab marks the cooking recipes you can make."),
    ("section", "Prices and disenchanting"),
    ("input", "PriceBasis", "Price basis for calculators", "Recent", None,
     "Recent = TSM's value from the latest scan only (best for timing). Min Buyout = cheapest listing now. "
     "Market Value = TSM's smoothed ~2-week value. Region Market = US-wide daily value."),
    ("input", "AHCut", "Auction house cut", 0.05, PCT_PLAIN, "Classic AH cut. Applied to everything you sell."),
    ("input", "SalvagerOn", "Arcane Salvager in use", "Yes", None,
     "Yes adds the Salvager bonus to green disenchants and charges its cost."),
    ("input", "SalvagerChance", "Salvager extra-material chance", 0.5, PCT_PLAIN,
     "Chance of +1 dust or essence per disenchant. From the original sheet author's 7,000+ disenchant test. "
     "Shards are not affected."),
    ("input", "DEsPerSalvager", "Disenchants per Salvager placement", 100, COUNT,
     "Your estimate. Each placement costs 2 Vision Dust + 1 Lesser Nether Essence; this spreads that cost per disenchant."),
    ("input", "TargetMargin", "Target margin on disenchant buys", 0.2, PCT_PLAIN,
     "Max Buy = expected value x (1 - margin). 20% leaves room for RNG and undercutting."),
    ("input", "SignalThreshold", "Cheap / Pricey signal threshold", 0.1, PCT_PLAIN,
     "Prices tab flags an item Cheap or Pricey when Recent is this far from its 7-day average."),
    ("input", "MinObs", "Min observations per timing cell", 3, COUNT,
     "Timing cells stay blank until they have this many snapshots. Raise it once you have more data."),
    ("section", "Flips and sales speed"),
    ("input", "FlipMargin", "Target margin on flips", 0.2, PCT_PLAIN,
     "Buy to resell only if the resale price after the AH cut beats your cost by this much."),
    ("input", "MaxShareGold", "Most of your gold on one purchase", 0.25, PCT_PLAIN,
     "The flip checker flags any buy bigger than this share of your gold."),
    ("input", "MinProfitPerDay", "Smallest profit per day worth a buy (s)", 5, SILVER,
     "Buy picks that would make less than this per day (after the AH cut, at the speed you can sell) are left "
     "out as not worth a trip to the auction house."),
    ("input", "MinSaleRate", "Minimum sale rate for flips", 0.2, "0.00",
     "TSM's region sale rate: the share of auctions that sell (0.20 = 1 in 5). Slower items tie up your gold."),
    ("input", "MinSoldPerDay", "Minimum region sales per day for flips", 1, "#,##0.0",
     "Used in the TSM flip string. Region = all 4 US Forever auction houses."),
    ("input", "AHShare", "This auction house's share of US sales", 0.25, PCT_PLAIN,
     "TSM's region numbers cover all 4 US Forever houses (Normal and PvP, Alliance and Horde). "
     "25% assumes they're about equal."),
    ("input", "YourShare", "Your share of this house's sales", 0.1, PCT_PLAIN,
     "How much of this house's daily sales you can win by posting at the lowest price. "
     "Every 'You Can Sell / Day' number uses it."),
    ("section", "Farming"),
    ("input", "LevelGap", "Levels above mobs for an easy farm", 5, "0",
     "A route is Easy when you're at least this many levels above its toughest mob. Forever mobs respawn fast, "
     "so out-leveling matters."),
    ("input", "FarmHours", "Hours you farm per day", 2, "0.0",
     "Checks whether you'd farm more of something than you can sell."),
    ("input", "MailRuns", "Mail runs per hour of farming", 1, "0.0",
     "Each run costs a round trip to the route's mailbox, so a far mailbox lowers the hourly value."),
    ("input", "PvPPenalty", "Ranking penalty for contested zones", 0.25, PCT_PLAIN,
     "Contested zones stay on the list with a PvP flag. This lowers their rank so Alliance zones win when "
     "the value is close."),
    ("section", "Weekend planner"),
    ("input", "WeekendHours", "Hours you can play in a weekend", 8, "0.0",
     "The Planner tab marks a level or skill goal 'Fits a weekend' when your speeds there say you can reach it in "
     "this many hours."),
    ("input", "LevelGoldPerHour", "Gold you make per hour while leveling (s)", 80, SILVER,
     "Quest rewards, vendor loot and greens while you level. The Planner subtracts it from the farming you skip, "
     "so leveling costs less the more you make. Rough guess: check yours after a session."),
    ("input", "PaybackLimit", "Longest payback worth it (hours of play)", 20, "0",
     "A goal only counts as worth it when its extra gold pays back the hours it takes within this many hours of "
     "play. Longer ones show 'Slow payback'."),
    ("section", "About this file"),
    ("info", "ah"), ("info", "tz"), ("info", "url"), ("info", "report"), ("info", "live"),
    ("section", "Calculated"),
    ("calc", "BasisNum", "Price basis number", "=MATCH(PriceBasis,BasisOptions,0)", "0", ""),
    ("calc", "SalvagerPlacement", "Salvager cost per placement (s)",
     "=IFERROR(2*INDEX(PriceUsed,MATCH(11137,PriceIDs,0))+INDEX(PriceUsed,MATCH(11174,PriceIDs,0)),0)", SILVER,
     "2 x Vision Dust + 1 x Lesser Nether Essence at the price basis above."),
    ("calc", "SalvagerCostPerDE", "Salvager cost per disenchant (s)",
     '=IF(SalvagerOn="Yes",IFERROR(SalvagerPlacement/DEsPerSalvager,0),0)', SILVER, ""),
    ("calc", "SalvagerCheck", "Salvager check",
     '=IF(SalvagerOn<>"Yes","Off",IF(SkillEnchanting="","Set your Enchanting skill above",'
     'IF(SkillEnchanting>=140,"OK","Needs Enchanting 140")))', None, "The Arcane Salvager needs Enchanting 140."),
    ("calc", "GoldS", "Your gold in silver", "=NetGold*100", SILVER, ""),
    ("calc", "MaxBuyOne", "Most to spend on one purchase (s)", "=GoldS*MaxShareGold", SILVER, ""),
    ("calc", "SalesShare", "Share of US region sales you can sell", "=AHShare*YourShare", "0.0%",
     "Every 'You Can Sell / Day' number = region sold per day x this."),
    ("calc", "GreyLevel", "Mobs at or below this level are grey to you",
     "=IF(CharLevel<=5,0,IF(CharLevel<40,CharLevel-INT(CharLevel/10)-5,CharLevel-INT(CharLevel/5)-1))", "0",
     "Classic grey-level rule."),
    ("calc", "EasyMobMax", "Easy routes: toughest mob at or below", "=CharLevel-LevelGap", "0", ""),
    ("calc", "LatestSnap", "Latest snapshot in data", "=MAX(Data!$A:$A)", DT, ""),
    ("calc", "DataRows", "Data rows", "=COUNT(Data!$H:$H)", COUNT, ""),
    ("calc", "DataMode", "Data mode", '=IF(COUNTIF(Data!$U:$U,"*DEMO*")>0,"DEMO","LIVE")', None, ""),
]
SETTINGS_INPUT_NAMES = [s[1] for s in SETTINGS if s[0] == "input"]

# Weekend planner defaults (Planner tab, blue cells; rough guesses Stephen edits from his own /played)
LEVEL_RATES = [(20, 1.5), (30, 2.0), (35, 2.25), (40, 2.5), (45, 3.0), (50, 3.5), (55, 4.0)]  # (from level, hours/level)
SKILL_RATES = [("Mining", 15, "Yes"), ("Fishing", 10, "Yes"), ("Cooking", 40, "No"), ("Blacksmithing", 25, "No"),
               ("Enchanting", 20, "No")]  # (profession, skill points per hour, earns while raising it?)
PLANNER_PROFS = [p for p, _, _ in SKILL_RATES]
PLANNER_LEVELS = 12
PLANNER_TABLE_NAMES = ["LevelFrom", "LevelHours", "SkillProf", "SkillRate", "SkillEarns"]


def planner_skill_goals(yields, recipes, watch, routes):
    """[(profession, skill, what it opens)] for every skill threshold above 1 in farm_yields.csv and recipes.csv.
    Shared by the Planner tab and report_inputs.py, so both list the same goals."""
    zone = {r["route_id"]: r["zone"] for r in routes}
    goals = {}
    for y in yields:
        if y.get("skill") and y.get("min_skill") and int(y["min_skill"]) > 1:
            g = goals.setdefault((y["skill"], int(y["min_skill"])), {"items": [], "zones": [], "recipes": []})
            nm = watch.get(int(y["item_id"]), (str(y["item_id"]), ""))[0]
            if nm not in g["items"]:
                g["items"].append(nm)
            z = zone.get(y["route_id"], y["route_id"])
            if z not in g["zones"]:
                g["zones"].append(z)
    for rec in recipes:
        if int(rec["skill"]) > 1:
            goals.setdefault((rec["profession"], int(rec["skill"])), {"items": [], "zones": [], "recipes": []})[
                "recipes"].append(rec["recipe"])
    out = []
    for prof, thr in sorted(goals, key=lambda k: (PLANNER_PROFS.index(k[0]) if k[0] in PLANNER_PROFS else 99, k[1])):
        if prof not in PLANNER_PROFS:
            continue
        g = goals[(prof, thr)]
        parts = []
        if g["items"]:
            zs = g["zones"]
            parts.append(", ".join(g["items"]) + " (" + ", ".join(zs[:3]) + (f" +{len(zs) - 3} more" if len(zs) > 3 else "") + ")")
        if g["recipes"]:
            parts.append(", ".join(g["recipes"]))
        out.append((prof, thr, "; ".join(parts)))
    return out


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


def verdict_colors(ws, rng, mapping):
    for txt, fill in mapping:
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=fill))


def tsm_money(cell):
    """Formula text: the silver value in `cell` as TSM money (1g23s45c), rounded down to the copper."""
    c = f"INT(ROUND({cell}*100,6))"
    return (f'IF(N({cell})<=0,"0c",IF(INT({c}/10000)>0,INT({c}/10000)&"g","")&'
            f'IF(MOD(INT({c}/100),100)>0,MOD(INT({c}/100),100)&"s","")&IF(MOD({c},100)>0,MOD({c},100)&"c",""))')


def load_local():
    p = ROOT / "config.local.json"
    if not p.exists():
        return {}
    cfg = json.load(open(p, encoding="utf-8"))
    out = dict(cfg)
    if cfg.get("live_dir_pc"):
        pc = cfg["live_dir_pc"].rstrip("\\")
        out["report_pc"] = pc + "\\report\\report.csv"
        out["workbook_pc"] = pc + "\\" + WORKBOOK_NAME
    if cfg.get("live_dir_mac"):
        out["workbook_mac"] = str(Path(cfg["live_dir_mac"]) / WORKBOOK_NAME)
        out["report_dir_mac"] = str(Path(cfg["live_dir_mac"]) / "report")
    owner = (cfg.get("report_url") or "").split("gist.githubusercontent.com/")[-1].split("/")[0]
    if cfg.get("report_gist_id") and owner and "gist.githubusercontent.com/" in (cfg.get("report_url") or ""):
        out["weekly_url"] = f"https://gist.github.com/{owner}/{cfg['report_gist_id']}#file-weekly-md"
    return out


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


def m_code_report(source):
    """The AI report CSV: a URL (the secret gist, works in Windows and Mac Excel) or a file path.
    Falls back to a one-row note naming the error when it can't be loaded, so Refresh All never
    fails on it."""
    src = source.replace('"', '""')
    web = source.lower().startswith("http")
    fetch = "Web.Contents(Source)" if web else "File.Contents(Source)"
    cols = "{" + ", ".join(f'"{c}"' for c in REPORT_COLUMNS) + "}"
    types = {"rank": "Int64.Type", "profit_per_day_s": "type number"}
    pairs = ", ".join('{"%s", %s}' % (c, types.get(c, "type text")) for c in REPORT_COLUMNS)
    hint = ("Refresh All again later. If it keeps failing, check the Mac mini's daily report task." if web else
            "Open this workbook on a Windows PC on your home network and Refresh All.")
    note = f'"Couldn\'t load " & Source & " (" & ErrText & "). {hint}"'
    return f'''let
    Source = "{src}",
    Attempt = try Table.Buffer(Table.PromoteHeaders(Csv.Document({fetch}, [Delimiter=",", Columns={len(REPORT_COLUMNS)}, Encoding=65001, QuoteStyle=QuoteStyle.Csv]), [PromoteAllScalars=true])),
    ErrText = try Attempt[Error][Message] otherwise "unknown error",
    Fallback = #table({cols}, {{{{"", "", "Note", "1", "AI report not loaded", {note}, "", "", ""}}}}),
    Result = if Attempt[HasError] then Fallback else Attempt[Value],
    BlanksToNull = Table.ReplaceValue(Result, "", null, Replacer.ReplaceValue, Table.ColumnNames(Result)),
    Typed = Table.TransformColumnTypes(BlanksToNull, {{{pairs}}}, "en-US")
in
    Typed'''


def m_code_csv(cfg, filename, columns, types):
    """Another CSV on the data branch (market.csv, movers.csv). Falls back to an empty table, so
    Refresh All never fails on it (e.g. before the logger has written the file)."""
    url = (f"https://raw.githubusercontent.com/{cfg['github_owner']}/{cfg['github_repo']}/"
           f"{cfg.get('data_branch', 'data')}/{filename}")
    cols = "{" + ", ".join(f'"{c}"' for c in columns) + "}"
    pairs = ", ".join('{"%s", %s}' % (c, types.get(c, "type number")) for c in columns)
    return f'''let
    Attempt = try Table.PromoteHeaders(Csv.Document(Web.Contents("{url}"), [Delimiter=",", Columns={len(columns)}, Encoding=65001, QuoteStyle=QuoteStyle.Csv]), [PromoteAllScalars=true]) otherwise #table({cols}, {{}}),
    BlanksToNull = Table.ReplaceValue(Attempt, "", null, Replacer.ReplaceValue, Table.ColumnNames(Attempt)),
    Typed = Table.TransformColumnTypes(BlanksToNull, {{{pairs}}}, "en-US")
in
    Typed'''


# ----------------------------------------------------------------- sheets

def build_csv_table(wb, sheet, table, columns, types, rows, widths):
    """A data sheet holding one Power Query table, pre-filled from the local CSV (hidden: the Market tab shows it)."""
    ws = wb.create_sheet(sheet)
    ws.append(columns)
    for r in rows:
        out = []
        for c in columns:
            v, t = r.get(c, ""), types.get(c, "type number")
            if v in ("", None):
                out.append(None)
            elif t == "type datetime":
                out.append(datetime.strptime(v, "%Y-%m-%d %H:%M"))
            elif t == "type date":
                out.append(datetime.strptime(v, "%Y-%m-%d").date())
            elif t == "Int64.Type":
                out.append(int(float(v)))
            elif t == "type number":
                out.append(float(v))
            else:
                out.append(v)
        ws.append(out)
    if not rows:
        ws.append([None] * len(columns))
    n = max(len(rows), 1)
    tbl = Table(displayName=table, ref=f"A1:{get_column_letter(len(columns))}{n + 1}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tbl)
    for i, c in enumerate(columns, start=1):
        fmt = {"type datetime": "yyyy-mm-dd hh:mm", "type date": "yyyy-mm-dd"}.get(types.get(c, ""))
        if fmt:
            for row in ws.iter_rows(min_row=2, max_row=n + 1, min_col=i, max_col=i):
                row[0].number_format = fmt
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = "9CA3AF"
    ws.sheet_state = "hidden"
    return ws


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


def build_report_data(wb, configured):
    ws = wb.create_sheet("Report Data")
    ws.append(REPORT_COLUMNS)
    if configured:
        ws.append(["", "", "Note", 1, "No AI report loaded yet",
                   "Refresh All on a PC on your home network loads the report the Mac mini writes each morning.",
                   None, "", ""])
    else:
        ws.append(["", "", "Note", 1, "AI report not set up",
                   "Set live_dir_pc in config.local.json on the Mac mini and rebuild this workbook.", None, "", ""])
    tbl = Table(displayName="AIReport", ref=f"A1:{get_column_letter(len(REPORT_COLUMNS))}2")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tbl)
    for i, w in enumerate([18, 18, 11, 6, 40, 90, 12, 28, 11], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = "9CA3AF"
    return ws


def build_settings(wb, cfg, url, local):
    ws = wb.create_sheet("Settings")
    title(ws, "Settings", "Blue cells on yellow are yours to change. Everything else is calculated. Save after "
                          "changing them: the Mac mini's daily report reads the saved copy on your NAS.")
    hdr(ws, 3, 2, ["Setting", "Value", "What it does"], [38, 24, 95])
    ws.column_dimensions["A"].width = 3
    info = {
        "ah": ("Auction house", f"{cfg['auction_house']} ({cfg['region'].upper()})", "Set in the logger's config.json."),
        "tz": ("Time zone for weekday / time of day", cfg["timezone"], "Set in the logger's config.json."),
        "url": ("Price data (Power Query PriceHistory)", url,
                "Change in Data > Queries & Connections > PriceHistory > Edit > Advanced Editor, or rebuild with "
                "build_workbook.py."),
        "report": ("AI report (Power Query AIReport)", local.get("report_src", "Not set up"),
                   "Written at 4 AM by Claude on the Mac mini, saved on your NAS and mirrored to this secret (unlisted) "
                   "GitHub gist, so it loads on any device. Anyone with the link can read it. Set in config.local.json."),
        "live": ("Live copy of this workbook", local.get("workbook_pc", "-"),
                 "Open it from here so the daily report sees your Settings. The NAS has no AutoSave, so save after "
                 "changes."),
    }
    dv_list = DataValidation(type="list", formula1="=BasisOptions", allow_blank=False)
    dv_yes = DataValidation(type="list", formula1="=YesNo", allow_blank=False)
    dv_level = DataValidation(type="whole", operator="between", formula1="1", formula2="60", allow_blank=False)
    dv_skill = DataValidation(type="whole", operator="between", formula1="0", formula2="300", allow_blank=True)
    for dv in (dv_list, dv_yes, dv_level, dv_skill):
        ws.add_data_validation(dv)
    r = 4
    for spec in SETTINGS:
        kind = spec[0]
        if kind == "section":
            r += 1 if r > 4 else 0
            section(ws, f"B{r}", spec[1])
            ws[f"C{r}"].border = BOTTOM
            ws[f"D{r}"].border = BOTTOM
            ws.row_dimensions[r].height = 20
            r += 1
            continue
        if kind == "input":
            _, nm, label, val, fmt, note = spec
            c = ws.cell(row=r, column=3, value=val)
            as_input(c, fmt)
            name(wb, nm, f"Settings!$C${r}")
            if nm == "PriceBasis":
                dv_list.add(f"C{r}")
            elif nm == "SalvagerOn":
                dv_yes.add(f"C{r}")
            elif nm == "CharLevel":
                dv_level.add(f"C{r}")
            elif nm.startswith("Skill"):
                dv_skill.add(f"C{r}")
        elif kind == "info":
            label, val, note = info[spec[1]]
            ws.cell(row=r, column=3, value=val).alignment = Alignment(wrap_text=True, vertical="top")
        else:  # calc
            _, nm, label, formula, fmt, note = spec
            c = ws.cell(row=r, column=3, value=formula)
            if fmt:
                c.number_format = fmt
            name(wb, nm, f"Settings!$C${r}")
        ws.cell(row=r, column=2, value=label).font = F_BOLD
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
        if kind != "info":
            ws.cell(row=r, column=3).alignment = Alignment(vertical="top", horizontal="left")
        ws.cell(row=r, column=4, value=note).alignment = WRAP
        lines = max(1, -(-len(note) // 105))
        if kind == "info" and len(str(val)) > 24:
            lines = max(lines, -(-len(str(val)) // 24))
        ws.row_dimensions[r].height = 15 * lines
        r += 1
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
    name(wb, "BasisOptions", "Settings!$F$4:$F$8")
    name(wb, "YesNo", "Settings!$G$4:$G$5")
    name(wb, "DETypes", "Settings!$H$4:$H$6")
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = "6B7280"
    return ws


def build_market(wb, groups):
    """Market-wide gauges from the logger: every item on the auction house, not just the watchlist.
    groups: group names in table order ("All traded items" first, then the watchlist categories)."""
    ws = wb.create_sheet("Market")
    ws.sheet_properties.tabColor = "7C3AED"
    title(ws, "Market pulse",
          "Every item on the auction house, not just yours. Price index = price now / that item's median over the "
          "previous 7 days (1.00 = normal, 1.20 = 20% above). Traded items = 5+ sold a day in the US region.")
    ws.merge_cells("A2:N2")
    for cell, label in (("A3", "Latest snapshot:"), ("D3", "A day before:"), ("G3", "A week before:"), ("A4", "Chart group:")):
        ws[cell] = label
        ws[cell].font = F_BOLD
    ws["B3"] = f"=MAX({MD}!$A:$A)"
    ws["E3"] = f'=IFERROR(_xlfn.MAXIFS({MD}!$A:$A,{MD}!$A:$A,"<="&($B$3-20/24)),0)'
    ws["H3"] = f'=IFERROR(_xlfn.MAXIFS({MD}!$A:$A,{MD}!$A:$A,"<="&($B$3-6.5)),0)'
    for c in ("B3", "E3", "H3"):
        ws[c].number_format = DT
    name(wb, "MarketLatest", "Market!$B$3")
    ws["B4"] = MARKET_ALL
    as_input(ws["B4"])
    ws["C4"] = "Pick any group from the table below for the chart."
    ws["C4"].font = F_GREY

    section(ws, "A6", "By group, latest snapshot")
    heads = ["Group", "Items", "Price Index", "Index a Day Before", "Index a Week Before", "Weighted Index",
             "Share 5%+ Up", "Share 5%+ Down"]
    hdr(ws, 7, 1, heads, [24, 8, 10, 11, 11, 10, 10, 10], height=32)
    g0 = 8

    def at(col, snap, r):
        crit = f"{MD}!$C:$C,$A{r},{MD}!$A:$A,{snap},{MD}!$D:$D,\">0\""
        return f'IF(COUNTIFS({crit})=0,"",SUMIFS({MD}!${col}:${col},{crit}))'
    for i, g in enumerate(groups):
        r = g0 + i
        ws.cell(row=r, column=1, value=g).font = F_BOLD if g == MARKET_ALL else F_BASE
        ws.cell(row=r, column=2, value=f"={at('D', '$B$3', r)}").number_format = COUNT
        for col, src, snap, fmt in ((3, "E", "$B$3", IDX), (4, "E", "$E$3", IDX), (5, "E", "$H$3", IDX),
                                    (6, "F", "$B$3", IDX), (7, "G", "$B$3", PCT_PLAIN), (8, "H", "$B$3", PCT_PLAIN)):
            ws.cell(row=r, column=col, value=f"={at(src, snap, r)}").number_format = fmt
    g_last = g0 + len(groups) - 1
    scale = ColorScaleRule(start_type="num", start_value=0.9, start_color="63BE7B", mid_type="num", mid_value=1,
                           mid_color="FFFFFF", end_type="num", end_value=1.1, end_color="F8A35B")
    ws.conditional_formatting.add(f"C{g0}:F{g_last}", scale)
    name(wb, "MarketGroups", f"Market!$A${g0}:$A${g_last}")
    dv = DataValidation(type="list", formula1="=MarketGroups", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B4")
    ws.cell(row=g_last + 1, column=1, value="Green = below normal (cheap), orange = above (pricey). Weighted Index "
                                            "weights items by gold traded per day.").font = F_GREY

    # 30-day trend of the picked group (hidden helpers in X:AA, chart on the right)
    for k in range(30):
        r = g0 + k
        ws.cell(row=r, column=24, value=("=INT($B$3)-29" if k == 0 else f"=X{r - 1}+1")).number_format = DAY
        crit = f'{MD}!$C:$C,$B$4,{MD}!$B:$B,$X{r},{MD}!$D:$D,">0"'
        ws.cell(row=r, column=25, value=f"=IF(COUNTIFS({crit})=0,NA(),AVERAGEIFS({MD}!$E:$E,{crit}))")
        ws.cell(row=r, column=26, value=1)
    ws["X7"], ws["Y7"], ws["Z7"] = "Day", "Price index", "Normal (1.00)"
    for col in ("X", "Y", "Z", "AA"):
        ws.column_dimensions[col].hidden = True
    ch = LineChart()
    ch.title = None
    ch.height, ch.width = 7.5, 15
    ch.y_axis.title = "price index"
    ch.y_axis.number_format = "0.00"
    ch.x_axis.number_format = "m/d"
    ch.x_axis.tickLblSkip = 3
    ch.add_data(Reference(ws, min_col=25, max_col=26, min_row=7, max_row=g0 + 29), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=24, min_row=g0, max_row=g0 + 29))
    ch.series[0].graphicalProperties.line.solidFill = "7C3AED"
    ch.series[0].graphicalProperties.line.width = 22000
    ch.series[1].graphicalProperties.line.solidFill = "9CA3AF"
    ch.series[1].graphicalProperties.line.dashStyle = "dash"
    for s in ch.series:
        s.smooth = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.roundedCorners = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.display_blanks = "gap"
    ch.visible_cells_only = False
    ws.add_chart(ch, "J5")

    # biggest movers across every traded item (MATCH row in hidden column X)
    r = max(g_last + 3, g0 + 31)
    heads = ["Item", "Category", "On Watchlist", "Now (s)", "7-Day Median (s)", "vs 7-Day", "vs a Day Before",
             "Region Sold / Day", "Region Sale Rate"]
    for direction, label in (("up", "Biggest risers vs their 7-day median (25+ sold a day in the region)"),
                             ("down", "Biggest fallers vs their 7-day median")):
        section(ws, f"A{r}", label)
        hdr(ws, r + 1, 1, heads, height=32)
        for k in range(1, 16):
            rr = r + 1 + k
            ws.cell(row=rr, column=24, value=f'=IFERROR(MATCH("{direction}-{k}",{MV}!$A:$A,0),"")')
            m = f"$X{rr}"
            for col, src, fmt in ((1, "E", None), (2, "F", None), (3, "G", None), (4, "H", SILVER), (5, "I", SILVER),
                                  (6, "J", PCT), (7, "K", PCT), (8, "L", '#,##0'), (9, "M", '0%')):
                f = f"INDEX({MV}!${src}:${src},{m})"
                if src in ("H", "I"):
                    f += "/100"
                elif src == "G":
                    f = f'IF({f}="Y","Yes","")'
                elif src == "E":
                    f = f'"{k}. "&T({f})'
                elif src == "F":
                    f = f"T({f})"
                c = ws.cell(row=rr, column=col, value=f'=IF({m}="","",{f})')
                if fmt:
                    c.number_format = fmt
            ws.cell(row=rr, column=1).font = F_BOLD
        ws.cell(row=r + 2, column=1).value = (f'=IF($X{r + 2}="","Nothing yet (the logger needs a few snapshots).",'
                                              f'"1. "&T(INDEX({MV}!$E:$E,$X{r + 2})))')
        r += 19
    ws.cell(row=r - 1, column=1, value="Risers and fallers skip items worth under 1s and prices more than 3x away from "
                                       "the US-region market value (one-off absurd listings).").font = F_GREY
    for col, w in (("A", 34), ("B", 12), ("I", 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False
    return ws, g0, g_last


def build_prices(wb, watch, uses=None):
    uses = uses or {}
    ws = wb.create_sheet("Prices")
    title(ws, "Prices (silver)", None)
    ws["A2"] = ('="Calculators use: "&PriceBasis&"   |   Latest snapshot: "&TEXT(LatestSnap,"ddd m/d h:mm AM/PM")'
                '&"   |   "&IF(DataMode="DEMO","DEMO DATA until your logger runs","Live data")'
                '&"   |   You can sell "&TEXT(SalesShare,"0.0%")&" of US region sales (Settings)"')
    ws["A2"].font = F_SUB
    heads = ["Item ID", "Item", "Category", "Recent", "Min Buyout", "Market Value", "Historical",
             "Region Market", "Region Sold / Day", "Region Sale Rate", "Price Used", "Manual Override",
             "7-Day Avg (Recent)", "Now vs 7-Day", "Signal", "Last Snapshot", "Region Avg Sale",
             "You Can Sell / Day", "Profit / Item if Resold", "Profit / Day if Resold", "Buy Score", "Post Score",
             "Resell At", "Buy Below", "Use"]
    widths = [8, 26, 13, 10, 10, 10, 10, 10, 10, 9, 10, 10, 11, 10, 10, 19, 10, 10, 11, 11, 6, 6, 10, 10, 8]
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
        for col, src in ((4, "K"), (5, "L"), (6, "M"), (7, "N"), (8, "Q"), (17, "R")):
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
        # Resale: buy at Recent now, resell at the LOWEST of the 7-day average, TSM market value and the
        # region's average sale (W), so one spiky scan in a thin average can't make something look cheap.
        # Buy Below (X) keeps the flip margin. A buy pick (U) needs Recent <= Buy Below and fast sales.
        low = f"MIN(IF($M{r}>0,$M{r},9E+99),IF($F{r}>0,$F{r},9E+99),IF($Q{r}>0,$Q{r},9E+99))"
        ws.cell(row=r, column=23, value=f'=IF({low}>=9E+99,"",{low})').number_format = SILVER
        ws.cell(row=r, column=24, value=f'=IF(N($W{r})>0,$W{r}*(1-AHCut)*(1-FlipMargin),"")').number_format = SILVER
        ws.cell(row=r, column=18, value=f"=$I{r}*SalesShare").number_format = RATE
        ws.cell(row=r, column=19, value=f'=IF(AND($D{r}>0,N($W{r})>0),$W{r}*(1-AHCut)-$D{r},"")').number_format = SILVER
        ws.cell(row=r, column=20, value=f'=IF($S{r}="","",$S{r}*$R{r})').number_format = SILVER
        ws.cell(row=r, column=21,
                value=(f'=IF(AND(N($S{r})>0,$D{r}<=N($X{r}),$R{r}>=1,$J{r}>=MinSaleRate,N($T{r})>=MinProfitPerDay),'
                       f'$T{r}+ROW()/10^9,-1)'))
        # Use (Y): "watch" = market context only (raid consumables, herbs...), kept out of the Post picks
        ws.cell(row=r, column=25, value=uses.get(iid, "sell")).font = F_GREY
        ws.cell(row=r, column=22,
                value=f'=IF(AND($O{r}="Pricey",$D{r}>0,$M{r}>0,$Y{r}<>"watch"),($D{r}-$M{r})*(1-AHCut)*$R{r}+ROW()/10^9,-1)')
    last = r0 + len(watch) - 1
    ws.cell(row=last + 2, column=1, value="Add items: put the item ID in a blank row here and in watchlist.csv "
                                         "(the logger only collects watchlist items).").font = F_GREY
    ws.cell(row=last + 3, column=1, value="Profit if Resold = buy at Recent now, resell at Resell At (the lowest of the "
                                         "7-day average, TSM market value and region average sale) after the AH cut. "
                                         "Buy Below = the most to pay and keep your flip margin. Per Day = that x how "
                                         "many you can sell per day.").font = F_GREY
    ws.cell(row=last + 4, column=1, value="Use = watch: market context only (raid consumables, herbs and reagents you "
                                         "don't have). They stay out of the Post picks; set in watchlist.csv.").font = F_GREY
    verdict_colors(ws, f"O{r0}:O{last}", (("Cheap", FILL_GREEN), ("Pricey", FILL_ORANGE)))
    ws.conditional_formatting.add(f"K{r0}:K{last}", FormulaRule(formula=[f'$L{r0}<>""'],
                                                                fill=PatternFill("solid", start_color="FFF2CC")))
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:Y{last}"
    for col in ("U", "V"):
        ws.column_dimensions[col].hidden = True
    name(wb, "PriceIDs", "Prices!$A$5:$A$200")
    name(wb, "PriceNames", "Prices!$B$5:$B$200")
    name(wb, "PriceUsed", "Prices!$K$5:$K$200")
    name(wb, "SoldPerDay", "Prices!$I$5:$I$200")
    name(wb, "PriceNormal", "Prices!$W$5:$W$200")  # Resell At: lowest of 7-day avg, TSM market, region avg sale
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
    dv = DataValidation(type="list", formula1="=DETypes", allow_blank=True)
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
    verdict_colors(ws, f"J{ex}:J{ex + rows - 1}", (("BUY", FILL_GREEN), ("PASS", FILL_RED), ("Thin margin", FILL_YELLOW)))
    ws.freeze_panes = "A7"
    ws.sheet_properties.tabColor = "8B5CF6"
    return ws, r0, last, ex


def build_boe(wb, dis_r0, brackets):
    ws = wb.create_sheet("BoE Sniper")
    title(ws, "BoE Sniper", None)
    ws["A2"] = ('="Your gold: "&TEXT(NetGold,"#,##0.00")&"g   |   Most on one buy: "&TEXT(MaxBuyOne/100,"#,##0.00")'
                '&"g   |   Disenchant margin: "&TEXT(TargetMargin,"0%")&"   |   Flip margin: "&TEXT(FlipMargin,"0%")'
                '&"   |   Salvager: "&SalvagerOn&"   |   Silver unless marked"')
    ws["A2"].font = F_SUB
    section(ws, "A4", "1. Disenchant snipe limits: the most to pay for one item (silver, after the AH cut and your margin)")
    hdr(ws, 5, 1, ["Required Level", "Green Armor", "Green Weapon", "Blue", "Green (safe for both)",
                   "Green for TSM", "Blue for TSM", "Greens Your Gold Covers"], height=32)
    r0 = 6
    for i, (rmin, rmax, _il) in enumerate(brackets):
        r = r0 + i
        dr = dis_r0 + i
        ws.cell(row=r, column=1, value=f"{rmin}-{rmax}").alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=f"=Disenchant!$F${dr}")
        ws.cell(row=r, column=3, value=f"=Disenchant!$G${dr}")
        ws.cell(row=r, column=4, value=f"=Disenchant!$H${dr}")
        ws.cell(row=r, column=5, value=f"=MIN($B{r},$C{r})")
        for col in range(2, 6):
            ws.cell(row=r, column=col).number_format = SILVER
        ws.cell(row=r, column=5).font = F_BOLD
        ws.cell(row=r, column=6, value="=" + tsm_money(f"$E{r}")).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=7, value="=" + tsm_money(f"$D{r}")).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=8, value=f'=IF($E{r}>0,INT(GoldS/$E{r}),"")').number_format = COUNT
        # hidden helpers (V:X): required level and the nested TSM strings, built up bracket by bracket
        ws.cell(row=r, column=22, value=rmin)
        if i == 0:
            ws.cell(row=r, column=23, value=f"=$F{r}")
            ws.cell(row=r, column=24, value=f"=$G{r}")
        else:
            ws.cell(row=r, column=23, value=f'="ifgte(RequiredLevel, "&$V{r}&", "&$F{r}&", "&$W{r - 1}&")"')
            ws.cell(row=r, column=24, value=f'="ifgte(RequiredLevel, "&$V{r}&", "&$G{r}&", "&$X{r - 1}&")"')
        if i % 2:
            for col in range(1, 9):
                ws.cell(row=r, column=col).fill = FILL_BAND
    last = r0 + len(brackets) - 1
    for col in ("V", "W", "X"):
        ws.column_dimensions[col].hidden = True
    ws.cell(row=last + 1, column=1, value="From the Disenchant tab (Salvager and its cost included for greens). TSM "
                                         "can't tell armor from weapons in a price string, so 'safe for both' uses "
                                         "the lower of the two.").font = F_GREY

    s0 = last + 3
    section(ws, f"A{s0}", "2. TSM Sniper strings: copy one and paste it into a Sniper operation's Maximum Price")
    strings = [
        (s0 + 1, "Disenchant: greens and blues by required level",
         f'="ifeq(ItemQuality, 2, "&$W${last}&", ifeq(ItemQuality, 3, "&$X${last}&", 0))"', 96),
        (s0 + 2, "Flip: resell below market",
         '="ifgte(DBRegionSaleRate, "&TEXT(MinSaleRate,"0.00")&", ifgte(DBRegionSoldPerDay, "&TEXT(MinSoldPerDay,"0.0")'
         '&", min(DBMarket, DBRegionSaleAvg) * "&TEXT((1-AHCut)*(1-FlipMargin),"0.000")&", 0), 0)"', 30),
        (s0 + 3, "Both: snipe if either one pays", f'="max("&$B${s0 + 1}&", "&$B${s0 + 2}&")"', 110),
    ]
    for r, label, formula, height in strings:
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        ws.cell(row=r, column=1).alignment = WRAP
        ws.cell(row=r, column=2, value=formula)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=14)
        ws.cell(row=r, column=2).alignment = WRAP
        ws.cell(row=r, column=2).font = Font(name="Consolas", size=9)
        ws.row_dimensions[r].height = height
    notes = [
        "ItemQuality 2 = green, 3 = blue; epics and everything else get 0 (skipped). Limits come from the table above.",
        "Flip string: buys anything selling at least the minimum sale rate and sales per day (Settings) for under "
        "TSM's market value x (1 - AH cut) x (1 - flip margin).",
        "TSM checks a string when you paste it. If it shows an error, type the table's limits in as fixed prices. "
        "TSM's own Destroy price doesn't know about the Arcane Salvager, which is why these come from this workbook.",
    ]
    for k, txt in enumerate(notes):
        ws.cell(row=s0 + 4 + k, column=1, value=txt).font = F_GREY

    f0 = s0 + 9
    section(ws, f"A{f0}", "3. Flip checker: type in a listing you're looking at")
    ws.cell(row=f0 + 1, column=1,
            value="Blue cells are inputs; row 1 is an example. Items on the Prices tab fill the TSM columns themselves; "
                  "for anything else, copy them from the TSM tooltip. Silver: 2g 50s = 250.").font = F_GREY
    heads = ["Item", "Listing Price Each (s)", "Qty", "TSM Market (s)", "Region Avg Sale (s)", "Region Sale Rate",
             "Region Sold / Day", "Sell At (s)", "Profit Each (s)", "ROI", "Total Cost (s)", "Share of Your Gold",
             "Days to Sell", "Verdict"]
    h = f0 + 2
    hdr(ws, h, 1, heads, [30, 13, 13, 13, 13, 13, 13, 11, 11, 9, 11, 11, 10, 20], height=42)
    rows = 15
    look = "IFERROR(INDEX(Prices!${c}$5:${c}$200,MATCH($A{r},PriceNames,0)),\"\")"
    for k in range(rows):
        r = h + 1 + k
        for col, fmt in ((1, None), (2, SILVER), (3, "0"), (4, SILVER), (5, SILVER), (6, "0.00"), (7, "#,##0.0")):
            as_input(ws.cell(row=r, column=col), fmt)
        for col, src, cin in ((16, "F", "D"), (17, "Q", "E"), (18, "J", "F"), (19, "I", "G")):
            ws.cell(row=r, column=col,
                    value=f'=IF(${cin}{r}<>"",${cin}{r},IF($A{r}="","",{look.format(c=src, r=r)}))')
        ws.cell(row=r, column=8, value=(f'=IF(AND(N($P{r})>0,N($Q{r})>0),MIN($P{r},$Q{r}),'
                                        f'IF(MAX(N($P{r}),N($Q{r}))>0,MAX(N($P{r}),N($Q{r})),""))')).number_format = SILVER
        ws.cell(row=r, column=9, value=f'=IF(OR($B{r}="",$H{r}=""),"",$H{r}*(1-AHCut)-$B{r})').number_format = SILVER
        ws.cell(row=r, column=10, value=f'=IF(OR($I{r}="",N($B{r})=0),"",$I{r}/$B{r})').number_format = PCT
        ws.cell(row=r, column=11, value=f'=IF($B{r}="","",$B{r}*MAX(1,N($C{r})))').number_format = SILVER
        ws.cell(row=r, column=12, value=f'=IF(OR($K{r}="",GoldS<=0),"",$K{r}/GoldS)').number_format = PCT_PLAIN
        ws.cell(row=r, column=13,
                value=f'=IF(OR($B{r}="",N($S{r})<=0),"",MAX(1,N($C{r}))/($S{r}*SalesShare))').number_format = "0.0"
        ws.cell(row=r, column=14, value=(
            f'=IF($B{r}="","",IF($H{r}="","Need a price",IF($I{r}<=0,"PASS",IF($R{r}="","Add sale rate",'
            f'IF($R{r}<MinSaleRate,"Too slow",IF(AND($L{r}<>"",$L{r}>MaxShareGold),"Too big for your gold",'
            f'IF($I{r}>=$B{r}*FlipMargin,"BUY","Thin margin")))))))'))
        ws.cell(row=r, column=14).font = F_BOLD
    ex = h + 1
    for col, v in ((1, "Example: green bracers"), (2, 40), (3, 1), (4, 75), (5, 60), (6, 0.3), (7, 3)):
        ws.cell(row=ex, column=col, value=v)
    for col in ("P", "Q", "R", "S"):
        ws.column_dimensions[col].hidden = True
    verdict_colors(ws, f"N{ex}:N{ex + rows - 1}",
                   (("BUY", FILL_GREEN), ("PASS", FILL_RED), ("Thin margin", FILL_YELLOW), ("Too slow", FILL_YELLOW),
                    ("Too big for your gold", FILL_YELLOW), ("Add sale rate", FILL_YELLOW), ("Need a price", FILL_YELLOW)))
    ws.cell(row=ex + rows, column=1,
            value="Sell At = the lower of TSM market and region average sale. Days to Sell = Qty / (region sold per day x "
                  "your share of sales).").font = F_GREY
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = "EC4899"
    return ws, ex


def build_farms(wb, routes, yields, watch):
    ws = wb.create_sheet("Farms")
    title(ws, "Farm finder", None)
    ws["A2"] = ('="Level "&CharLevel&": easy routes have every mob at level "&EasyMobMax&" or lower (grey to you at "'
                '&GreyLevel&" and below). Silver per hour at the price basis, after the AH cut. Rank 1-3 are highlighted."')
    ws["A2"].font = F_SUB
    ws["A3"] = ("Zone levels, mailboxes and yields are Classic-era estimates; Forever may differ, and '(verify)' marks the "
                "shakiest. Blue cells are yours: replace the per-hour guesses with your own counts after a run.")
    ws["A3"].font = F_GREY
    heads = ["Rank", "Zone", "Route", "Mob Levels", "Control", "Mailbox", "Mail Trip (min, one way)",
             "You vs Toughest Mob", "Easy?", "Skills", "Value / Hour (s)", "After Mail Runs (s/h)",
             "Ranking Value (s/h)", "Sells Fast Enough?", "What You Get", "Notes"]
    hdr(ws, 5, 1, heads, [7, 20, 34, 9, 11, 26, 10, 10, 9, 20, 11, 11, 11, 12, 46, 70], height=42)
    r0 = 6
    last = r0 + len(routes) - 1
    y_hdr = last + 4
    y0 = y_hdr + 1
    y_last = y0 + len(yields) + 15 - 1
    YA, YI, YK, YO = (f"${c}${y0}:${c}${y_last}" for c in "AIKO")
    products = {}
    for y in yields:
        products.setdefault(y["route_id"], [])
        nm = watch.get(int(y["item_id"]), (y["item_id"], ""))[0]
        if nm not in products[y["route_id"]]:
            products[y["route_id"]].append(nm)
    for i, rt in enumerate(routes):
        r = r0 + i
        ws.cell(row=r, column=1, value=f'=IF($T{r}<0,"",COUNTIF($T${r0}:$T${last},">"&$T{r})+1)')
        ws.cell(row=r, column=2, value=rt["zone"])
        ws.cell(row=r, column=3, value=rt["route"])
        ws.cell(row=r, column=4, value=f"{rt['mob_min']}-{rt['mob_max']}")
        ws.cell(row=r, column=5, value=rt["control"])
        ws.cell(row=r, column=6, value=rt["mailbox"])
        as_input(ws.cell(row=r, column=7, value=int(rt["mail_min"])), "0")
        ws.cell(row=r, column=8, value=f"=CharLevel-$S{r}").number_format = "+0;-0;0"
        ws.cell(row=r, column=9, value=f'=IF($H{r}>=LevelGap,"Easy",IF($H{r}>=0,"Risky","Too high"))')
        ws.cell(row=r, column=10, value=(
            f'=IF(COUNTIFS({YA},$Q{r},{YI},"No")>0,IF(COUNTIFS({YA},$Q{r},{YI},"Yes")+COUNTIFS({YA},$Q{r},{YI},"Skill?")=0,'
            f'"Need more skill","Some need more skill"),IF(COUNTIFS({YA},$Q{r},{YI},"Skill?")>0,"Set skills on Settings","OK"))'))
        ws.cell(row=r, column=11, value=f"=SUMIFS({YK},{YA},$Q{r})").number_format = SILVER
        ws.cell(row=r, column=12, value=f"=$K{r}*60/(60+MailRuns*2*$G{r})").number_format = SILVER
        ws.cell(row=r, column=13,
                value=f'=IF($I{r}="Easy",$L{r}*IF($E{r}="Contested",1-PvPPenalty,1),0)').number_format = SILVER
        ws.cell(row=r, column=14, value=f'=IF(COUNTIFS({YA},$Q{r},{YO},"Slow")>0,"Some slow","Yes")')
        ws.cell(row=r, column=15, value=", ".join(products.get(rt["route_id"], [])))
        ws.cell(row=r, column=16, value=rt["notes"])
        ws.cell(row=r, column=17, value=rt["route_id"])
        ws.cell(row=r, column=18, value=int(rt["mob_min"]))
        ws.cell(row=r, column=19, value=int(rt["mob_max"]))
        ws.cell(row=r, column=20, value=f'=IF($M{r}>0,$M{r}+ROW()/10^9,-1)')
        ws.cell(row=r, column=1).font = F_BOLD
        ws.cell(row=r, column=13).font = F_BOLD
        for col in (1, 4, 5, 7, 8, 9):
            ws.cell(row=r, column=col).alignment = Alignment(horizontal="center")
    # Planner helpers (hidden U:Y): the same routes valued at normal prices (Prices!W, Resell At), so a price spike
    # can't make a route look better than it will be by the time you can farm it
    YU, YV, YW = (f"${c}${y0}:${c}${y_last}" for c in "UVW")
    for i in range(len(routes)):
        r = r0 + i
        ws.cell(row=r, column=21, value=f"=SUMIFS({YW},{YA},$Q{r})").number_format = SILVER
        ws.cell(row=r, column=22, value=f'=60/(60+MailRuns*2*$G{r})*IF($E{r}="Contested",1-PvPPenalty,1)').number_format = "0.000"
        ws.cell(row=r, column=23, value=f"=$S{r}+LevelGap")
        ws.cell(row=r, column=24, value=f"=$U{r}*$V{r}+ROW()/10^9").number_format = SILVER
        ws.cell(row=r, column=25, value=f'=IF($I{r}="Easy",$X{r},-1)').number_format = SILVER
    for k in range(y_last - y0 + 1):
        y = y0 + k
        ws.cell(row=y, column=21, value=f'=IF($D{y}="",0,N(IFERROR(INDEX(PriceNormal,MATCH($D{y},PriceIDs,0)),0)))').number_format = SILVER
        ws.cell(row=y, column=22, value=f'=IF($D{y}="",0,N($E{y})*$U{y}*(1-AHCut))').number_format = SILVER
        ws.cell(row=y, column=23, value=f'=IF($I{y}="No",0,$V{y})').number_format = SILVER
    ws.cell(row=r0 - 1, column=21, value="Normal value/h")
    ws.cell(row=r0 - 1, column=22, value="Mail x PvP factor")
    ws.cell(row=r0 - 1, column=23, value="Level for Easy")
    ws.cell(row=r0 - 1, column=24, value="Normal ranking if Easy")
    ws.cell(row=r0 - 1, column=25, value="Normal ranking now")
    ws.cell(row=y_hdr, column=21, value="Normal price")
    ws.cell(row=y_hdr, column=22, value="Normal value/h if gatherable")
    ws.cell(row=y_hdr, column=23, value="Normal value/h now")
    for nm_, col in (("FarmZone", "B"), ("FarmRoute", "C"), ("FarmLevelNeeded", "W"), ("FarmNormalIfEasy", "X"),
                     ("FarmNormalNow", "Y")):
        name(wb, nm_, f"Farms!${col}${r0}:${col}${last}")
    for nm_, col in (("YieldRoute", "A"), ("YieldSkill", "F"), ("YieldMin", "G"), ("YieldNormalAll", "V")):
        name(wb, nm_, f"Farms!${col}${y0}:${col}${y_last}")
    for col in ("Q", "R", "S", "T", "U", "V", "W", "X", "Y"):
        ws.column_dimensions[col].hidden = True
    verdict_colors(ws, f"I{r0}:I{last}", (("Easy", FILL_GREEN), ("Risky", FILL_YELLOW), ("Too high", FILL_RED)))
    verdict_colors(ws, f"E{r0}:E{last}", (("Contested", FILL_ORANGE),))
    verdict_colors(ws, f"N{r0}:N{last}", (("Some slow", FILL_YELLOW),))
    ws.conditional_formatting.add(f"A{r0}:P{last}", FormulaRule(formula=[f"AND(ISNUMBER($A{r0}),$A{r0}<=3)"], fill=FILL_GOLD))
    ws.cell(row=last + 1, column=1,
            value="Ranking Value = After Mail Runs, minus the contested-zone penalty, and 0 unless the route is Easy. "
                  "After Mail Runs = Value / Hour x 60 / (60 + mail runs x 2 x trip minutes).").font = F_GREY

    section(ws, f"A{y_hdr - 1}", "What each route yields per hour (rough guesses; edit the blue cells or add rows)")
    hdr(ws, y_hdr, 1, ["Route", "Zone", "Item", "Item ID", "Per Hour", "Needs", "Min Skill", "Your Skill",
                       "Can Gather?", "Price (s)", "Value / Hour after Cut (s)", "Region Sold / Day",
                       "You Can Sell / Day", "You'd Farm / Day", "Sells Fast Enough?"], height=42)
    dv = DataValidation(type="list", formula1='"Mining,Fishing"', allow_blank=True)
    ws.add_data_validation(dv)
    for k in range(y_last - y0 + 1):
        y = y0 + k
        if k < len(yields):
            yd = yields[k]
            ws.cell(row=y, column=1, value=yd["route_id"])
            ws.cell(row=y, column=4, value=int(yd["item_id"]))
            ws.cell(row=y, column=5, value=float(yd["per_hour"]))
            ws.cell(row=y, column=6, value=yd["skill"] or None)
            ws.cell(row=y, column=7, value=int(yd["min_skill"]) if yd["min_skill"] else None)
        for col, fmt in ((1, None), (4, "0"), (5, "0.0"), (6, None), (7, "0")):
            as_input(ws.cell(row=y, column=col), fmt)
        dv.add(f"F{y}")
        ws.cell(row=y, column=2, value=f'=IF($A{y}="","",IFERROR(INDEX($B${r0}:$B${last},MATCH($A{y},$Q${r0}:$Q${last},0)),"?"))')
        ws.cell(row=y, column=3, value=f'=IF($D{y}="","",IFERROR(INDEX(PriceNames,MATCH($D{y},PriceIDs,0)),"not on Prices"))')
        ws.cell(row=y, column=8, value=(f'=IF($F{y}="Mining",IF(SkillMining="","",SkillMining),'
                                        f'IF($F{y}="Fishing",IF(SkillFishing="","",SkillFishing),""))'))
        ws.cell(row=y, column=9, value=(f'=IF($D{y}="","",IF($F{y}="","Yes",IF($H{y}="","Skill?",'
                                        f'IF($H{y}>=N($G{y}),"Yes","No"))))'))
        ws.cell(row=y, column=10, value=f'=IF($D{y}="","",IFERROR(INDEX(PriceUsed,MATCH($D{y},PriceIDs,0)),0))').number_format = SILVER
        ws.cell(row=y, column=11, value=f'=IF(OR($D{y}="",$I{y}="No"),0,N($E{y})*N($J{y})*(1-AHCut))').number_format = SILVER
        ws.cell(row=y, column=12, value=f'=IF($D{y}="","",IFERROR(INDEX(SoldPerDay,MATCH($D{y},PriceIDs,0)),0))').number_format = COUNT
        ws.cell(row=y, column=13, value=f'=IF($D{y}="","",N($L{y})*SalesShare)').number_format = RATE
        ws.cell(row=y, column=14, value=f'=IF($D{y}="","",N($E{y})*FarmHours)').number_format = RATE
        ws.cell(row=y, column=15, value=f'=IF($D{y}="","",IF(N($L{y})=0,"No data",IF($N{y}<=$M{y},"Yes","Slow")))')
    verdict_colors(ws, f"I{y0}:I{y_last}", (("No", FILL_RED), ("Skill?", FILL_YELLOW)))
    verdict_colors(ws, f"O{y0}:O{y_last}", (("Slow", FILL_YELLOW),))
    ws.cell(row=y_last + 1, column=1,
            value="Route = the hidden route code of a row above (WET, DUSK, ...). Needs = Mining or Fishing (blank for "
                  "mob drops). You'd Farm / Day = Per Hour x your hours per day (Settings).").font = F_GREY
    ws.sheet_properties.tabColor = "84CC16"
    return ws, r0, last, y0, y_last


def build_crafting(wb, recipes):
    ws = wb.create_sheet("Crafting", 2)
    title(ws, "Crafting and smelting profit (silver)",
          "If farmed: craft it, or sell your mats raw?  If buying: does buying the mats to craft make money?")
    heads = ["Profession", "Recipe", "Skill", "Output ID", "Output", "Out Qty", "Reagent 1 ID", "Reagent 1", "Qty",
             "Reagent 2 ID", "Reagent 2", "Qty", "Mat Cost", "Output Value after cut", "Profit if Buying Mats",
             "Margin", "Gain vs Selling Mats Raw", "Output Sold / Day", "If You Farmed the Mats",
             "If You Buy the Mats", "Note", "You Can Craft?", "Crafts You Can Sell / Day",
             "Profit / Day if Buying Mats", "Gain / Day on Farmed Mats", "Score"]
    widths = [13, 26, 6, 8, 22, 6, 8, 22, 5, 8, 18, 5, 10, 11, 11, 8, 12, 11, 14, 12, 40, 12, 11, 12, 12, 6]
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
        # your skill for this profession: -1 = not set on Settings, -2 = profession not tracked
        sk = ('IF($A{r}="Mining",IF(SkillMining="",-1,SkillMining),IF($A{r}="Blacksmithing",IF(SkillBlacksmithing="",-1,'
              'SkillBlacksmithing),IF($A{r}="Cooking",IF(SkillCooking="",-1,SkillCooking),IF($A{r}="Enchanting",'
              'IF(SkillEnchanting="",-1,SkillEnchanting),-2))))').format(r=r)
        ws.cell(row=r, column=22, value=f'={g}IF({sk}=-2,"",IF({sk}=-1,"Set skill",IF({sk}>=$C{r},"Yes","Need "&$C{r}))))')
        ws.cell(row=r, column=23, value=f'={g}IF(N($R{r})=0,"",$R{r}*SalesShare/MAX(1,N($F{r}))))').number_format = RATE
        ws.cell(row=r, column=24, value=f'={g}IF($W{r}="","",$O{r}*$W{r}))').number_format = SILVER
        ws.cell(row=r, column=25, value=f'={g}IF($W{r}="","",$Q{r}*$W{r}))').number_format = SILVER
        ws.cell(row=r, column=26, value=f'=IF(OR($D{r}="",LEFT($V{r},4)="Need",N($X{r})<=0),-1,$X{r}+ROW()/10^9)')
        for col in (13, 14, 15, 17):
            ws.cell(row=r, column=col).number_format = SILVER
        for col in (19, 20, 22):
            ws.cell(row=r, column=col).font = F_BOLD
    last = r0 + len(recipes) + spare - 1
    verdict_colors(ws, f"S{r0}:S{last}", (("Craft it", FILL_GREEN), ("Sell raw", FILL_ORANGE), ("About even", FILL_YELLOW)))
    verdict_colors(ws, f"T{r0}:T{last}", (("Profit", FILL_GREEN), ("Loss", FILL_ORANGE), ("About even", FILL_YELLOW)))
    verdict_colors(ws, f"V{r0}:V{last}", (("Yes", FILL_GREEN), ("Set skill", FILL_YELLOW)))
    for r in range(r0, last + 1):  # Planner helper (hidden AA): profit per day buying mats, never blank
        ws.cell(row=r, column=27, value=f'=IF($D{r}="",0,MAX(N($X{r}),0))').number_format = SILVER
    for nm_, col in (("CraftProf", "A"), ("CraftSkill", "C"), ("CraftGainDay", "AA")):
        name(wb, nm_, f"Crafting!${col}${r0}:${col}${last}")
    for col in ("Z", "AA"):
        ws.column_dimensions[col].hidden = True
    ws.cell(row=last + 2, column=1,
            value="Recipes and skill levels are Classic values; check reagents in-game. Blank rows at the bottom are for "
                  "your own recipes (item IDs must be on the Prices tab). Within 3% either way = About even.").font = F_GREY
    ws.cell(row=last + 3, column=1,
            value="Per Day columns: how many crafts you can sell per day (output sold per day x your share of sales / "
                  "Out Qty) times the profit or gain per craft.").font = F_GREY
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = "10B981"
    return ws, r0, last, len(recipes)


def build_planner(wb, farms, goals):
    """Weekend planner: is it worth leveling or raising a skill before you farm?
    farms = (first, last) route rows on Farms; goals = planner_skill_goals(...).
    Returns (ws, first, last) rows of the goal tables; hidden T:Y hold one line per goal for Game Plan
    (T score, U goal, V hours, W gain s/h, X payback h, Y what it opens). report_inputs.py mirrors these formulas."""
    f0, f1 = farms
    ws = wb.create_sheet("Planner")
    ws.sheet_properties.tabColor = "0EA5E9"
    title(ws, "Weekend planner",
          "Is it worth leveling or raising a skill before you farm? Hours come from your speeds below (blue cells: rough "
          "guesses, so edit them). Values use normal prices (the lowest of the 7-day average, TSM market value and region "
          "average sale), so a price spike can't make a goal look better than it will be when you get there.")
    ws.merge_cells("A2:J2")
    ws["A2"].alignment = WRAP
    ws.row_dimensions[2].height = 42
    ws["Y3"] = "=MAX(0,MAX(FarmNormalNow))"
    name(wb, "PlanBestNow", "Planner!$Y$3")
    best = "MATCH(MAX(FarmNormalNow),FarmNormalNow,0)"
    ws["X3"] = f'=IFERROR(INDEX(FarmZone,{best})&": "&INDEX(FarmRoute,{best}),"")'
    ws["A3"] = ('="Now: level "&CharLevel&". Best Easy farm at normal prices: "&IF(PlanBestNow>0,$X$3&", "&'
                'TEXT(PlanBestNow,"0.0")&" s/h","none")&". Weekend: "&IF(WeekendHours=INT(WeekendHours),'
                'TEXT(WeekendHours,"0"),TEXT(WeekendHours,"0.0"))&" hours. Leveling earns about "'
                '&TEXT(LevelGoldPerHour,"0")&" s/h (Settings)."')
    ws["A3"].font = F_BOLD
    ws.merge_cells("A3:J3")

    section(ws, "A5", "Your speeds (rough guesses: time your next level with /played and put your own numbers here)")
    hdr(ws, 6, 1, ["Levels From", "Hours per Level"], height=30)
    hdr(ws, 6, 4, ["Profession", "Skill Points per Hour", "Earns While Raising It?"], height=30)
    for i, (lv, hrs) in enumerate(LEVEL_RATES):
        as_input(ws.cell(row=7 + i, column=1, value=lv), "0")
        as_input(ws.cell(row=7 + i, column=2, value=hrs), "0.00")
    dv_yes = DataValidation(type="list", formula1="=YesNo", allow_blank=False)
    ws.add_data_validation(dv_yes)
    for i, (prof, rate, earns) in enumerate(SKILL_RATES):
        ws.cell(row=7 + i, column=4, value=prof).font = F_BOLD
        as_input(ws.cell(row=7 + i, column=5, value=rate), "0")
        as_input(ws.cell(row=7 + i, column=6, value=earns))
        dv_yes.add(f"F{7 + i}")
    l_last, s_last = 7 + len(LEVEL_RATES) - 1, 7 + len(SKILL_RATES) - 1
    for nm_, ref in (("LevelFrom", f"$A$7:$A${l_last}"), ("LevelHours", f"$B$7:$B${l_last}"),
                     ("SkillProf", f"$D$7:$D${s_last}"), ("SkillRate", f"$E$7:$E${s_last}"),
                     ("SkillEarns", f"$F$7:$F${s_last}")):
        name(wb, nm_, f"Planner!{ref}")
    ws.cell(row=s_last + 1, column=4, value="Earns = Yes: you raise it while gathering, so it costs no farming time. No: "
                                            "the hours come out of your farming.").font = F_GREY

    def unified(r, label, hours, gain, payback, opens, verdict):
        ws.cell(row=r, column=20, value=f'=IF({verdict}="Fits a weekend",N({gain})+ROW()/10^9,-1)')
        ws.cell(row=r, column=21, value=f'=IF({verdict}="","",{label})')
        for col, ref in ((22, hours), (23, gain), (24, payback), (25, opens)):
            ws.cell(row=r, column=col, value=f"={ref}")

    a0 = max(l_last, s_last) + 3
    section(ws, f"A{a0}", "Level goals: does leveling first get you a better farm?")
    hdr(ws, a0 + 1, 1, ["Level", "Hours from Now", "Fits a Weekend?", "Best Easy Farm at That Level", "Its Value (s/h)",
                        "Gain vs Now (s/h)", "Payback (h farming)", "Verdict"], height=32)
    lv0 = a0 + 2
    for k in range(1, PLANNER_LEVELS + 1):
        r = lv0 + k - 1
        rate = "IFERROR(INDEX(LevelHours,MATCH($A{r}-1,LevelFrom,1)),INDEX(LevelHours,1))".format(r=r)
        prev_h = "0" if k == 1 else f"$B{r - 1}"
        ws.cell(row=r, column=1, value=f'=IF(CharLevel+{k}>60,"",CharLevel+{k})').font = F_BOLD
        ws.cell(row=r, column=2, value=f'=IF($A{r}="","",{prev_h}+{rate})').number_format = "0.0"
        ws.cell(row=r, column=3, value=f'=IF($A{r}="","",IF($B{r}<=WeekendHours,"Yes","No"))')
        ws.cell(row=r, column=5, value=f'=IF($A{r}="","",_xlfn.MAXIFS(FarmNormalIfEasy,FarmLevelNeeded,"<="&$A{r}))').number_format = SILVER
        ws.cell(row=r, column=4, value=(f'=IF(OR($A{r}="",N($E{r})<=0),"",IFERROR(INDEX(FarmZone,MATCH($E{r},FarmNormalIfEasy,0))'
                                        f'&": "&INDEX(FarmRoute,MATCH($E{r},FarmNormalIfEasy,0)),""))'))
        ws.cell(row=r, column=6, value=f'=IF($A{r}="","",MAX(0,$E{r}-PlanBestNow))').number_format = SILVER
        ws.cell(row=r, column=7, value=(f'=IF(OR($A{r}="",N($F{r})<=0.5),"",'
                                        f'$B{r}*MAX(0,PlanBestNow-LevelGoldPerHour)/$F{r})')).number_format = "0.0"
        prev = "PlanBestNow" if k == 1 else f"N($E{r - 1})"
        ws.cell(row=r, column=8, value=(f'=IF($A{r}="","",IF($E{r}<={prev}+0.5,"No new farm",IF($F{r}<=0.5,"Not better than now",'
                                        f'IF($B{r}>WeekendHours,"More than a weekend",IF(N($G{r})>PaybackLimit,"Slow payback",'
                                        f'"Fits a weekend")))))')).font = F_BOLD
        unified(r, f'"Level "&$A{r}', f"$B{r}", f"$F{r}", f"$G{r}", f"$D{r}", f"$H{r}")
    lv1 = lv0 + PLANNER_LEVELS - 1
    ws.cell(row=lv1 + 1, column=1, value="Payback = hours of farming the better route takes to make up for the farming you "
                                         "skip while leveling (minus what leveling itself earns).").font = F_GREY

    b0 = lv1 + 3
    section(ws, f"A{b0}", "Skill goals: does raising a profession first pay off?")
    hdr(ws, b0 + 1, 1, ["Profession", "Skill", "What It Opens", "Your Skill", "Points to Go", "Hours", "Fits a Weekend?",
                        "Gain (s per hour you play)", "Payback (h)", "Verdict"], height=32)
    sk0 = b0 + 2
    route_rows = list(range(f0, f1 + 1))
    m_last = get_column_letter(27 + len(route_rows) - 1)
    for i, (prof, thr, opens) in enumerate(goals):
        r = sk0 + i
        ws.cell(row=r, column=1, value=prof).font = F_BOLD
        ws.cell(row=r, column=2, value=thr)
        ws.cell(row=r, column=3, value=opens).alignment = WRAP
        ws.cell(row=r, column=4, value=f'=IF(Skill{prof}="","",Skill{prof})')
        ws.cell(row=r, column=5, value=f'=IF($D{r}="","",MAX(0,$B{r}-$D{r}))')
        ws.cell(row=r, column=6, value=f'=IF($E{r}="","",$E{r}/INDEX(SkillRate,MATCH($A{r},SkillProf,0)))').number_format = "0.0"
        ws.cell(row=r, column=7, value=f'=IF($F{r}="","",IF($F{r}<=WeekendHours,"Yes","No"))')
        # hidden AA..: each route's value at normal prices once you have this skill (-1 = not Easy for you now)
        for j, fr in enumerate(route_rows):
            ws.cell(row=r, column=27 + j, value=(
                f'=IF(OR($E{r}="",N($E{r})=0,Farms!$Y${fr}<0),-1,(Farms!$U${fr}+SUMIFS(YieldNormalAll,YieldRoute,'
                f'Farms!$Q${fr},YieldSkill,$A{r},YieldMin,">"&$D{r},YieldMin,"<="&$B{r}))*Farms!$V${fr})'))
        ws.cell(row=r, column=19, value=f'=IF($E{r}="","",MAX(0,MAX($AA{r}:${m_last}{r})-PlanBestNow))')  # farm gain
        ws.cell(row=r, column=18, value=(f'=IF($E{r}="","",SUMPRODUCT((CraftProf=$A{r})*(CraftSkill>$D{r})*'
                                         f'(CraftSkill<=$B{r})*CraftGainDay))'))  # craft profit per day, buying mats
        ws.cell(row=r, column=8, value=f'=IF($E{r}="","",N($S{r})+N($R{r})/MAX(0.5,FarmHours))').number_format = SILVER
        ws.cell(row=r, column=9, value=(f'=IF(OR($E{r}="",N($H{r})<=0.5),"",$F{r}*IF(INDEX(SkillEarns,MATCH($A{r},SkillProf,0))'
                                        f'="Yes",0,PlanBestNow)/$H{r})')).number_format = "0.0"
        # gains add up as the threshold rises, so a goal that adds nothing over the one before it says so
        ws.cell(row=r, column=10, value=(f'=IF($D{r}="","Set skill on Settings",IF($E{r}=0,"Have it",IF(N($H{r})<=0.5,'
                                         f'"No gain yet",IF(N($H{r})<=IF($A{r - 1}=$A{r},N($H{r - 1}),0)+0.5,"Same as "&$A{r - 1}&" "&'
                                         f'$B{r - 1},IF($F{r}>WeekendHours,"More than a weekend",IF(N($I{r})>PaybackLimit,'
                                         f'"Slow payback","Fits a weekend"))))))')).font = F_BOLD
        unified(r, f'$A{r}&" "&$B{r}', f"$F{r}", f"$H{r}", f"$I{r}", f"$C{r}", f"$J{r}")
        ws.row_dimensions[r].height = 28
    sk1 = sk0 + len(goals) - 1
    ws.cell(row=sk1 + 1, column=1, value="Gain = a better Easy farm (normal prices) plus recipes it unlocks (Crafting tab's "
                                          "profit per day buying mats, spread over your farming hours per day). Each goal "
                                          "includes everything below it in the same profession.").font = F_GREY
    for rng_, col in ((f"H{lv0}:H{lv1}", "H"), (f"J{sk0}:J{sk1}", "J")):
        verdict_colors(ws, rng_, (("Fits a weekend", FILL_GREEN), ("More than a weekend", FILL_YELLOW),
                                  ("Set skill on Settings", FILL_ORANGE)))
    for col, w in zip("ABCDEFGHIJ", [13, 10, 46, 34, 11, 11, 12, 13, 11, 20]):
        ws.column_dimensions[col].width = w
    for col in [get_column_letter(c) for c in range(18, 27 + len(route_rows))]:
        ws.column_dimensions[col].hidden = True
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False
    return ws, lv0, sk1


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

    # Long-term: one row per month for the last LONG_MONTHS months, from the daily summary of ALL history
    # (Daily Data). Data above only holds the last 90 days; the Mac mini keeps everything.
    m0 = 40
    section(ws, f"A{m0 - 2}", "Long-term: by month, all history")
    ws.cell(row=m0 - 2, column=4, value="From the daily summary (Daily Data), which keeps every day since logging "
                                         "began. Fills in month by month.").font = F_GREY
    ws["Z38"] = f"=MAX({DD}!$A:$A)"
    hdr(ws, m0, 1, ["Month", "Days", "Avg Recent", "Low", "High", "Avg Market Value", "Region Sold / Day",
                    "vs Prior Month"], height=32)
    for k in range(LONG_MONTHS):
        r = m0 + 1 + k
        ws.cell(row=r, column=1, value=f"=DATE(YEAR($Z$38),MONTH($Z$38)-{LONG_MONTHS - 1 - k},1)").number_format = "mmm yyyy"
        ws.cell(row=r, column=26, value=f"=YEAR($A{r})*100+MONTH($A{r})")  # month key, as in daily.csv
        crit = f"{DD}!$C:$C,$C$3,{DD}!$B:$B,$Z{r}"
        ws.cell(row=r, column=2, value=f"=IF($Z$38=0,0,COUNTIFS({crit}))")
        ws.cell(row=r, column=3, value=f'=IF($B{r}=0,"",IFERROR(AVERAGEIFS({DD}!$G:$G,{crit})/100,""))')
        ws.cell(row=r, column=4, value=f'=IF($B{r}=0,"",_xlfn.MINIFS({DD}!$H:$H,{crit})/100)')
        ws.cell(row=r, column=5, value=f'=IF($B{r}=0,"",_xlfn.MAXIFS({DD}!$I:$I,{crit})/100)')
        ws.cell(row=r, column=6, value=f'=IF($B{r}=0,"",IFERROR(AVERAGEIFS({DD}!$J:$J,{crit})/100,""))')
        ws.cell(row=r, column=7, value=f'=IF($B{r}=0,"",IFERROR(AVERAGEIFS({DD}!$L:$L,{crit}),""))').number_format = '#,##0'
        ws.cell(row=r, column=8, value=("" if k == 0 else f'=IF(OR(N($C{r})=0,N($C{r - 1})=0),"",$C{r}/$C{r - 1}-1)'))
        ws.cell(row=r, column=8).number_format = PCT
        for col in (3, 4, 5, 6):
            ws.cell(row=r, column=col).number_format = SILVER
        # chart helpers (hidden X:Y): #N/A leaves a gap for months with no data
        ws.cell(row=r, column=24, value=f'=IF(N(C{r})=0,NA(),C{r})')
        ws.cell(row=r, column=25, value=f'=IF(N(D{r})=0,NA(),D{r})')
    ws.cell(row=m0, column=24, value="Avg Recent")
    ws.cell(row=m0, column=25, value="Monthly Low")
    m_last = m0 + LONG_MONTHS
    ws.cell(row=m_last + 1, column=1, value="Avg Recent averages each day's average; Low and High are the lowest and "
                                            "highest single scan in the month.").font = F_GREY
    ch = LineChart()
    ch.title = None
    ch.height, ch.width = 8.5, 19
    ch.y_axis.title = "silver"
    ch.y_axis.number_format = "0.00"
    ch.x_axis.number_format = "mmm yy"
    ch.add_data(Reference(ws, min_col=24, max_col=25, min_row=m0, max_row=m_last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=m0 + 1, max_row=m_last))
    for s_, color in zip(ch.series, (NAVY, "10B981")):
        s_.graphicalProperties.line.solidFill = color
        s_.graphicalProperties.line.width = 22000
        s_.smooth = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.roundedCorners = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.display_blanks = "gap"
    ch.visible_cells_only = False
    ws.add_chart(ch, f"J{m0}")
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


GP_REPORT_ROWS = 40
GP_ONDEMAND_ROWS = 30
ONDEMAND_PROMPT = (
    "Write today's WoW Forever market report for me into the yellow rows below (one recommendation per row: "
    "Section, #, Recommendation, Why, Profit / Day in silver, Sells, Confidence). Use these sections in order: Summary, "
    "Market news (from the Market tab: which groups and items are moving across the whole auction house), "
    "Buy, Sell, Craft, Disenchant, Farm, Skill-ups, Watch out. Read Settings (my level, gold, skills and margins), the "
    "live picks above, and the Prices, Market, Crafting, Disenchant, BoE Sniper and Farms tabs (Prices items marked "
    "Use = watch are market context: I don't have them to sell). Choose and rank everything by "
    "profit per day (profit per item x how many I can sell per day, from the 'You Can Sell / Day' columns), and for each "
    "item say how fast it sells (region sold per day and sale rate). Leave out anything that sells too slowly to be worth "
    "my time, and say so when the data is too thin to trust. Skill-ups: use the Planner tab's goals marked 'Fits a "
    "weekend'. Farms: only routes marked Easy for my level; name the "
    "mailbox town and flag contested zones. Use only numbers that are in the workbook; never invent prices. Keep each "
    "Why under 230 characters and don't use em dashes.")


def build_gameplan(wb, prices, crafting, farms, market=None, local=None, planner=None):
    """prices/crafting/farms: (first_row, last_row) of each tab's item rows; market: (first, last) group rows
    on the Market tab (first = All traded items)."""
    local = local or {}
    ws = wb.create_sheet("Game Plan")
    ws.sheet_properties.tabColor = "DC2626"
    for col, w in zip("ABCDEFGHIJKLM", [2, 13, 5, 34, 11, 11, 11, 11, 11, 11, 13, 26, 11]):
        ws.column_dimensions[col].width = w
    ws["B1"] = "Game Plan"
    ws["B1"].font = F_TITLE
    ws.row_dimensions[1].height = 26
    RD = "'Report Data'"
    # generated is "YYYY-MM-DD HH:MM" (publish_report.py); older reports used "Tue Dec 1, 4:01 AM" (IFERROR branch)
    # (Power Query loads it as text; a real date in the cell works too)
    when = (f"IF(ISNUMBER({RD}!$A$2),{RD}!$A$2,DATEVALUE(LEFT({RD}!$A$2,10))+TIMEVALUE(MID({RD}!$A$2,12,5)))")
    ws["B2"] = (f'=IF(AND(T({RD}!$A$2)="",NOT(ISNUMBER({RD}!$A$2))),"No AI report loaded yet. Claude writes one on the '
                f'Mac mini each morning; Refresh All loads it.",IFERROR(IF(NOW()-{when}>26/24,"OLD REPORT: written "&TEXT({when},'
                f'"ddd m/d h:mm AM/PM")&". This morning\'s 4 AM run didn\'t finish: check the Claude app on the Mac '
                f'mini, then Refresh All.","AI report written "&TEXT({when},"ddd m/d h:mm AM/PM")&", from prices through "'
                f'&{RD}!$B$2&". Refresh All loads the newest one."),"AI report written "&{RD}!$A$2&", from prices '
                f'through "&{RD}!$B$2&". Refresh All loads the newest one."))')
    ws["B2"].font = F_SUB
    ws.conditional_formatting.add("B2", FormulaRule(formula=['LEFT($B$2,10)="OLD REPORT"'], fill=FILL_RED,
                                                    font=Font(name=FONT, size=10, bold=True, color="9C0006")))
    ws["B3"] = ('="You: level "&CharLevel&", "&TEXT(NetGold,"#,##0.0")&"g. Everything is ranked by profit per day: '
                'profit per item x how many you can sell per day ("&TEXT(SalesShare,"0.0%")&" of US region sales; '
                'set on Settings)."')
    ws["B3"].font = F_GREY
    if market:
        a, z = market
        cats = f"Market!$C${a + 1}:$C${z}"
        ws["B4"] = (f'=IFERROR("Market pulse: price index "&TEXT(Market!$C${a},"0.00")&" across "&TEXT(Market!$B${a},'
                    f'"#,##0")&" traded items ("&TEXT(Market!$G${a},"0%")&" of them 5%+ above normal). Hottest group: "'
                    f'&INDEX(Market!$A${a + 1}:$A${z},MATCH(MAX({cats}),{cats},0))&" at "&TEXT(MAX({cats}),"0.00")&'
                    f'". Details on the Market tab.","Market pulse loads with Refresh All (Market tab).")')
        ws["B4"].font = Font(name=FONT, size=10, color="5B21B6")
    if local.get("weekly_url"):
        ws["K5"] = f'=HYPERLINK("{local["weekly_url"]}","Weekly research brief")'
        ws["K5"].font = Font(name=FONT, size=10, color="1D4ED8", underline="single")

    def report_header(r):
        hdr(ws, r, 2, ["Section", "#", "Recommendation", "Why"], height=24)
        for col in range(6, 11):
            ws.cell(row=r, column=col).fill = FILL_HDR
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=10)
        for col, label in ((11, "Profit / Day (s)"), (12, "Sells"), (13, "Confidence")):
            c = ws.cell(row=r, column=col, value=label)
            c.font, c.fill, c.alignment = F_HDR, FILL_HDR, CENTER

    section(ws, "B5", "Today's AI report (Claude writes it on the Mac mini each morning)")
    report_header(6)
    for n in range(1, GP_REPORT_ROWS + 1):
        r = 6 + n
        k = n + 1  # row in Report Data (row 1 = headers)

        def col(c, kk=k):
            return f"INDEX({RD}!${c}:${c},{kk})"
        ws.cell(row=r, column=2, value=f'=IF(T({col("C")})=T({col("C", k - 1)}),"",T({col("C")}))').font = F_BOLD
        ws.cell(row=r, column=3, value=f'=IF(T({col("E")})="","",IF({col("D")}="","",{col("D")}))')
        ws.cell(row=r, column=4, value=f'=T({col("E")})').font = F_BOLD
        ws.cell(row=r, column=5, value=f'=T({col("F")})')
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=10)
        ws.cell(row=r, column=11, value=f'=IF(T({col("E")})="","",IF({col("G")}="","",{col("G")}))').number_format = SILVER
        ws.cell(row=r, column=12, value=f'=T({col("H")})')
        ws.cell(row=r, column=13, value=f'=T({col("I")})')
        for c in range(2, 14):
            ws.cell(row=r, column=c).alignment = WRAP
        ws.row_dimensions[r].height = 42
    ws.conditional_formatting.add(f"B7:M{6 + GP_REPORT_ROWS}",
                                  FormulaRule(formula=['AND($B7<>"",ROW()>7)'], border=Border(top=Side(style="thin", color=GOLD))))

    r = 6 + GP_REPORT_ROWS + 2
    section(ws, f"B{r}", "Live picks (formulas; they update on every Refresh All)")

    def pick_block(r, label, heads, src_score, src_first, k_rows, cells, empty_msg):
        """cells: list of (column number, formula using {P} for the offset, number format)."""
        ws.cell(row=r, column=2, value=label).font = F_BOLD
        hdr(ws, r + 1, 3, heads, height=32)
        for k in range(1, k_rows + 1):
            rr = r + 1 + k
            ws.cell(row=rr, column=15, value=f"=IFERROR(LARGE({src_score},{k}),-1)")
            ws.cell(row=rr, column=16, value=f'=IF($O{rr}>0,MATCH($O{rr},{src_score},0),"")')
            ws.cell(row=rr, column=3, value=f'=IF($P{rr}="","",{k})')
            for colnum, f, fmt in cells:
                formula = f.format(P=f"$P{rr}")
                if colnum == 4:
                    msg = f'"{empty_msg}"' if k == 1 else '""'
                    ws.cell(row=rr, column=4, value=f'=IF($P{rr}="",{msg},{formula})').font = F_BOLD
                else:
                    c = ws.cell(row=rr, column=colnum, value=f'=IF($P{rr}="","",{formula})')
                    if fmt:
                        c.number_format = fmt
        return r + 2 + k_rows

    p0, p1 = prices
    rng = lambda c: f"Prices!${c}${p0}:${c}${p1}"  # noqa: E731
    idx = lambda c: f"INDEX({rng(c)},{{P}})"  # noqa: E731
    r += 1
    r = pick_block(r, "Buy now: priced under what it usually sells for, with your flip margin left over, ranked by "
                      "profit per day",
                   ["#", "Item", "Now (s)", "Resell At (s)", "Buy Below (s)", "Profit / Item (s)", "You Can Sell / Day",
                    "Profit / Day (s)", "Region Sold / Day", "Region Sale Rate"],
                   rng("U"), p0, 5,
                   [(4, idx("B"), None), (5, idx("D"), SILVER), (6, idx("W"), SILVER), (7, idx("X"), SILVER),
                    (8, idx("S"), SILVER), (9, idx("R"), RATE), (10, idx("T"), SILVER), (11, idx("I"), COUNT),
                    (12, idx("J"), '0%')],
                   "No good buys right now: nothing is far enough under what it usually sells for.") + 1
    extra = f'({idx("D")}-{idx("M")})*(1-AHCut)'
    r = pick_block(r, "Post now: pricey vs the last 7 days (sell what you already have)",
                   ["#", "Item", "Now (s)", "7-Day Avg (s)", "vs Usual", "Extra / Item (s)", "You Can Sell / Day",
                    "Extra / Day (s)", "Region Sold / Day", "Region Sale Rate"],
                   rng("V"), p0, 5,
                   [(4, idx("B"), None), (5, idx("D"), SILVER), (6, idx("M"), SILVER), (7, idx("N"), PCT),
                    (8, extra, SILVER), (9, idx("R"), RATE), (10, f"{extra}*{idx('R')}", SILVER),
                    (11, idx("I"), COUNT), (12, idx("J"), '0%')],
                   "Nothing is unusually pricey right now (or not enough history yet).") + 1
    c0, c1 = crafting
    crng = lambda c: f"Crafting!${c}${c0}:${c}${c1}"  # noqa: E731
    cidx = lambda c: f"INDEX({crng(c)},{{P}})"  # noqa: E731
    r = pick_block(r, "Best crafts and smelts you can make (Crafting tab has the details)",
                   ["#", "Recipe", "Profession", "Skill", "You Can Craft?", "Profit / Craft (s)",
                    "Crafts You Can Sell / Day", "Profit / Day (s)", "Gain / Day on Farmed Mats (s)", "Output Sold / Day"],
                   crng("Z"), c0, 5,
                   [(4, cidx("B"), None), (5, cidx("A"), None), (6, cidx("C"), "0"), (7, cidx("V"), None),
                    (8, cidx("O"), SILVER), (9, cidx("W"), RATE), (10, cidx("X"), SILVER), (11, cidx("Y"), SILVER),
                    (12, cidx("R"), COUNT)],
                   "No craft you can make turns a profit on bought mats right now.") + 1
    f0, f1 = farms
    frng = lambda c: f"Farms!${c}${f0}:${c}${f1}"  # noqa: E731
    fidx = lambda c: f"INDEX({frng(c)},{{P}})"  # noqa: E731
    r = pick_block(r, "Best farms for you (Farms tab has every route)",
                   ["#", "Zone: Route", "Mobs", "Control", "Mail (min)", "Value / Hour (s)", "After Mail Runs (s/h)",
                    "Ranking Value (s/h)", "Sells Fast?", "What You Get"],
                   frng("T"), f0, 5,
                   [(4, f'{fidx("B")}&": "&{fidx("C")}', None), (5, fidx("D"), None), (6, fidx("E"), None),
                    (7, fidx("G"), "0"), (8, fidx("K"), SILVER), (9, fidx("L"), SILVER), (10, fidx("M"), SILVER),
                    (11, fidx("N"), None), (12, fidx("O"), None)],
                   "No Easy route for your level; lower 'Levels above mobs' on Settings or check the Farms tab.") + 1
    if planner:
        a, z = planner
        prng = lambda c: f"Planner!${c}${a}:${c}${z}"  # noqa: E731
        pidx = lambda c: f"INDEX({prng(c)},{{P}})"  # noqa: E731
        r = pick_block(r, "Weekend goals: levels and skills worth reaching first (Planner tab has the details)",
                       ["#", "Goal", "Hours", "Gain (s/h)", "Payback (h)", "", "", "", "", "What It Opens"],
                       prng("T"), a, 3,
                       [(4, pidx("U"), None), (5, pidx("V"), "0.0"), (6, pidx("W"), SILVER), (7, pidx("X"), "0.0"),
                        (12, pidx("Y"), None)],
                       "Nothing that fits your weekend pays off right now (see the Planner tab).") + 1
    for col in ("O", "P"):
        ws.column_dimensions[col].hidden = True

    section(ws, f"B{r}", "On-demand report (Claude in Excel)")
    ws.cell(row=r + 1, column=2, value="How").font = F_BOLD
    ws.cell(row=r + 1, column=4, value="Open Claude in Excel, paste the prompt below, and let it fill the yellow rows. "
                                       "Refresh All doesn't touch them, and rebuilds keep them.")
    ws.merge_cells(start_row=r + 1, start_column=4, end_row=r + 1, end_column=13)
    ws.cell(row=r + 2, column=2, value="Prompt").font = F_BOLD
    ws.cell(row=r + 2, column=4, value=ONDEMAND_PROMPT).alignment = WRAP
    ws.merge_cells(start_row=r + 2, start_column=4, end_row=r + 2, end_column=13)
    ws.row_dimensions[r + 2].height = 110
    od_hdr = r + 4
    report_header(od_hdr)
    for n in range(1, GP_ONDEMAND_ROWS + 1):
        rr = od_hdr + n
        for c in (2, 3, 4, 5, 11, 12, 13):
            as_input(ws.cell(row=rr, column=c))
            ws.cell(row=rr, column=c).alignment = WRAP
        ws.cell(row=rr, column=11).number_format = SILVER
        ws.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=10)
        ws.row_dimensions[rr].height = 42
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"
    return ws, od_hdr


def build_start(wb, cfg, url, local):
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
    ws["B3"] = ('=IF(DataMode="DEMO","DEMO DATA: real TSM snapshots from the Normal-Alliance house (Nov 15-29). '
                'Refresh after your logger has run to load your own.","Live data: "&TEXT(DataRows,"#,##0")&'
                '" rows, latest snapshot "&TEXT(LatestSnap,"ddd m/d h:mm AM/PM"))')
    ws["B3"].font = Font(name=FONT, size=11, bold=True, color="9A3412")
    ws["B3"].fill = FILL_GOLD
    ws.merge_cells("B3:C3")
    live_pc = local.get("workbook_pc", "your NAS (set live_dir_pc in config.local.json)")

    blocks = [
        ("Refresh", [
            ("Every time", "Data > Refresh All (Ctrl+Alt+F5). It loads the latest prices and the latest AI report. "
                           "If Excel shows a yellow security bar, click Enable Content."),
            ("First refresh", "Both sources are on GitHub: prices on raw.githubusercontent.com and the AI report on "
                              "gist.githubusercontent.com. For each, choose Anonymous, then Connect; privacy level "
                              "Public. Works the same in Excel for Windows and Mac."),
            ("This file", f"The live copy is {live_pc}. Open it from there and save after changing Settings: the "
                          "Mac mini's daily report reads your level, gold and skills from the saved copy."),
            ("AI report", "Written at 4 AM each day by Claude on the Mac mini, saved on your NAS and mirrored to a "
                          "secret (unlisted) GitHub gist that Refresh All reads, so it loads on any device. Its Market "
                          "news rows come from a daily check of Blizzard's hotfix posts and WoW: Forever news, plus a "
                          "weekly research pass (the 'Weekly research brief' link on Game Plan)."),
        ]),
        ("Tabs", [
            ("Game Plan", "Today's AI report, a one-line market pulse, live picks (buy, post, craft, farm) ranked by "
                          "profit per day, and an on-demand report area for Claude in Excel."),
            ("Prices", "Latest price per item, the price the calculators use, a Cheap / Pricey flag versus the last 7 "
                       "days, how many you can sell per day, and the most to pay to flip it (Buy Below). Type in "
                       "Manual Override to force a price. Use = watch marks market-context items you don't have "
                       "(raid consumables, herbs); they stay out of the Post picks."),
            ("Market", "Every item on the auction house, not just yours: price index by group (potions, herbs, your "
                       "categories) against the last 7 days, a 30-day chart, and the biggest risers and fallers."),
            ("BoE Sniper", "Disenchant snipe limits by required level, TSM Sniper price strings to paste in, and a "
                           "flip checker sized to your gold."),
            ("Disenchant", "Value per disenchant by required level for green armor, green weapons and blues, plus the most "
                           "you should pay. The Deal Checker turns AH listings into BUY / PASS."),
            ("Crafting", "Smelting, blacksmithing stones and cooking. 'If You Farmed' says craft or sell raw; 'If You Buy' "
                         "says whether buying mats to craft makes money; Per Day columns add sales speed."),
            ("Farms", "Farming routes ranked for your level and skills: easy routes only, value per hour after mail "
                      "runs, contested zones flagged."),
            ("Planner", "Is it worth leveling or raising a skill first? Each next level and profession threshold with the "
                        "hours it takes at your speeds (edit them), the better farm or recipe it opens, the gain per hour "
                        "at normal prices, the payback, and whether it fits your weekend."),
            ("Trends", "Pick an item: last 30 days, daily and weekly, plus month by month for all history."),
            ("Timing", "Pick an item: weekday by time-of-day heatmap of the price index. Below it, every item's cheapest "
                       "and priciest weekday and 3-hour block."),
            ("DE Table", "Disenchant odds behind the calculator. Blue cells are editable."),
            ("Settings", "Your character, gold and skills; price basis, AH cut, Salvager, margins; flip and farming "
                         "assumptions."),
            ("Data, Report Data", "The tables Power Query fills. Don't edit them; refresh replaces them. Three more "
                                  "are hidden: Market Data and Movers Data (the Market tab shows them) and Daily Data "
                                  "(Trends' monthly view)."),
        ]),
        ("Reading the data", [
            ("Price index", "1.00 = the item's normal price for the surrounding week; 0.93 = 7% cheaper than normal. Buy in "
                            "green cells, post in orange ones. This removes the market's overall drift, so a falling "
                            "market doesn't make every recent day look cheap."),
            ("Sales speed", "TSM's region numbers cover all 4 US Forever auction houses. 'You Can Sell / Day' = region "
                            "sold per day x this house's share x your share (Settings). Profit per day = profit per "
                            "item x that."),
            ("How often", "TSM republishes the auction-house file every 3 to 12 hours (median 6), so expect 3 "
                          "to 4 snapshots a day; the region file updates daily. Time of day is in 3-hour blocks for that "
                          "reason. Weekday patterns need 2 to 3 weeks of data; time-of-day needs 4+."),
            ("History", "Excel loads the last 90 days of snapshots (Data) and one row per item per day for all "
                        "history (Daily Data, behind the monthly view on Trends), so Refresh All stays quick. The "
                        "Mac mini keeps every snapshot of every item and every history row permanently and copies "
                        "them to your NAS (data-archive) once a day."),
            ("Price types", "Recent = market value of the latest scan (best for timing). Min Buyout = cheapest listing. "
                            "Market Value = TSM's smoothed value. Historical = longer smoothing."),
            ("Disenchanting", "Odds are WoW Forever's table by required level. The Salvager effect (+1 dust or essence 50% "
                              "of the time) comes from the original sheet author's 7,000+ disenchant test. Green armor "
                              "matches that sheet; weapon and blue odds are not yet tested in Forever. The original's "
                              "51-55 row skipped the 5% AH cut; this one applies it everywhere."),
            ("Source", f"Prices from TradeSkillMaster's free public data (tradeskillmaster.com/public-data), via {url}"),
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


# ----------------------------------------------------------------- carry inputs across rebuilds

def _const(v):
    return None if (isinstance(v, str) and v.startswith("=")) else v


def _find_row(ws, test, start=1):
    for r in range(start, ws.max_row + 1):
        if test(r):
            return r
    return None


def _named_cells(wb, nm):
    """Cells of a workbook-level defined name (flattened), or [] if it isn't there."""
    dn = wb.defined_names.get(nm)
    if dn is None:
        return []
    cells = []
    for sheet, coord in dn.destinations:
        if sheet not in wb.sheetnames:
            continue
        got = wb[sheet][coord.replace("$", "")]
        if not isinstance(got, tuple):
            cells.append(got)
        else:
            for row in got:
                cells.extend(row if isinstance(row, tuple) else [row])
    return cells


def read_inputs(path, recipe_names):
    """Read the blue input cells of an existing workbook so a rebuild keeps them."""
    old = load_workbook(path, data_only=False)
    out = {"names": {}, "overrides": {}, "deal": [], "flip": [], "mail": {}, "yields": {}, "yield_extra": [],
           "craft_extra": [], "de": {}, "picks": {}, "ondemand": []}
    for nm in SETTINGS_INPUT_NAMES:
        dn = old.defined_names.get(nm)
        if dn is None:
            continue
        for sheet, coord in dn.destinations:
            if sheet in old.sheetnames:
                out["names"][nm] = _const(old[sheet][coord.replace("$", "")].value)
    if "Prices" in old.sheetnames:
        ws = old["Prices"]
        for r in range(5, ws.max_row + 1):
            iid, ov = ws.cell(r, 1).value, _const(ws.cell(r, 12).value)
            if isinstance(iid, (int, float)) and ov not in (None, ""):
                out["overrides"][int(iid)] = ov
    if "Disenchant" in old.sheetnames:
        ws = old["Disenchant"]
        h = _find_row(ws, lambda r: ws.cell(r, 1).value == "Item" and ws.cell(r, 2).value == "Type")
        if h:
            out["deal"] = [[_const(ws.cell(h + 1 + k, c).value) for c in range(1, 6)] for k in range(15)]
    if "BoE Sniper" in old.sheetnames:
        ws = old["BoE Sniper"]
        h = _find_row(ws, lambda r: ws.cell(r, 1).value == "Item" and str(ws.cell(r, 2).value or "").startswith("Listing"))
        if h:
            out["flip"] = [[_const(ws.cell(h + 1 + k, c).value) for c in range(1, 8)] for k in range(15)]
    if "Farms" in old.sheetnames:
        ws = old["Farms"]
        for r in range(6, ws.max_row + 1):
            rid = ws.cell(r, 17).value
            if isinstance(rid, str) and rid and ws.cell(r, 2).value:
                out["mail"][rid] = _const(ws.cell(r, 7).value)
        h = _find_row(ws, lambda r: ws.cell(r, 1).value == "Route" and ws.cell(r, 3).value == "Item")
        if h:
            for r in range(h + 1, ws.max_row + 1):
                rid, iid = _const(ws.cell(r, 1).value), _const(ws.cell(r, 4).value)
                if rid in (None, "") or iid in (None, ""):
                    continue
                row = [rid, iid, _const(ws.cell(r, 5).value), _const(ws.cell(r, 6).value), _const(ws.cell(r, 7).value)]
                out["yields"][(str(rid), int(iid))] = row
    if "Crafting" in old.sheetnames:
        ws = old["Crafting"]
        for r in range(5, ws.max_row + 1):
            recipe, oid = ws.cell(r, 2).value, ws.cell(r, 4).value
            if recipe and oid and recipe not in recipe_names and not str(recipe).startswith("="):
                out["craft_extra"].append({c: _const(ws.cell(r, c).value) for c in (1, 2, 3, 4, 6, 7, 9, 10, 12, 21)})
    if "DE Table" in old.sheetnames:
        ws = old["DE Table"]
        h = _find_row(ws, lambda r: ws.cell(r, 1).value == "Type" and ws.cell(r, 2).value == "Req Lvl From")
        if h:
            for r in range(h + 1, ws.max_row + 1):
                key = (ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 5).value)
                if key[0]:
                    out["de"][key] = {c: _const(ws.cell(r, c).value) for c in (6, 8, 9, 10)}
    if "Trends" in old.sheetnames:
        out["picks"]["Trends!B3"] = _const(old["Trends"]["B3"].value)
    if "Timing" in old.sheetnames:
        out["picks"]["Timing!B4"] = _const(old["Timing"]["B4"].value)
    if "Market" in old.sheetnames:
        out["picks"]["Market!B4"] = _const(old["Market"]["B4"].value)
    out["tables"] = {}
    for nm_ in PLANNER_TABLE_NAMES:
        cells = _named_cells(old, nm_)
        if cells:
            out["tables"][nm_] = [_const(c.value) for c in cells]
    if "Game Plan" in old.sheetnames:
        ws = old["Game Plan"]
        s = _find_row(ws, lambda r: str(ws.cell(r, 2).value or "").startswith("On-demand report"))
        h = _find_row(ws, lambda r: ws.cell(r, 2).value == "Section", start=s) if s else None
        if h:
            out["ondemand"] = [{c: _const(ws.cell(h + n, c).value) for c in (2, 3, 4, 5, 11, 12, 13)}
                               for n in range(1, GP_ONDEMAND_ROWS + 1)]
    return out


def apply_inputs(wb, carry, layout):
    n = 0
    for nm, v in carry["names"].items():
        dn = wb.defined_names.get(nm)
        if dn is None:
            continue
        for sheet, coord in dn.destinations:
            wb[sheet][coord.replace("$", "")].value = v
            n += 1
    ws = wb["Prices"]
    for r in range(5, ws.max_row + 1):
        iid = ws.cell(r, 1).value
        if isinstance(iid, int) and iid in carry["overrides"]:
            ws.cell(r, 12).value = carry["overrides"][iid]
            n += 1
    for rows, sheet, first in ((carry["deal"], "Disenchant", layout["deal_row"]), (carry["flip"], "BoE Sniper", layout["flip_row"])):
        for k, vals in enumerate(rows):
            for c, v in enumerate(vals, start=1):
                wb[sheet].cell(first + k, c).value = v
            n += 1
    ws = wb["Farms"]
    for r in range(layout["farm_r0"], layout["farm_last"] + 1):
        rid = ws.cell(r, 17).value
        if rid in carry["mail"] and carry["mail"][rid] is not None:
            ws.cell(r, 7).value = carry["mail"][rid]
    seen = set()
    for r in range(layout["yield_r0"], layout["yield_last"] + 1):
        rid, iid = ws.cell(r, 1).value, ws.cell(r, 4).value
        if rid and iid and (str(rid), int(iid)) in carry["yields"]:
            old = carry["yields"][(str(rid), int(iid))]
            for c, v in zip((5, 6, 7), old[2:]):
                ws.cell(r, c).value = v
            seen.add((str(rid), int(iid)))
    extra = [v for k, v in carry["yields"].items() if k not in seen]
    free = [r for r in range(layout["yield_r0"], layout["yield_last"] + 1) if not ws.cell(r, 1).value]
    for row, r in zip(extra, free):
        for c, v in zip((1, 4, 5, 6, 7), row):
            ws.cell(r, c).value = v
    ws = wb["Crafting"]
    free = [r for r in range(layout["craft_r0"], layout["craft_last"] + 1) if not ws.cell(r, 4).value]
    for vals, r in zip(carry["craft_extra"], free):
        for c, v in vals.items():
            ws.cell(r, c).value = v
    ws = wb["DE Table"]
    h = _find_row(ws, lambda r: ws.cell(r, 1).value == "Type" and ws.cell(r, 2).value == "Req Lvl From")
    for r in range(h + 1, ws.max_row + 1):
        key = (ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 5).value)
        if key in carry["de"]:
            for c, v in carry["de"][key].items():
                if v is not None:
                    ws.cell(r, c).value = v
    for ref, v in carry["picks"].items():
        sheet, coord = ref.split("!")
        if v:
            wb[sheet][coord].value = v
    ws = wb["Game Plan"]
    for k, vals in enumerate(carry["ondemand"], start=1):
        for c, v in vals.items():
            ws.cell(layout["od_hdr"] + k, c).value = v
    for nm_, vals in carry.get("tables", {}).items():
        for c, v in zip(_named_cells(wb, nm_), vals):
            if v not in (None, ""):
                c.value = v
                n += 1
    return n


def check_formulas(wb):
    """Stop the build if any formula has unbalanced parentheses: Excel would open the file with a repair prompt
    (and the scheduled report can't see that). Text inside quotes is ignored."""
    import re
    bad = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    depth = 0
                    for ch in re.sub(r'"[^"]*"', '""', v):
                        depth += (ch == "(") - (ch == ")")
                        if depth < 0:
                            break
                    if depth != 0:
                        bad.append(f"{ws.title}!{c.coordinate}")
    if bad:
        sys.exit(f"Not written: {len(bad)} formula(s) with unbalanced parentheses, e.g. {', '.join(bad[:5])}")


def excel_lock(path):
    """Excel's owner file for `path`, if the workbook is open somewhere (~$ + name, or ~$ over the first 2 chars)."""
    d, nm = path.parent, path.name
    for cand in (d / ("~$" + nm), d / ("~$" + nm[2:])):
        if cand.exists():
            return cand
    return None


# ----------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--history", default=str(HERE / "demo_history.csv"))
    ap.add_argument("--out", default="WoWForever_Gold.xlsx")
    ap.add_argument("--live", action="store_true", help="write to the live copy on the NAS (config.local.json)")
    ap.add_argument("--config", default=str(ROOT / "config.json"))
    ap.add_argument("--no-pq", action="store_true", help="skip embedding Power Query (for testing)")
    ap.add_argument("--no-carry", action="store_true", help="don't carry inputs from an existing file at --out")
    ap.add_argument("--force", action="store_true", help="overwrite even if Excel's lock file is present")
    ap.add_argument("--report-path", help="AI report CSV path for Power Query (default: from config.local.json)")
    args = ap.parse_args()

    cfg = json.load(open(args.config, encoding="utf-8"))
    local = load_local()
    if args.report_path:
        local["report_url"] = args.report_path if args.report_path.lower().startswith("http") else None
        local["report_pc"] = args.report_path
    local["report_src"] = local.get("report_url") or local.get("report_pc")
    if not local["report_src"]:
        local.pop("report_src")
    if args.live and not local.get("workbook_mac"):
        sys.exit("--live needs live_dir_mac in config.local.json")
    out = Path(local["workbook_mac"]) if args.live else Path(args.out).expanduser()
    watch, uses = {}, {}
    for row in csv.DictReader(open(ROOT / "watchlist.csv", newline="", encoding="utf-8")):
        watch[int(row["item_id"])] = (row["name"], row["category"])
        uses[int(row["item_id"])] = (row.get("use") or "sell").strip() or "sell"
    data_dir = Path(args.history).expanduser().parent
    market_rows = (list(csv.DictReader(open(data_dir / "market.csv", newline="", encoding="utf-8")))
                   if (data_dir / "market.csv").exists() else [])
    movers_rows = (list(csv.DictReader(open(data_dir / "movers.csv", newline="", encoding="utf-8")))
                   if (data_dir / "movers.csv").exists() else [])
    daily_rows = (list(csv.DictReader(open(data_dir / "daily.csv", newline="", encoding="utf-8")))
                  if (data_dir / "daily.csv").exists() else [])
    groups = [MARKET_ALL] + sorted({cat or "Other" for _, cat in watch.values()})
    de_rows = list(csv.DictReader(open(HERE / "de_table.csv", newline="", encoding="utf-8")))
    recipes = list(csv.DictReader(open(HERE / "recipes.csv", newline="", encoding="utf-8")))
    routes = list(csv.DictReader(open(HERE / "farms.csv", newline="", encoding="utf-8")))
    yields = list(csv.DictReader(open(HERE / "farm_yields.csv", newline="", encoding="utf-8")))
    history = list(csv.DictReader(open(args.history, newline="", encoding="utf-8"))) if Path(args.history).exists() else []
    brackets = []
    for d in de_rows:
        b = (int(d["req_min"]), int(d["req_max"]), d["ilvl_approx"])
        if b not in brackets:
            brackets.append(b)

    carry = None
    if out.exists():
        lock = excel_lock(out)
        if lock and not args.force:
            sys.exit(f"{out} looks open in Excel ({lock.name} is next to it). Close it on your PC, then rerun "
                     "(or pass --force).")
        if not args.no_carry:
            carry = read_inputs(out, {r["recipe"] for r in recipes})

    url, mcode = m_code(cfg)
    wb = Workbook()
    wb._named_styles["Normal"].font = F_BASE
    build_start(wb, cfg, url, local)
    _, p0, p_last = build_prices(wb, watch, uses)
    _, m0, m_last = build_market(wb, groups)
    build_de_table(wb, watch, de_rows)
    _, dis_r0, _dis_last, deal_row = build_disenchant(wb, brackets)
    _, flip_row = build_boe(wb, dis_r0, brackets)
    _, c0, c_last, _n = build_crafting(wb, recipes)
    _, f0, f_last, y0, y_last = build_farms(wb, routes, yields, watch)
    _, pl0, pl1 = build_planner(wb, (f0, f_last), planner_skill_goals(yields, recipes, watch, routes))
    build_trends(wb, "Bronze Bar")
    build_timing(wb, list(range(p0, p_last + 1)), "Copper Ore")
    _, od_hdr = build_gameplan(wb, (p0, 200), (c0, c_last), (f0, f_last), (m0, m_last), local, (pl0, pl1))
    build_settings(wb, cfg, url, local)
    build_data(wb, history)
    build_report_data(wb, bool(local.get("report_src")))
    build_csv_table(wb, "Market Data", "MarketPulse", MARKET_COLUMNS, MARKET_TYPES, market_rows,
                    [16, 11, 22, 7, 9, 9, 8, 8, 21])
    build_csv_table(wb, "Movers Data", "MarketMovers", MOVERS_COLUMNS, MOVERS_TYPES, movers_rows,
                    [8, 7, 5, 8, 32, 12, 7, 10, 10, 9, 9, 9, 8, 10, 16])
    build_csv_table(wb, "Daily Data", "DailyHistory", DAILY_COLUMNS, DAILY_TYPES, daily_rows,
                    [11, 8, 8, 26, 12, 9, 10, 10, 10, 10, 10, 10])
    order = ["Start Here", "Game Plan", "Prices", "Market", "BoE Sniper", "Disenchant", "Crafting", "Farms", "Planner", "Trends",
             "Timing", "DE Table", "Settings", "Data", "Report Data", "Market Data", "Movers Data", "Daily Data"]
    wb._sheets = [wb[n] for n in order]
    for ws in wb.worksheets:
        if ws.title in ("Data", "Report Data", "Market Data", "Movers Data", "Daily Data"):
            continue
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    layout = {"deal_row": deal_row, "flip_row": flip_row, "farm_r0": f0, "farm_last": f_last, "yield_r0": y0,
              "yield_last": y_last, "craft_r0": c0, "craft_last": c_last, "od_hdr": od_hdr}
    carried = apply_inputs(wb, carry, layout) if carry else 0
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    check_formulas(wb)

    tmpdir = Path(tempfile.mkdtemp(prefix="wowgold-build-"))
    tmp = tmpdir / WORKBOOK_NAME
    wb.save(tmp)
    if not args.no_pq:
        queries = [("PriceHistory", "PriceHistory", mcode),
                   ("MarketPulse", "MarketPulse", m_code_csv(cfg, "market.csv", MARKET_COLUMNS, MARKET_TYPES)),
                   ("MarketMovers", "MarketMovers", m_code_csv(cfg, "movers.csv", MOVERS_COLUMNS, MOVERS_TYPES)),
                   ("DailyHistory", "DailyHistory", m_code_csv(cfg, "daily.csv", DAILY_COLUMNS, DAILY_TYPES))]
        if local.get("report_src"):
            queries.append(("AIReport", "AIReport", m_code_report(local["report_src"])))
        info = pq_inject.inject_many(tmp, queries)
        print("Power Query embedded:", ", ".join(f"{i['query']} -> {i['sheet']} {i['ref']}" for i in info))
    if out.exists():
        backups = out.parent / "backups"
        backups.mkdir(exist_ok=True)
        shutil.copy2(out, backups / f"{out.stem}_{datetime.now():%Y%m%d-%H%M%S}.xlsx")
    staged = out.with_name(out.name + ".tmp")
    shutil.copyfile(tmp, staged)
    os.replace(staged, out)
    shutil.rmtree(tmpdir, ignore_errors=True)
    print(f"wrote {out} ({len(history)} history rows, {len(watch)} items"
          + (f", carried {carried} inputs from the previous file" if carry else "") + ")")


if __name__ == "__main__":
    main()
