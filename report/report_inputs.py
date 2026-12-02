#!/usr/bin/env python3
"""Numbers for the daily AI market report.

Reads the logger's history.csv and market gauges, your Settings (from the live workbook on the NAS),
the workbook's reference tables (watchlist, recipes, disenchant odds, farm routes), the weekly
research notes and today's news check, and writes next to each other in the NAS report folder:
    inputs.json   every figure the report may quote, worked out the same way the workbook does
    brief.md      the same, cut down to what the report writer needs, small enough to read in one go
It also moves yesterday's draft.json to draft.prev.json, so a stale draft can't be published and
the writer starts a fresh file. The report writer quotes these numbers; it never computes its own.

    /usr/bin/python3 report/report_inputs.py                 # paths from config.local.json
    /usr/bin/python3 report/report_inputs.py --history H --workbook W --out O [--no-news]

Run it with the macOS system Python (/usr/bin/python3), which has openpyxl.
"""

import argparse
import csv
import gzip
import json
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from statistics import mean

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "workbook"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_workbook as bw  # noqa: E402  (SETTINGS defaults, DE materials, local config)
import news as news_mod  # noqa: E402

BASIS = {"Recent": "recent", "Min Buyout": "min_buyout", "Market Value": "market_value",
         "Historical": "historical", "Region Market": "region_market"}
MINING_UNLOCKS = [(65, "Tin"), (75, "Silver"), (125, "Iron"), (155, "Gold"), (175, "Mithril"),
                  (230, "Truesilver"), (245, "Small Thorium"), (275, "Rich Thorium")]


def r2(x, n=2):
    return None if x is None else round(float(x), n)


def c2s(v):
    """Copper string from history.csv -> silver float (0 when blank)."""
    return float(v) / 100 if v not in ("", None) else 0.0


def num(v):
    return float(v) if v not in ("", None) else 0.0


def read_csv(path):
    return list(csv.DictReader(open(path, newline="", encoding="utf-8")))


def read_settings(path):
    vals = {s[1]: s[3] for s in bw.SETTINGS if s[0] == "input"}
    overrides, source, tables = {}, "defaults (live workbook not found)", {}
    if path and Path(path).exists():
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=False)
        for nm in bw.PLANNER_TABLE_NAMES:  # the Planner tab's speed tables (blue cells)
            cells = bw._named_cells(wb, nm)
            if cells:
                tables[nm] = [c.value for c in cells]
        for nm in list(vals):
            dn = wb.defined_names.get(nm)
            if dn is None:
                continue
            for sheet, coord in dn.destinations:
                v = wb[sheet][coord.replace("$", "")].value
                if not (isinstance(v, str) and v.startswith("=")):
                    vals[nm] = v
        if "Prices" in wb.sheetnames:
            ws = wb["Prices"]
            for r in range(5, ws.max_row + 1):
                iid, ov = ws.cell(r, 1).value, ws.cell(r, 12).value
                if isinstance(iid, (int, float)) and isinstance(ov, (int, float)):
                    overrides[int(iid)] = float(ov)
        saved = datetime.fromtimestamp(Path(path).stat().st_mtime)
        source = f"live workbook, last saved {saved:%a %b %d %I:%M %p}"
    return vals, overrides, source, tables


def skill(v):
    return None if v in (None, "") else int(v)


def fnum(v, n=4):
    return None if v in ("", None) else round(float(v), n)


# ---------------------------------------------------------------------- market, research, news

def market_summary(data_dir):
    """Latest market-wide gauges (logger's market.csv / movers.csv), with a day and a week earlier."""
    mp, vp = data_dir / "market.csv", data_dir / "movers.csv"
    if not mp.exists():
        return None
    rows = [r for r in read_csv(mp) if r.get("items") not in ("", "0", None)]
    if not rows:
        return None
    snaps = sorted({r["snapshot_local"] for r in rows})
    latest = snaps[-1]
    t = datetime.strptime(latest, "%Y-%m-%d %H:%M")

    def before(delta):
        c = [s for s in snaps if datetime.strptime(s, "%Y-%m-%d %H:%M") <= t - delta]
        return c[-1] if c else None
    day, week = before(timedelta(hours=20)), before(timedelta(days=6, hours=12))
    by = {(r["snapshot_local"], r["group"]): r for r in rows}
    groups = []
    for r in sorted((r for r in rows if r["snapshot_local"] == latest),
                    key=lambda r: (r["group"] != "All traded items", -(fnum(r["median_idx"]) or 0))):
        g = r["group"]
        groups.append({"group": g, "items": int(r["items"]), "price_index": fnum(r["median_idx"], 3),
                       "weighted_index": fnum(r["weighted_idx"], 3), "share_up": fnum(r["share_up"], 3),
                       "share_down": fnum(r["share_down"], 3),
                       "index_day_ago": fnum(by.get((day, g), {}).get("median_idx"), 3) if day else None,
                       "index_week_ago": fnum(by.get((week, g), {}).get("median_idx"), 3) if week else None})
    movers = {"up": [], "down": []}
    for r in (read_csv(vp) if vp.exists() else []):
        if int(r["rank"]) > 10:
            continue
        movers[r["direction"]].append({
            "name": r["name"], "category": r["category"], "on_watchlist": r["watched"] == "Y",
            "recent_s": r2(c2s(r["recent"])), "median_7d_s": r2(c2s(r["baseline"])),
            "change_vs_7d": fnum(r["change_vs_7d"], 3), "change_vs_day_ago": fnum(r["change_vs_day_ago"], 3),
            "region_sold_per_day": fnum(r["region_sold_per_day"], 1), "region_sale_rate": fnum(r["region_sale_rate"], 3)})
    return {"snapshot_local": latest, "compared_with": {"day_ago": day, "week_ago": week},
            "how_to_read": ("price_index = median of (price now / that item's median over the previous 7 days); 1.00 = "
                            "normal, 1.20 = 20% above. weighted_index weights items by gold traded per day. share_up = "
                            "share of items 5%+ above normal. 'All traded items' = every item on this auction house the "
                            "US region sells 5+ of a day; other groups are the watchlist categories."),
            "groups": groups, "movers_up": movers["up"], "movers_down": movers["down"]}


def latest_realm_prices(data_dir, ah):
    """{item_id: (recent_s, market_s, name)} from the newest full realm snapshot (for non-watchlist items)."""
    files = sorted((data_dir / "raw" / "realm" / ah).glob("*.csv.gz"))
    if not files:
        return {}
    out = {}
    with gzip.open(files[-1], "rt", encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            try:
                out[int(r["itemId"])] = (c2s(r.get("recent") or 0), c2s(r.get("marketValue") or 0), r.get("name", ""))
            except (KeyError, ValueError):
                pass
    return out


def research_summary(research_dir, items, realm):
    p = research_dir / "notes.json"
    if not p.exists():
        return {"available": False, "note": "No weekly research notes yet."}
    notes = json.load(open(p, encoding="utf-8"))
    today = date.today()
    written = datetime.strptime(notes.get("written", "1970-01-01"), "%Y-%m-%d").date()
    events = []
    for e in notes.get("events", []):
        try:
            d = datetime.strptime(e["date"], "%Y-%m-%d").date()
        except (KeyError, ValueError):
            continue
        if (d - today).days >= -3:
            events.append(dict(e, days_until=(d - today).days))
    events.sort(key=lambda e: e["date"])
    watch = []
    for w in notes.get("watch_items", []):
        iid = int(w.get("item_id") or 0)
        it = items.get(iid)
        if it and not it.get("no_data"):
            px = {k: it.get(k) for k in ("recent_s", "avg7_recent_s", "now_vs_7d", "change_vs_day_ago",
                                         "region_sold_per_day", "region_sale_rate", "you_can_sell_per_day")}
        elif iid in realm:
            px = {"recent_s": r2(realm[iid][0]), "market_s": r2(realm[iid][1]), "note": "not on the watchlist"}
        else:
            px = {"note": "not listed on this auction house right now"}
        watch.append(dict(w, prices=px))
    return {"available": True, "written": notes.get("written"), "age_days": (today - written).days,
            "stale": (today - written).days > 9, "summary": notes.get("summary", ""), "events": events,
            "changes": notes.get("changes", []), "strategies": notes.get("strategies", []), "watch_items": watch,
            "planning": notes.get("planning", []),
            "sources": notes.get("sources", [])}


def news_summary(research_dir, skip=False):
    if skip:
        return {"checked_at": None, "errors": ["news check skipped (--no-news)"], "recent": [], "earlier": []}
    try:
        res = news_mod.update_news(research_dir)
    except Exception as e:  # never let the news check stop the report
        return {"checked_at": None, "errors": [f"news check failed: {type(e).__name__}: {e}"], "recent": [], "earlier": []}
    now = datetime.utcnow()
    recent, earlier = [], []
    for i in res["items"]:
        stamp = i.get("published") or i["first_seen"]
        age_h = (now - datetime.strptime(stamp[:19], "%Y-%m-%dT%H:%M:%S")).total_seconds() / 3600
        if age_h <= 48:  # 48 h, so one missed 4 AM run loses nothing
            recent.append(i)
        elif age_h <= 24 * 7:
            earlier.append({k: i[k] for k in ("source", "tier", "title", "published", "url")})
    return {"checked_at": res["checked_at"], "errors": res["errors"], "recent": recent[:12], "earlier": earlier[:15]}


# ---------------------------------------------------------------------- weekend planner

def weekend_planner(S, tables, level, skills, items, routes, yields, crafts, watch, recipes):
    """Same math as the workbook's Planner tab: is it worth leveling or raising a skill before farming?
    Values use normal prices (resell_at_s: lowest of the 7-day average, TSM market value and region average sale)."""
    cut, gap = float(S["AHCut"]), int(S["LevelGap"])
    runs, pen = float(S["MailRuns"]), float(S["PvPPenalty"])
    weekend = float(S.get("WeekendHours") or 0)
    lvl_gold = float(S.get("LevelGoldPerHour") or 0)
    payback_limit = float(S.get("PaybackLimit") or 0)
    farm_hours = max(0.5, float(S.get("FarmHours") or 0))
    t = {k: tables.get(k) for k in bw.PLANNER_TABLE_NAMES}
    lv = [(int(a), float(b)) for a, b in zip(t["LevelFrom"] or [a for a, _ in bw.LEVEL_RATES],
                                             t["LevelHours"] or [b for _, b in bw.LEVEL_RATES])
          if isinstance(a, (int, float)) and isinstance(b, (int, float))]
    prof = t["SkillProf"] or [p for p, _, _ in bw.SKILL_RATES]
    rate = dict(zip(prof, t["SkillRate"] or [r for _, r, _ in bw.SKILL_RATES]))
    earns = dict(zip(prof, t["SkillEarns"] or [e for _, _, e in bw.SKILL_RATES]))

    def normal(iid):
        return float(items.get(iid, {}).get("resell_at_s") or 0.0)

    def can(y):  # same rule as the Farms tab's Can Gather?
        need = y["skill"]
        if not need:
            return "Yes"
        mine = skills.get(need)
        return "Skill?" if mine is None else ("Yes" if mine >= int(y["min_skill"] or 0) else "No")

    rts = []
    for rt in routes:
        ys = [y for y in yields if y["route_id"] == rt["route_id"]]
        now = sum(float(y["per_hour"]) * normal(int(y["item_id"])) * (1 - cut) for y in ys if can(y) != "No")
        factor = 60 / (60 + runs * 2 * float(rt["mail_min"])) * ((1 - pen) if rt["control"] == "Contested" else 1)
        rts.append({"name": f"{rt['zone']}: {rt['route']}", "value": now * factor, "now": now, "factor": factor,
                    "level_needed": int(rt["mob_max"]) + gap, "easy_now": level - int(rt["mob_max"]) >= gap, "yields": ys})
    easy = [r for r in rts if r["easy_now"]]
    top_now = max(easy, key=lambda r: r["value"]) if easy else None
    best_now = max(0.0, top_now["value"]) if top_now else 0.0

    def hours_per_level(from_level):
        hit = [h for f, h in sorted(lv) if f <= from_level]
        return hit[-1] if hit else (sorted(lv)[0][1] if lv else 0)

    level_goals, hours, prev = [], 0.0, best_now
    for k in range(1, bw.PLANNER_LEVELS + 1):
        L = level + k
        if L > 60:
            break
        hours += hours_per_level(L - 1)
        cands = [r for r in rts if r["level_needed"] <= L]
        top = max(cands, key=lambda r: r["value"]) if cands else None
        value = top["value"] if top else 0.0
        gain = max(0.0, value - best_now)
        payback = hours * max(0.0, best_now - lvl_gold) / gain if gain > 0.5 else None
        verdict = ("No new farm" if value <= prev + 0.5 else "Not better than now" if gain <= 0.5
                   else "More than a weekend" if hours > weekend else "Slow payback" if (payback or 0) > payback_limit
                   else "Fits a weekend")
        level_goals.append({"goal": f"Level {L}", "level": L, "hours": r2(hours, 1), "best_farm": top["name"] if value > 0 else "",
                            "value_s_per_hour": r2(value), "gain_s_per_hour": r2(gain), "payback_hours": r2(payback, 1),
                            "verdict": verdict})
        prev = value

    skill_goals, prev_prof, prev_gain, prev_goal = [], None, 0.0, ""
    for p, thr, opens in bw.planner_skill_goals(yields, recipes, watch, routes):
        if p != prev_prof:
            prev_prof, prev_gain, prev_goal = p, 0.0, ""
        your = skills.get(p)
        g = {"goal": f"{p} {thr}", "profession": p, "skill": thr, "opens": opens, "your_skill": your}
        if your is None:
            skill_goals.append(dict(g, verdict="Set skill on Settings"))
            continue
        points = max(0, thr - your)
        hrs = points / float(rate.get(p) or 1)
        if points == 0:
            skill_goals.append(dict(g, points=0, hours=0, gain_s_per_hour=0, verdict="Have it"))
            prev_gain, prev_goal = 0.0, g["goal"]
            continue
        best_after = -1.0
        for r in easy:
            up = sum(float(y["per_hour"]) * normal(int(y["item_id"])) * (1 - cut) for y in r["yields"]
                     if y["skill"] == p and y["min_skill"] and your < int(y["min_skill"]) <= thr)
            best_after = max(best_after, (r["now"] + up) * r["factor"])
        farm_gain = max(0.0, best_after - best_now)
        craft_day = sum(max(c["profit_per_day_if_buying_s"] or 0, 0) for c in crafts
                        if c["profession"] == p and your < c["skill"] <= thr)
        gain = farm_gain + craft_day / farm_hours
        cost = 0.0 if earns.get(p) == "Yes" else best_now
        payback = hrs * cost / gain if gain > 0.5 else None
        # gains add up as the threshold rises: a goal that adds nothing over the one before it says so
        verdict = ("No gain yet" if gain <= 0.5 else f"Same as {prev_goal}" if gain <= prev_gain + 0.5
                   else "More than a weekend" if hrs > weekend else "Slow payback" if (payback or 0) > payback_limit
                   else "Fits a weekend")
        skill_goals.append(dict(g, points=points, hours=r2(hrs, 1), farm_gain_s_per_hour=r2(farm_gain),
                                craft_profit_per_day_s=r2(craft_day), gain_s_per_hour=r2(gain),
                                payback_hours=r2(payback, 1), verdict=verdict))
        prev_gain, prev_goal = gain, g["goal"]
    fits = sorted((g for g in level_goals + skill_goals if g["verdict"] == "Fits a weekend"),
                  key=lambda g: -(g["gain_s_per_hour"] or 0))
    return {"weekend_hours": weekend, "leveling_gold_per_hour_s": lvl_gold, "payback_limit_hours": payback_limit,
            "best_farm_now": {"route": top_now["name"] if top_now and best_now > 0 else None, "value_s_per_hour": r2(best_now)},
            "speeds": {"hours_per_level_from": {f: h for f, h in sorted(lv)},
                       "skill_points_per_hour": {p: rate.get(p) for p in prof},
                       "earns_while_raising": {p: earns.get(p) for p in prof}},
            "fits_a_weekend": fits, "level_goals": level_goals, "skill_goals": skill_goals}


# ---------------------------------------------------------------------- brief.md

def _s(v):
    return "" if v is None else (f"{v:,.2f}s" if isinstance(v, (int, float)) else str(v))


def _p(v):
    return "" if v is None else f"{v:+.0%}"


def _join(*parts):
    """'A' + 'B' -> 'A. B.' without doubled full stops."""
    out = [str(p).strip().rstrip(".") for p in parts if p and str(p).strip()]
    return (". ".join(out) + ".") if out else ""


def _table(heads, rows):
    out = ["| " + " | ".join(heads) + " |", "|" + "---|" * len(heads)]
    out += ["| " + " | ".join("" if c is None else str(c) for c in r) + " |" for r in rows]
    return out


def render_brief(o):
    """Everything the report writer needs, as compact markdown (well under 40 KB)."""
    ch, st, dq = o["character"], o["settings"], o["data_quality"]
    L = ["# Report brief", "",
         f"Generated {o['generated_local']} from prices through {o['data_through_local']}. Settings: {o['settings_source']}.",
         "This is a digest of inputs.json. Every number in the report must come from this file.", "",
         "## Data quality", f"- {dq['realm_snapshots']} snapshots over {dq['days_covered']} days "
         f"({dq['first_snapshot_local']} to {dq['last_snapshot_local']}); region file {dq['latest_region_snapshot_utc']}."]
    L += [f"- Warning: {w}" for w in dq["warnings"]] + [""]
    sk = ", ".join(f"{k} {'blank' if v is None else v}" for k, v in ch["skills"].items())
    L += ["## Stephen", f"- Level {ch['level']}, {ch['gold']:g}g ({ch['gold_s']:,.0f}s). Most to spend on one purchase: "
          f"{o['max_spend_one_purchase_s']:,.0f}s. He can sell {o['sales_share_of_region']:.1%} of US region sales.",
          f"- Skills: {sk}. Grey mobs at level {ch['grey_level']} and below; Easy routes need mobs up to level "
          f"{ch['easy_route_mob_max']}."]
    L += [f"- Next unlock, {k}: {v}" for k, v in ch["next_unlocks"].items()]
    keys = ("AHCut", "FlipMargin", "MinSaleRate", "MinProfitPerDay", "TargetMargin", "FarmHours", "MailRuns",
            "LevelGap", "PvPPenalty", "SalvagerOn", "PriceBasis")
    L += ["- Settings: " + ", ".join(f"{k} {st.get(k)}" for k in keys), ""]

    L += ["## Buy now (buy_now: the only items the Buy section may recommend)"]
    if o["buy_now"]:
        L += _table(["Item", "Now", "Buy below", "Resell at", "Profit/item", "He sells/day", "Profit/day", "Region sold/day", "Sale rate"],
                    [[i["name"], _s(i["recent_s"]), _s(i["buy_below_s"]), _s(i["resell_at_s"]), _s(i["resale_profit_per_item_s"]),
                      i["you_can_sell_per_day"], _s(i["resale_profit_per_day_s"]), i["region_sold_per_day"], i["region_sale_rate"]]
                     for i in o["buy_now"]])
    else:
        L.append("- Empty: nothing is far enough under what it usually sells for. Write one Buy row saying so.")
    L += ["", "## Post now (his goods that are pricey vs the 7-day average: sell what he has)"]
    L += _table(["Item", "Now", "7-day avg", "Now vs 7d", "Region avg sale", "Extra/item", "He sells/day", "Extra/day", "Sale rate", "vs day ago"],
                [[i["name"], _s(i["recent_s"]), _s(i["avg7_recent_s"]), _p(i["now_vs_7d"]), _s(i["region_avg_sale_s"]),
                  _s(i["post_extra_per_item_s"]), i["you_can_sell_per_day"], _s(i["post_extra_per_day_s"]), i["region_sale_rate"],
                  _p(i["change_vs_day_ago"])] for i in o["post_now"]]) if o["post_now"] else ["- Nothing pricey right now."]
    mv = o["movers_vs_day_ago"]
    L += ["", "## His goods: movers vs a day ago (worth 1s+, he sells 1+ a day)",
          "- Up: " + "; ".join(f"{i['name']} {_p(i['change_vs_day_ago'])} ({_s(i['recent_s'])})" for i in mv["up"]),
          "- Down: " + "; ".join(f"{i['name']} {_p(i['change_vs_day_ago'])} ({_s(i['recent_s'])})" for i in mv["down"]), ""]

    m = o.get("market")
    L += ["## Market-wide gauges (every item on the auction house, from the logger)"]
    if m:
        L += [f"- As of {m['snapshot_local']}; compared with {m['compared_with']['day_ago']} (day ago) and "
              f"{m['compared_with']['week_ago']} (week ago). {m['how_to_read']}"]
        L += _table(["Group", "Items", "Price index", "Weighted", "Share up", "Share down", "Index day ago", "Index week ago"],
                    [[g["group"], g["items"], g["price_index"], g["weighted_index"], _p(g["share_up"]).lstrip("+"),
                      _p(g["share_down"]).lstrip("+"), g["index_day_ago"], g["index_week_ago"]] for g in m["groups"]])
        for d in ("up", "down"):
            L += ["", f"Biggest {'risers' if d == 'up' else 'fallers'} across all traded items (vs their 7-day median):"]
            L += _table(["Item", "Category", "Now", "7-day median", "vs 7d", "vs day ago", "Region sold/day", "Sale rate"],
                        [[i["name"] + (" (watchlist)" if i["on_watchlist"] else ""), i["category"], _s(i["recent_s"]),
                          _s(i["median_7d_s"]), _p(i["change_vs_7d"]), _p(i["change_vs_day_ago"]),
                          i["region_sold_per_day"], i["region_sale_rate"]] for i in m[f"movers_{d}"]])
    else:
        L.append("- Not available yet.")
    if o.get("watch_only_items"):
        L += ["", "Watch-only items (raid consumables, herbs and reagents he doesn't have; market context, never Sell rows):"]
        L += _table(["Item", "Category", "Now", "7-day avg", "Now vs 7d", "vs day ago", "Region sold/day", "Sale rate"],
                    [[i["name"], i["category"], _s(i["recent_s"]), _s(i["avg7_recent_s"]), _p(i["now_vs_7d"]),
                      _p(i["change_vs_day_ago"]), i["region_sold_per_day"], i["region_sale_rate"]] for i in o["watch_only_items"]])
    L.append("")

    cr = [c for c in o["crafts"] if (c["profit_per_day_if_buying_s"] or 0) > 0 or (c["gain_per_day_on_farmed_mats_s"] or 0) > 0][:10]
    L += ["## Crafts (top 10 by profit per day)"]
    L += _table(["Recipe", "Profession", "Skill", "He can craft", "Profit/craft", "Crafts he sells/day", "Profit/day buying mats",
                 "Gain/day on farmed mats", "Output region sold/day"],
                [[c["recipe"], c["profession"], c["skill"], c["you_can_craft"], _s(c["profit_if_buying_mats_s"]),
                  c["crafts_you_can_sell_per_day"], _s(c["profit_per_day_if_buying_s"]), _s(c["gain_per_day_on_farmed_mats_s"]),
                  c["output_region_sold_per_day"]] for c in cr]) if cr else ["- No profitable crafts right now."]
    de = o["disenchant"]
    L += ["", f"## Disenchant (Salvager {'on' if de['salvager_on'] else 'off'}, {_s(de['salvager_cost_per_de_s'])} per disenchant)"]
    L += _table(["Required level", "Green armor value", "Green weapon value", "Blue value", "Max buy green", "Max buy blue"],
                [[b["required_level"], _s(b["green_armor_ev_s"]), _s(b["green_weapon_ev_s"]), _s(b["blue_ev_s"]),
                  _s(b["max_buy_green_safe_s"]), _s(b["max_buy_blue_s"])] for b in de["brackets"]])
    L += ["", f"## Farms ranked (Easy routes only; per hour after mail runs; he farms {st.get('FarmHours')} h)"]
    for f in o["farms_ranked"][:5]:
        prods = "; ".join(f"{p['item']} {p['per_hour']}/h {_s(p['value_per_hour_s'])}/h"
                          + (f" (needs {p['needs']}: {p['can_gather']})" if p["needs"] else "")
                          + ("" if p["sells_fast_enough"] == "Yes" else f" [{p['sells_fast_enough']}: farms {p['farmed_per_day']}/day, "
                             f"sells {p['you_can_sell_per_day']}/day]") for p in f["products"])
        L.append(f"- {f['zone']}: {f['route']} (mobs {f['mob_levels']}, {f['control']}, mail {f['mailbox']} {f['mail_trip_min']} min): "
                 f"{_s(f['after_mail_runs_s_per_hour'])}/h after mail runs, ranking {_s(f['ranking_value_s_per_hour'])}/h. {prods}")
    if not o["farms_ranked"]:
        L.append("- No Easy route for his level.")
    L += ["", "## Farms that open up next (for Skill-ups)"]
    L += [f"- {f['zone']}: {f['route']}: Easy at level {f['level_needed_for_easy']} (mobs {f['mob_levels']}, {f['control']}), "
          f"{_s(f['after_mail_runs_s_per_hour'])}/h after mail runs" for f in o["farms_next_to_open"]] + [""]

    pl = o.get("planner")
    if pl:
        bn = pl["best_farm_now"]
        sp = pl["speeds"]
        L += ["## Weekend planner (Planner tab: is it worth leveling or raising a skill first?)",
              f"- Weekend: {pl['weekend_hours']:g} hours. Best Easy farm now at normal prices: "
              f"{bn['route'] or 'none'}{', ' + _s(bn['value_s_per_hour']) + '/h' if bn['route'] else ''}. "
              "Normal prices = lowest of the 7-day average, TSM market value and region average sale.",
              "- His speeds (his own rough guesses on the Planner tab, not measured): hours per level from level "
              + ", ".join(f"{f}: {h:g}" for f, h in sp["hours_per_level_from"].items())
              + "; skill points per hour " + ", ".join(f"{p} {r:g}" + (" (raised while gathering)" if sp["earns_while_raising"].get(p) == "Yes" else "")
                                                       for p, r in sp["skill_points_per_hour"].items() if r)
              + f". Leveling earns about {pl['leveling_gold_per_hour_s']:g} s/h; a goal must pay back within "
              f"{pl['payback_limit_hours']:g} hours of play."]
        if pl["fits_a_weekend"]:
            L += ["", "Goals that fit a weekend, best gain first:"]
            L += _table(["Goal", "Hours", "Gain (s/h)", "Payback (h)", "What it opens"],
                        [[g["goal"], g["hours"], _s(g["gain_s_per_hour"]), g.get("payback_hours"),
                          g.get("best_farm") or g.get("opens", "")] for g in pl["fits_a_weekend"]])
        else:
            L += ["- Nothing that fits a weekend pays off right now."]
        rows = [g for g in pl["level_goals"] if g["verdict"] not in ("No new farm",)]
        if rows:
            L += ["", "Level goals (levels that open a better farm):"]
            L += _table(["Level", "Hours", "Best farm then", "Value (s/h)", "Gain (s/h)", "Payback (h)", "Verdict"],
                        [[g["level"], g["hours"], g["best_farm"], _s(g["value_s_per_hour"]), _s(g["gain_s_per_hour"]),
                          g["payback_hours"], g["verdict"]] for g in rows])
        rows = [g for g in pl["skill_goals"] if g["verdict"] != "Have it" and not g["verdict"].startswith("Same as")]
        if rows:
            L += ["", "Skill goals not reached yet:"]
            L += _table(["Goal", "Points", "Hours", "Gain (s/h)", "Payback (h)", "Verdict", "What it opens"],
                        [[g["goal"], g.get("points", ""), g.get("hours", ""), _s(g.get("gain_s_per_hour")),
                          g.get("payback_hours"), g["verdict"], g["opens"]] for g in rows])
        L.append("")

    r = o["research"]
    L += ["## Weekly research notes"]
    if r.get("available"):
        L += [f"- Written {r['written']} ({r['age_days']} days ago){' - STALE, mention it in Watch out' if r['stale'] else ''}. "
              f"{r['summary']}"]
        if r["events"]:
            L += ["", "Calendar:"] + [f"- {e['date']} (in {e['days_until']} days): {_join(e.get('name'), e.get('impact'))} "
                                      f"[{'confirmed' if e.get('confirmed') else 'unconfirmed'}; sources {e.get('sources', [])}]"
                                      for e in r["events"]]
        if r["changes"]:
            L += ["", "Rule and patch changes:"] + [f"- {c.get('date', '')}: {_join(c.get('what'), c.get('effect'))} "
                                                    f"[sources {c.get('sources', [])}]" for c in r["changes"]]
        if r["strategies"]:
            L += ["", "Strategy ideas:"] + [f"- {_join(s.get('idea'), s.get('why'))} Fits him now: "
                                            f"{'yes' if s.get('fits_now') else 'no'}. Needs: {s.get('needs') or '-'}. "
                                            f"Confidence {s.get('confidence', '')} [sources {s.get('sources', [])}]"
                                            for s in r["strategies"]]
        if r.get("planning"):
            L += ["", "Worth leveling toward (weekend-sized goals):"] + [
                f"- {_join(g.get('goal'), g.get('payoff'))} Effort: {g.get('effort_hours', '?')} hours "
                f"({'fits a weekend' if g.get('fits_a_weekend') else 'more than a weekend'}). {_join(g.get('lasts'))} "
                f"[sources {g.get('sources', [])}]" for g in r["planning"]]
        if r["watch_items"]:
            L += ["", "Items the research says to watch (prices from his auction house today):"]
            L += _table(["Item", "Expect", "Until", "Why", "Now", "7-day avg", "Now vs 7d", "vs day ago", "Region sold/day", "Note"],
                        [[w.get("name"), w.get("expect"), w.get("until", ""), w.get("why", ""), _s(w["prices"].get("recent_s")),
                          _s(w["prices"].get("avg7_recent_s") or w["prices"].get("market_s")), _p(w["prices"].get("now_vs_7d")),
                          _p(w["prices"].get("change_vs_day_ago")), w["prices"].get("region_sold_per_day", ""),
                          w["prices"].get("note", "")] for w in r["watch_items"]])
        if r["sources"]:
            L += ["", "Sources:"] + [f"- [{s.get('id')}] {s.get('publisher', '')} ({s.get('tier', '')}, {s.get('published', '')}): "
                                     f"{s.get('title', '')}" for s in r["sources"]]
    else:
        L.append(f"- {r.get('note')}")
    n = o["news"]
    L += ["", f"## News since yesterday (checked {n['checked_at']})"]
    L += [f"- Feed problem: {e}" for e in n["errors"]]
    for i in n["recent"]:
        L.append(f"- {i['published'][:10]} {i['source']} ({i['tier']}): {i['title']}. {i['summary']} <{i['url']}>")
        L += [f"    - {line}" for line in i.get("economy_lines", [])[:8]]
    if not n["recent"]:
        L.append("- No new WoW: Forever news.")
    if n["earlier"]:
        L += ["", "Earlier this week (titles only): " + "; ".join(f"{i['published'][:10]} {i['source']}: {i['title']}" for i in n["earlier"])]
    return "\n".join(L) + "\n"


def main():
    local = bw.load_local()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--history", default=str(Path.home() / "wowforever-gold-data" / "history.csv"))
    ap.add_argument("--status", default=str(Path.home() / "wowforever-gold-data" / "status.json"))
    ap.add_argument("--workbook", default=local.get("workbook_mac"))
    ap.add_argument("--out", default=str(Path(local["report_dir_mac"]) / "inputs.json") if local.get("report_dir_mac") else "inputs.json")
    ap.add_argument("--no-news", action="store_true", help="skip the online news check (testing)")
    args = ap.parse_args()
    out_dir = Path(args.out).parent
    out_dir.mkdir(parents=True, exist_ok=True)
    data_dir = Path(args.history).parent
    research_dir = out_dir / "research"
    cfg = json.load(open(ROOT / "config.json", encoding="utf-8"))
    # Yesterday's draft goes to draft.prev.json: the writer then creates a fresh draft.json (no need to
    # read the old one first), and publish_report.py can't pick up a stale draft by mistake.
    old_draft = out_dir / "draft.json"
    if old_draft.exists():
        old_draft.replace(out_dir / "draft.prev.json")
        print("moved the previous draft.json to draft.prev.json")

    S, overrides, settings_source, tables = read_settings(args.workbook)
    cut = float(S["AHCut"])
    share = float(S["AHShare"]) * float(S["YourShare"])
    level = int(S["CharLevel"] or 1)
    gold = float(S["NetGold"] or 0)
    skills = {p: skill(S[f"Skill{p}"]) for p in ("Mining", "Blacksmithing", "Enchanting", "Fishing", "Cooking")}

    watch = {int(r["item_id"]): (r["name"], r["category"]) for r in read_csv(ROOT / "watchlist.csv")}
    # use = "watch": market context only (raid consumables, herbs...); he doesn't have these to sell
    watch_only = {int(r["item_id"]) for r in read_csv(ROOT / "watchlist.csv") if (r.get("use") or "").strip() == "watch"}
    hist = read_csv(args.history)
    by_item = {}
    for r in hist:
        r["_t"] = datetime.strptime(r["snapshot_local"], "%Y-%m-%d %H:%M")
        by_item.setdefault(int(r["item_id"]), []).append(r)
    for rows in by_item.values():
        rows.sort(key=lambda r: r["_t"])
    snaps = sorted({r["_t"] for r in hist})

    # ---------------------------------------------------------------- items
    items, price_used, sold = {}, {}, {}
    for iid, (name, cat) in watch.items():
        rows = by_item.get(iid, [])
        if not rows:
            items[iid] = {"id": iid, "name": name, "category": cat, "watch_only": iid in watch_only, "no_data": True}
            price_used[iid], sold[iid] = overrides.get(iid, 0.0), 0.0
            continue
        last = rows[-1]
        recent = c2s(last["recent"])
        basis_val = c2s(last[BASIS.get(S["PriceBasis"], "recent")])
        used = overrides.get(iid, basis_val if basis_val > 0 else c2s(last["region_market"]))
        window = [c2s(r["recent"]) for r in rows if r["_t"] >= last["_t"] - timedelta(days=7) and r["recent"]]
        avg7 = mean(window) if window else 0.0
        now_vs = recent / avg7 - 1 if recent > 0 and avg7 > 0 else None
        thr = float(S["SignalThreshold"])
        signal = None if now_vs is None else ("Cheap" if now_vs <= -thr else "Pricey" if now_vs >= thr else "Normal")
        spd = num(last["region_sold_per_day"])
        sellable = spd * share
        day_ago = [r for r in rows if r["_t"] <= last["_t"] - timedelta(hours=20) and r["recent"]]
        # Resell at the lowest of the 7-day average, TSM market value and the region's average sale, so a
        # spiky scan in a thin average can't make something look cheap (same as the workbook's Prices!W).
        lows = [v for v in (avg7, c2s(last["market_value"]), c2s(last["region_avg_sale"])) if v > 0]
        resell_at = min(lows) if lows else None
        resale = resell_at * (1 - cut) - recent if recent > 0 and resell_at else None
        buy_below = resell_at * (1 - cut) * (1 - float(S["FlipMargin"])) if resell_at else None
        extra = (recent - avg7) * (1 - cut) if recent > 0 and avg7 > 0 else None
        items[iid] = {
            "id": iid, "name": name, "category": cat, "watch_only": iid in watch_only,
            "recent_s": r2(recent), "min_buyout_s": r2(c2s(last["min_buyout"])), "market_s": r2(c2s(last["market_value"])),
            "region_avg_sale_s": r2(c2s(last["region_avg_sale"])), "price_used_s": r2(used),
            "avg7_recent_s": r2(avg7), "snapshots_in_avg": len(window), "now_vs_7d": r2(now_vs, 3), "signal": signal,
            "region_sold_per_day": r2(spd, 1), "region_sale_rate": r2(num(last["region_sale_rate"]), 3),
            "you_can_sell_per_day": r2(sellable, 1),
            "change_vs_prev_snapshot": r2(recent / c2s(rows[-2]["recent"]) - 1, 3) if len(rows) > 1 and c2s(rows[-2]["recent"]) > 0 and recent > 0 else None,
            "change_vs_day_ago": r2(recent / c2s(day_ago[-1]["recent"]) - 1, 3) if day_ago and recent > 0 else None,
            "resell_at_s": r2(resell_at), "buy_below_s": r2(buy_below),
            "meets_flip_margin": bool(recent > 0 and buy_below and recent <= buy_below),
            "resale_profit_per_item_s": r2(resale), "resale_profit_per_day_s": r2(resale * sellable) if resale is not None else None,
            "post_extra_per_item_s": r2(extra), "post_extra_per_day_s": r2(extra * sellable) if extra is not None else None,
            "manual_override": iid in overrides,
        }
        price_used[iid], sold[iid] = used, spd

    def p(iid):
        return price_used.get(int(iid), 0.0)

    min_rate = float(S["MinSaleRate"])
    min_day = float(S.get("MinProfitPerDay") or 0)
    buy = sorted((i for i in items.values() if i.get("meets_flip_margin") and (i.get("resale_profit_per_item_s") or 0) > 0
                  and (i.get("you_can_sell_per_day") or 0) >= 1 and (i.get("region_sale_rate") or 0) >= min_rate
                  and (i.get("resale_profit_per_day_s") or 0) >= min_day),
                 key=lambda i: -(i["resale_profit_per_day_s"] or 0))[:10]
    post = sorted((i for i in items.values() if i.get("signal") == "Pricey" and not i["watch_only"]),
                  key=lambda i: -(i["post_extra_per_day_s"] or 0))[:10]
    # movers among his own goods worth 1s+ that he can sell at least 1 of a day (skips penny noise)
    movers = sorted((i for i in items.values() if i.get("change_vs_day_ago") is not None and not i["watch_only"]
                     and (i.get("recent_s") or 0) >= 1 and (i.get("you_can_sell_per_day") or 0) >= 1),
                    key=lambda i: i["change_vs_day_ago"])
    movers = {"down": [i for i in movers if i["change_vs_day_ago"] < 0][:5],
              "up": [i for i in movers[::-1] if i["change_vs_day_ago"] > 0][:5]}
    # watch-only items (raid consumables, herbs...): market context, not things he can sell
    watch_market = sorted((i for i in items.values() if i["watch_only"] and not i.get("no_data")),
                          key=lambda i: -(i.get("now_vs_7d") or 0))

    # ---------------------------------------------------------------- crafting
    crafts = []
    for rec in read_csv(ROOT / "workbook" / "recipes.csv"):
        out_id, oq = int(rec["output_id"]), int(rec["output_qty"])
        mat = int(rec["reagent1_qty"]) * p(rec["reagent1_id"])
        if rec["reagent2_id"]:
            mat += int(rec["reagent2_qty"]) * p(rec["reagent2_id"])
        outv = oq * p(out_id) * (1 - cut)
        prof = rec["profession"]
        mine = skills.get(prof)
        can = "Set skill" if mine is None and prof in skills else ("Yes" if mine is not None and mine >= int(rec["skill"]) else f"Need {rec['skill']}")
        per_day = sold.get(out_id, 0.0) * share / max(1, oq)
        crafts.append({
            "recipe": rec["recipe"], "profession": prof, "skill": int(rec["skill"]), "you_can_craft": can,
            "mat_cost_s": r2(mat), "output_value_after_cut_s": r2(outv), "profit_if_buying_mats_s": r2(outv - mat),
            "gain_vs_selling_mats_raw_s": r2(outv - mat * (1 - cut)), "output_region_sold_per_day": r2(sold.get(out_id, 0.0), 1),
            "crafts_you_can_sell_per_day": r2(per_day, 1), "profit_per_day_if_buying_s": r2((outv - mat) * per_day),
            "gain_per_day_on_farmed_mats_s": r2((outv - mat * (1 - cut)) * per_day), "note": rec["note"],
        })
    crafts.sort(key=lambda c: -(c["profit_per_day_if_buying_s"] or 0))

    # ---------------------------------------------------------------- disenchanting
    mats = {}
    for iid, swap, ratio, _ in bw.DE_MATERIALS:
        mats[iid] = max(p(iid), ratio * p(swap)) if swap else p(iid)
    salv_on = S["SalvagerOn"] == "Yes"
    placement = 2 * p(11137) + p(11174)
    salv_per_de = placement / float(S["DEsPerSalvager"]) if salv_on and float(S["DEsPerSalvager"] or 0) > 0 else 0.0
    ev = {}
    for d in read_csv(ROOT / "workbook" / "de_table.csv"):
        key = (d["type"], int(d["req_min"]), int(d["req_max"]))
        qty = (int(d["min_qty"]) + int(d["max_qty"])) / 2
        bonus = float(S["SalvagerChance"]) if salv_on and d["salvager_bonus"] == "Y" else 0.0
        ev[key] = ev.get(key, 0.0) + float(d["chance"]) * (qty + bonus) * mats.get(int(d["item_id"]), 0.0) * (1 - cut)
    brackets = sorted({(k[1], k[2]) for k in ev})
    margin = float(S["TargetMargin"])
    de = []
    for lo, hi in brackets:
        ga = ev.get(("Green Armor", lo, hi), 0.0) - salv_per_de
        gw = ev.get(("Green Weapon", lo, hi), 0.0) - salv_per_de
        bl = ev.get(("Blue", lo, hi), 0.0)
        de.append({"required_level": f"{lo}-{hi}", "green_armor_ev_s": r2(ga), "green_weapon_ev_s": r2(gw), "blue_ev_s": r2(bl),
                   "max_buy_green_safe_s": r2(max(0, min(ga, gw) * (1 - margin))), "max_buy_blue_s": r2(max(0, bl * (1 - margin)))})

    # ---------------------------------------------------------------- farms
    yields = read_csv(ROOT / "workbook" / "farm_yields.csv")
    hours, gap, runs, pen = float(S["FarmHours"]), int(S["LevelGap"]), float(S["MailRuns"]), float(S["PvPPenalty"])
    farms = []
    for rt in read_csv(ROOT / "workbook" / "farms.csv"):
        vs = level - int(rt["mob_max"])
        easy = "Easy" if vs >= gap else ("Risky" if vs >= 0 else "Too high")
        prods, value, flags = [], 0.0, set()
        for y in (y for y in yields if y["route_id"] == rt["route_id"]):
            iid, ph = int(y["item_id"]), float(y["per_hour"])
            need, minsk = y["skill"], int(y["min_skill"]) if y["min_skill"] else 0
            mine = skills.get(need) if need else None
            can = "Yes" if not need else ("Skill?" if mine is None else ("Yes" if mine >= minsk else "No"))
            v = 0.0 if can == "No" else ph * p(iid) * (1 - cut)
            sellable = sold.get(iid, 0.0) * share
            sells = "No data" if sold.get(iid, 0.0) == 0 else ("Yes" if ph * hours <= sellable else "Slow")
            flags.add(can)
            value += v
            prods.append({"item": watch[iid][0], "per_hour": ph, "needs": f"{need} {minsk}" if need else "", "can_gather": can,
                          "price_s": r2(p(iid)), "value_per_hour_s": r2(v), "region_sold_per_day": r2(sold.get(iid, 0.0), 1),
                          "you_can_sell_per_day": r2(sellable, 1), "farmed_per_day": r2(ph * hours, 1), "sells_fast_enough": sells})
        after = value * 60 / (60 + runs * 2 * float(rt["mail_min"]))
        rank_val = after * ((1 - pen) if rt["control"] == "Contested" else 1) if easy == "Easy" else 0.0
        farms.append({"zone": rt["zone"], "route": rt["route"], "mob_levels": f"{rt['mob_min']}-{rt['mob_max']}",
                      "control": rt["control"], "mailbox": rt["mailbox"], "mail_trip_min": int(rt["mail_min"]),
                      "levels_above_toughest_mob": vs, "easy": easy,
                      "skills": "Some need more skill" if "No" in flags else ("Skills not set" if "Skill?" in flags else "OK"),
                      "value_per_hour_s": r2(value), "after_mail_runs_s_per_hour": r2(after), "ranking_value_s_per_hour": r2(rank_val),
                      "products": prods, "notes": rt["notes"]})
    ranked = sorted((f for f in farms if f["ranking_value_s_per_hour"] > 0), key=lambda f: -f["ranking_value_s_per_hour"])
    for f in farms:
        f["level_needed_for_easy"] = int(f["mob_levels"].split("-")[1]) + gap
    soon = sorted((f for f in farms if f["easy"] != "Easy"), key=lambda f: (f["level_needed_for_easy"], -f["after_mail_runs_s_per_hour"]))

    # ---------------------------------------------------------------- skills
    next_unlocks = {}
    if skills["Mining"] is not None:
        nxt = [(s, n) for s, n in MINING_UNLOCKS if s > skills["Mining"]]
        next_unlocks["Mining"] = f"Next node: {nxt[0][1]} at {nxt[0][0]}" if nxt else "All nodes unlocked"
    for prof in ("Blacksmithing", "Cooking"):
        if skills[prof] is not None:
            ups = sorted({(c["skill"], c["recipe"]) for c in crafts if c["profession"] == prof and c["skill"] > skills[prof]})
            next_unlocks[prof] = f"Next recipe in the workbook: {ups[0][1]} at {ups[0][0]}" if ups else "All workbook recipes unlocked"
    if skills["Enchanting"] is not None and skills["Enchanting"] < 140:
        next_unlocks["Enchanting"] = "Arcane Salvager needs Enchanting 140"

    # ---------------------------------------------------------------- data quality
    status = json.load(open(args.status)) if Path(args.status).exists() else {}
    span_h = (snaps[-1] - snaps[0]).total_seconds() / 3600 if len(snaps) > 1 else 0
    warnings = []
    if span_h < 7 * 24:
        warnings.append(f"Only {len(snaps)} snapshots over {span_h / 24:.1f} days: Cheap/Pricey signals compare against less "
                        "than a week, so treat them as early and low confidence.")
    if S.get("SkillMining") in (None, "") or any(v is None for v in skills.values()):
        warnings.append("Some profession skills are blank on Settings, so skill checks are skipped for those professions.")
    out = {
        "generated_local": datetime.now().strftime("%a %b %d, %I:%M %p").replace(" 0", " "),
        "generated_iso": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "data_through_local": snaps[-1].strftime("%a %b %d, %I:%M %p").replace(" 0", " ") if snaps else None,
        "data_quality": {"realm_snapshots": len(snaps), "first_snapshot_local": snaps[0].strftime("%Y-%m-%d %H:%M") if snaps else None,
                         "last_snapshot_local": snaps[-1].strftime("%Y-%m-%d %H:%M") if snaps else None,
                         "days_covered": r2(span_h / 24, 1), "latest_region_snapshot_utc": status.get("latest_region_snapshot_utc"),
                         "warnings": warnings},
        "character": {"level": level, "gold": gold, "gold_s": r2(gold * 100), "skills": skills,
                      "grey_level": level - level // 10 - 5 if level < 40 else level - level // 5 - 1,
                      "easy_route_mob_max": level - gap, "next_unlocks": next_unlocks},
        "settings": {k: v for k, v in S.items()}, "settings_source": settings_source,
        "sales_share_of_region": r2(share, 4),
        "max_spend_one_purchase_s": r2(gold * 100 * float(S["MaxShareGold"])),
        "buy_now": buy, "post_now": post, "movers_vs_day_ago": movers, "watch_only_items": watch_market,
        "crafts": crafts, "disenchant": {"salvager_on": salv_on, "salvager_cost_per_de_s": r2(salv_per_de), "brackets": de},
        "farms_ranked": ranked, "farms_next_to_open": soon[:4], "farms_all": farms,
        "items": list(items.values()),
    }
    out["planner"] = weekend_planner(S, tables, level, skills, items, read_csv(ROOT / "workbook" / "farms.csv"), yields,
                                     crafts, watch, read_csv(ROOT / "workbook" / "recipes.csv"))
    out["market"] = market_summary(data_dir)
    out["research"] = research_summary(research_dir, items, latest_realm_prices(data_dir, cfg["auction_house"]))
    out["news"] = news_summary(research_dir, skip=args.no_news)
    tmp = Path(str(args.out) + ".tmp")
    tmp.write_text(json.dumps(out, indent=1, default=str), encoding="utf-8")
    tmp.replace(args.out)
    brief = render_brief(out)
    tmp = out_dir / "brief.md.tmp"
    tmp.write_text(brief, encoding="utf-8")
    tmp.replace(out_dir / "brief.md")
    print(f"wrote {args.out} and brief.md ({len(brief.encode('utf-8')) // 1024} KB)")
    print(f"market gauges: {'yes' if out['market'] else 'not available'}; research notes: "
          f"{'written ' + str(out['research'].get('written')) if out['research'].get('available') else 'none yet'}; "
          f"news: {len(out['news']['recent'])} new, errors {out['news']['errors'] or 'none'}")
    print(f"settings: {settings_source}; level {level}, {gold:g}g, skills {skills}")
    print(f"data: {len(snaps)} snapshots through {out['data_through_local']}; buy {len(buy)}, post {len(post)}, "
          f"easy farms {len(ranked)}, crafts {len(crafts)}")
    for w in warnings:
        print("warning:", w)


if __name__ == "__main__":
    main()
