#!/usr/bin/env python3
"""Validate the weekly research and publish it (format in report/RESEARCH_SPEC.md).

Reads, in <NAS report folder>/research/:
    notes_draft.json    structured notes (events, changes, strategies, watch items, planning, sources)
    weekly_draft.md     the brief Stephen reads
and writes:
    notes.json                      what report_inputs.py feeds to the daily report
    archive/notes-YYYY-MM-DD.json   a copy per week
    weekly/YYYY-MM-DD.md, weekly.md the brief + a watch-list price table + the source list
then copies the brief to the secret report gist as weekly.md (report_gist_id in config.local.json).

    /usr/bin/python3 report/publish_research.py            # paths from config.local.json
    /usr/bin/python3 report/publish_research.py --dir DIR --no-gist

Exits 1 with a list of problems if the drafts break the spec; fix them and rerun.
"""

import argparse
import json
import re
import shutil
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "workbook"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_workbook as bw  # noqa: E402
from publish_report import clean  # noqa: E402  (no em dashes, tidy spaces)

TIERS = {"official", "news", "data", "guide", "community"}
EXPECT = {"up", "down", "volatile", "steady"}
CONF = {"High", "Medium", "Low"}
MAX = {"events": 12, "changes": 12, "strategies": 12, "watch_items": 25, "planning": 8, "sources": 40}
LEN = {"summary": 600, "name": 160, "idea": 160, "goal": 160, "what": 160, "impact": 300, "effect": 300,
       "why": 300, "payoff": 300, "lasts": 300, "needs": 120, "title": 200, "publisher": 80, "effort_hours": 40}


def is_date(v, allow_blank=False):
    if allow_blank and v in ("", None):
        return True
    try:
        datetime.strptime(str(v), "%Y-%m-%d")
        return True
    except ValueError:
        return False


def tidy(obj):
    """clean() every string in the notes (no em dashes)."""
    if isinstance(obj, dict):
        return {k: tidy(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [tidy(v) for v in obj]
    return clean(obj) if isinstance(obj, str) else obj


def check(notes, md):
    problems, warnings = [], []
    if not is_date(notes.get("written")):
        problems.append("written must be a date like 2026-12-01")
    elif abs((date.today() - datetime.strptime(notes["written"], "%Y-%m-%d").date()).days) > 2:
        problems.append(f"written is {notes['written']}; use today's date")
    if not notes.get("summary"):
        problems.append("summary is empty")
    ids = set()
    for s in notes.get("sources", []):
        if not isinstance(s.get("id"), int) or s["id"] in ids:
            problems.append(f"source {s.get('id')!r}: id must be a unique whole number")
        ids.add(s.get("id"))
        if not str(s.get("url", "")).startswith("http"):
            problems.append(f"source {s.get('id')}: url must start with http")
        if s.get("tier") not in TIERS:
            problems.append(f"source {s.get('id')}: tier must be one of {sorted(TIERS)}")
        if not is_date(s.get("published"), allow_blank=True):
            problems.append(f"source {s.get('id')}: published must be YYYY-MM-DD or blank")
    used = set()
    for key, n in MAX.items():
        lst = notes.get(key, [])
        if not isinstance(lst, list):
            problems.append(f"{key} must be a list")
            continue
        if len(lst) > n:
            problems.append(f"{key}: {len(lst)} entries (max {n})")
        if key == "sources":
            continue
        for k, e in enumerate(lst, start=1):
            refs = e.get("sources", [])
            if not refs:
                problems.append(f"{key} #{k}: needs at least one source")
            for ref in refs:
                used.add(ref)
                if ref not in ids:
                    problems.append(f"{key} #{k}: source {ref} isn't in sources")
            if key == "events" and not is_date(e.get("date")):
                problems.append(f"events #{k}: date must be YYYY-MM-DD")
            if key == "changes" and not is_date(e.get("date"), allow_blank=True):
                problems.append(f"changes #{k}: date must be YYYY-MM-DD or blank")
            if key == "strategies" and e.get("confidence") not in CONF:
                problems.append(f"strategies #{k}: confidence must be High, Medium or Low")
            if key == "watch_items":
                if not isinstance(e.get("item_id"), int):
                    problems.append(f"watch_items #{k}: item_id must be a whole number (0 if unknown)")
                if e.get("expect") not in EXPECT:
                    problems.append(f"watch_items #{k}: expect must be one of {sorted(EXPECT)}")
                if not is_date(e.get("until"), allow_blank=True):
                    problems.append(f"watch_items #{k}: until must be YYYY-MM-DD or blank")
            for field, limit in LEN.items():
                if len(str(e.get(field, ""))) > limit:
                    problems.append(f"{key} #{k}: {field} is {len(str(e[field]))} characters (max {limit})")
    if len(notes.get("summary", "")) > LEN["summary"]:
        problems.append(f"summary is {len(notes['summary'])} characters (max {LEN['summary']})")
    for s in notes.get("sources", []):
        if s.get("id") not in used:
            warnings.append(f"source {s.get('id')} isn't cited by any note")
        if re.search(r"/news/?$|^https?://[^/]+/?$", str(s.get("url", ""))):
            warnings.append(f"source {s.get('id')} links to a front page or news index, not the article")
    words = len(md.split())
    if not 300 <= words <= 1600:
        problems.append(f"weekly_draft.md is {words} words (aim for 500 to 1,200)")
    for ref in {int(x) for x in re.findall(r"\[(\d+)\]", md)}:
        if ref not in ids:
            problems.append(f"weekly_draft.md cites [{ref}], which isn't in sources")
    for head in ("## This week", "## What changed", "## Coming up", "## Plays for you now"):
        if head not in md:
            problems.append(f"weekly_draft.md is missing the '{head}' section")
    return problems, warnings


def watch_table(notes, inputs_path, data_dir, ah):
    """Today's prices for the watch items: watchlist items from inputs.json, others from the latest snapshot."""
    import report_inputs as ri  # lazy: needs openpyxl only for its own main()
    items = {}
    if inputs_path.exists():
        for i in json.load(open(inputs_path, encoding="utf-8")).get("items", []):
            items[i["id"]] = i
    realm = ri.latest_realm_prices(data_dir, ah)
    rows = []
    for w in notes.get("watch_items", []):
        iid = w.get("item_id") or 0
        it = items.get(iid)
        if it and not it.get("no_data"):
            now, avg = it.get("recent_s"), it.get("avg7_recent_s")
            vs = f"{it['now_vs_7d']:+.0%}" if it.get("now_vs_7d") is not None else ""
            sold = it.get("region_sold_per_day", "")
        elif iid in realm and realm[iid][0]:
            now, avg, vs, sold = realm[iid][0], None, "", ""
        else:
            now, avg, vs, sold = None, None, "", ""
        f = lambda v: "" if not v else f"{v:,.2f}s"  # noqa: E731
        rows.append(f"| {w.get('name', '')} | {w.get('expect', '')} | {w.get('until', '')} | {f(now)} | {f(avg)} | {vs} | {sold} |")
    if not rows:
        return []
    return (["", f"## Watch list prices (your auction house, {datetime.now():%b %d})", "",
             "| Item | Expect | Until | Now | 7-day avg | Now vs 7d | Region sold/day |", "|---|---|---|---|---|---|---|"] + rows)


def main():
    local = bw.load_local()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dir", default=str(Path(local["report_dir_mac"]) / "research") if local.get("report_dir_mac") else "research")
    ap.add_argument("--data-dir", default=str(Path.home() / "wowforever-gold-data"))
    ap.add_argument("--no-gist", action="store_true", help="don't update the gist (testing)")
    args = ap.parse_args()
    d = Path(args.dir)
    try:
        notes = json.load(open(d / "notes_draft.json", encoding="utf-8"))
    except FileNotFoundError:
        sys.exit("Rejected: research/notes_draft.json doesn't exist yet. Write it first.")
    except json.JSONDecodeError as e:
        sys.exit(f"Rejected: notes_draft.json isn't valid JSON ({e}). Fix it and rerun.")
    try:
        md = open(d / "weekly_draft.md", encoding="utf-8").read()
    except FileNotFoundError:
        sys.exit("Rejected: research/weekly_draft.md doesn't exist yet. Write it first.")
    notes, md = tidy(notes), "\n".join(clean(line) if not line.startswith("|") else line for line in md.splitlines())
    problems, warnings = check(notes, md)
    if problems:
        print("Rejected; fix these and rerun:")
        for p in problems:
            print("  -", p)
        sys.exit(1)
    for w in warnings:
        print("note:", w)

    cfg = json.load(open(ROOT / "config.json", encoding="utf-8"))
    src = sorted(notes.get("sources", []), key=lambda s: s["id"])
    tail = watch_table(notes, d.parent / "inputs.json", Path(args.data_dir), cfg["auction_house"])
    tail += ["", "## Sources", ""] + [f"{s['id']}. {s.get('publisher', '')}, {s.get('published') or 'undated'} "
                                      f"({s['tier']}): [{s.get('title') or s['url']}]({s['url']})" for s in src]
    day = notes["written"]
    brief = (f"# WoW Forever weekly research, {datetime.strptime(day, '%Y-%m-%d'):%b %d, %Y}\n\n"
             + md.strip() + "\n" + "\n".join(tail) + "\n")

    def write(path, text):
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = Path(str(path) + ".tmp")
        with open(tmp, "w", encoding="utf-8", newline="") as f:
            f.write(text)
        tmp.replace(path)

    write(d / "notes.json", json.dumps(notes, indent=1, ensure_ascii=False))
    write(d / "archive" / f"notes-{day}.json", json.dumps(notes, indent=1, ensure_ascii=False))
    write(d / "weekly" / f"{day}.md", brief)
    write(d / "weekly.md", brief)
    # move the drafts out of the way, so next week's run writes fresh files (no stale draft to trip over)
    for nm in ("notes_draft.json", "weekly_draft.md"):
        stem, ext = nm.rsplit(".", 1)
        (d / nm).replace(d / "archive" / f"{stem}-{day}.{ext}")
    print(f"published research for {day}: {len(notes.get('events', []))} events, {len(notes.get('strategies', []))} "
          f"strategies, {len(notes.get('watch_items', []))} watch items, {len(src)} sources "
          f"({len(brief.split())} words in the brief)")

    gist = local.get("report_gist_id")
    if gist and not args.no_gist:
        gh = shutil.which("gh") or "/opt/homebrew/bin/gh"
        body = json.dumps({"files": {"weekly.md": {"content": brief}}})
        r = subprocess.run([gh, "api", "-X", "PATCH", f"gists/{gist}", "--input", "-", "--jq", ".updated_at"],
                           input=body, text=True, capture_output=True, timeout=120)
        if r.returncode != 0:
            print(f"NAS copy written, but updating the gist failed: {(r.stderr or r.stdout).strip()}")
            sys.exit(2)
        print(f"updated weekly.md in the report gist ({r.stdout.strip()})")


if __name__ == "__main__":
    main()
