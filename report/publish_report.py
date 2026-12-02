#!/usr/bin/env python3
"""Validate the AI's report draft and publish it for the workbook.

Reads draft.json (written by the report writer, format in report/REPORT_SPEC.md) plus inputs.json
(for the timestamps), then writes, next to them in the NAS report folder:
    report.csv              the report as a table (Game Plan tab)
    report.md               the same report, readable on any device
    archive/YYYY-MM-DD.md   one copy per day
and copies report.csv to the secret gist in config.local.json (report_gist_id), which is what the
workbook's AIReport query loads, so it works in Excel for Windows and Mac.

    /usr/bin/python3 report/publish_report.py                # paths from config.local.json
    /usr/bin/python3 report/publish_report.py --dir DIR

Exits 1 with a list of problems if the draft breaks the spec (or is older than today's inputs.json,
i.e. it wasn't rewritten after report_inputs.py ran); fix the draft and rerun.
"""

import argparse
import csv
import io
import json
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "workbook"))
import build_workbook as bw  # noqa: E402

SECTIONS = ["Summary", "Market news", "Buy", "Sell", "Craft", "Disenchant", "Farm", "Skill-ups", "Watch out"]
CONFIDENCE = {"High", "Medium", "Low"}
MAX_ROWS = 40  # the Game Plan tab shows 40 rows
LIMITS = {"headline": 90, "detail": 230, "sells": 40}


def clean(text):
    """Stephen prefers no em dashes: turn them (and spaced en dashes) into commas or hyphens."""
    t = str(text or "").strip()
    t = t.replace(" — ", ", ").replace("—", "-").replace(" – ", ", ").replace("–", "-")
    return " ".join(t.split())


def main():
    local = bw.load_local()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dir", default=local.get("report_dir_mac", "."))
    ap.add_argument("--no-gist", action="store_true", help="don't update the report gist (testing)")
    args = ap.parse_args()
    d = Path(args.dir)
    if not (d / "draft.json").exists():
        sys.exit("Draft rejected: there is no draft.json yet. Write today's draft first (report_inputs.py moves "
                 "yesterday's to draft.prev.json).")
    if (d / "draft.json").stat().st_mtime < (d / "inputs.json").stat().st_mtime:
        sys.exit("Draft rejected: draft.json is older than inputs.json, so it isn't today's draft. Write it again, "
                 "then rerun this script.")
    draft = json.load(open(d / "draft.json", encoding="utf-8"))
    inputs = json.load(open(d / "inputs.json", encoding="utf-8"))
    rows = draft.get("rows", draft if isinstance(draft, list) else [])

    problems = []
    if not rows:
        problems.append("draft has no rows")
    if len(rows) > MAX_ROWS:
        problems.append(f"{len(rows)} rows; the Game Plan shows at most {MAX_ROWS}")
    for i, r in enumerate(rows, start=1):
        sec = clean(r.get("section"))
        if sec not in SECTIONS:
            problems.append(f"row {i}: section {sec!r} is not one of {SECTIONS}")
        for k in ("headline", "detail"):
            if not clean(r.get(k)):
                problems.append(f"row {i}: {k} is empty")
        for k, n in LIMITS.items():
            if len(clean(r.get(k))) > n:
                problems.append(f"row {i}: {k} is {len(clean(r.get(k)))} characters (max {n})")
        conf = clean(r.get("confidence"))
        if conf and conf not in CONFIDENCE:
            problems.append(f"row {i}: confidence {conf!r} is not High, Medium or Low")
        v = r.get("profit_per_day_s")
        if v not in (None, "") and not isinstance(v, (int, float)):
            problems.append(f"row {i}: profit_per_day_s must be a number of silver or null, got {v!r}")
    if rows and clean(rows[0].get("section")) != "Summary":
        problems.append("the first row must be a Summary row")
    if problems:
        print("Draft rejected; fix draft.json and rerun:")
        for p in problems:
            print("  -", p)
        sys.exit(1)

    # stable sort into section order, then number within each section
    order = {s: k for k, s in enumerate(SECTIONS)}
    rows = sorted(rows, key=lambda r: order[clean(r["section"])])
    # CSV: ISO time ("2026-12-02 04:01"), so the workbook can tell when the report is out of date
    gen_csv = inputs.get("generated_iso") or inputs.get("generated_local", "")
    gen, thru = inputs.get("generated_local", ""), inputs.get("data_through_local", "")
    out_rows, counts = [], {}
    for r in rows:
        sec = clean(r["section"])
        counts[sec] = counts.get(sec, 0) + 1
        v = r.get("profit_per_day_s")
        out_rows.append([gen_csv, thru, sec, counts[sec], clean(r["headline"]), clean(r["detail"]),
                         "" if v in (None, "") else round(float(v), 2), clean(r.get("sells")), clean(r.get("confidence"))])

    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\r\n")
    w.writerow(bw.REPORT_COLUMNS)
    w.writerows(out_rows)
    md = [f"# WoW Forever market report", "", f"Written {gen}, from prices through {thru}.", ""]
    for sec in SECTIONS:
        sec_rows = [r for r in out_rows if r[2] == sec]
        if not sec_rows:
            continue
        md += [f"## {sec}", ""]
        for r in sec_rows:
            extra = "; ".join(x for x in (f"~{r[6]:,.2f}s/day" if r[6] != "" else "", r[7], f"confidence {r[8]}" if r[8] else "") if x)
            md.append(f"{r[3]}. **{r[4]}** {r[5]}" + (f" ({extra})" if extra else ""))
        md.append("")

    def write(path, text, encoding="utf-8"):
        tmp = Path(str(path) + ".tmp")
        with open(tmp, "w", encoding=encoding, newline="") as f:  # Python 3.9: no write_text(newline=)
            f.write(text)
        tmp.replace(path)

    write(d / "report.csv", buf.getvalue())  # no BOM: Power Query reads it as UTF-8 (65001)
    write(d / "report.md", "\n".join(md))
    (d / "archive").mkdir(exist_ok=True)
    write(d / "archive" / f"{datetime.now():%Y-%m-%d}.md", "\n".join(md))
    print(f"published {len(out_rows)} rows to {d / 'report.csv'} (and report.md, archive/{datetime.now():%Y-%m-%d}.md)")

    gist = local.get("report_gist_id")
    if gist and not args.no_gist:
        gh = shutil.which("gh") or "/opt/homebrew/bin/gh"
        body = json.dumps({"files": {"report.csv": {"content": buf.getvalue()}}})
        r = subprocess.run([gh, "api", "-X", "PATCH", f"gists/{gist}", "--input", "-", "--jq", ".updated_at"],
                           input=body, text=True, capture_output=True, timeout=120)
        if r.returncode != 0:
            print(f"NAS copy written, but updating the report gist failed, so the workbook will keep showing the "
                  f"previous report: {(r.stderr or r.stdout).strip()}")
            sys.exit(2)
        print(f"updated the report gist ({r.stdout.strip()}); the workbook loads it on Refresh All")


if __name__ == "__main__":
    main()
