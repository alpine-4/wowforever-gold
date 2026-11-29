#!/usr/bin/env python3
"""WoW Forever auction-house price logger.

TradeSkillMaster publishes the *latest* price snapshot for every WoW Forever
auction house and region as free CSV files (no key, no sign-in):
    https://public-data.tradeskillmaster.com/forever/<region>/realm/<ah>/items.csv
    https://public-data.tradeskillmaster.com/forever/<region>/region/items.csv
Nothing keeps the older snapshots, so this script saves each new one and
builds a long-format history table that the Excel workbook reads.

Commands
    python3 logger/tsm_logger.py fetch   --data-dir DIR   # download, save new snapshots, update history
    python3 logger/tsm_logger.py rebuild --data-dir DIR   # re-derive history from saved raw snapshots
                                                           # (run after editing watchlist.csv)
    python3 logger/tsm_logger.py status  --data-dir DIR   # print what's been collected

Options
    --config PATH       config.json (default: repo root)
    --watchlist PATH    watchlist.csv (default: repo root)
    --raw-realm-dir     override where realm raw snapshots are read from (used to build demo data)
    --raw-region-dir    override where region raw snapshots are read from
    --ah-label TEXT     value written to the `ah` column (default: config auction_house)

Output (in DIR)
    raw/realm/<ah>/<epoch>.csv.gz      every realm snapshot, named by TSM's updatedAt
    raw/region/<region>/<epoch>.csv.gz every region snapshot
    history.csv                        one row per watchlist item per realm snapshot
    status.json                        last run summary

Standard library only; works with the macOS system python3 (3.9+).
Prints `changed=1` or `changed=0` as its last line (also to $GITHUB_OUTPUT).
"""

import argparse
import bisect
import csv
import gzip
import io
import json
import os
import sys
import time
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    sys.exit("Python 3.9+ is required (zoneinfo).")

REPO_ROOT = Path(__file__).resolve().parent.parent
BASE_URL = "https://public-data.tradeskillmaster.com/{game}/{region}"
BASELINE_HALF_WINDOW = timedelta(hours=84)  # centered 7-day window for the price index
IDX_CLIP = (0.5, 2.0)
BLOCK_LABELS = ["12a-3a", "3a-6a", "6a-9a", "9a-12p", "12p-3p", "3p-6p", "6p-9p", "9p-12a"]
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

HISTORY_COLUMNS = [
    "snapshot_local",       # A  local date-time of TSM's scan (config timezone)
    "date_local",           # B
    "weekday_num",          # C  1=Mon .. 7=Sun
    "weekday",              # D
    "block",                # E  0..7 = 3-hour block of the local day
    "block_label",          # F
    "hour_local",           # G
    "item_id",              # H
    "name",                 # I
    "category",             # J
    "recent",               # K  copper; TSM DBRecent (market value of this snapshot only)
    "min_buyout",           # L  copper; lowest buyout in this snapshot
    "market_value",         # M  copper; TSM DBMarket (smoothed)
    "historical",           # N  copper; TSM DBHistorical (long smoothing)
    "baseline",             # O  copper; mean of `recent` over a centered 7-day window
    "idx",                  # P  recent / baseline  (1.00 = normal, 0.90 = 10% cheap)
    "region_market",        # Q  copper; US-region market value (daily)
    "region_avg_sale",      # R  copper; US-region average sale price
    "region_sale_rate",     # S  0..1 share of listings that sell
    "region_sold_per_day",  # T  units/day across the region
    "ah",                   # U  auction house slug
    "snapshot_utc",         # V  ISO timestamp from TSM
]


# --------------------------------------------------------------------------- helpers

def log(msg):
    print(msg, flush=True)


def load_config(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def load_watchlist(path):
    items = {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if not row.get("item_id", "").strip():
                continue
            items[int(row["item_id"])] = (row.get("name", "").strip(), row.get("category", "").strip())
    return items


def http_get(url, attempts=3):
    last = None
    for i in range(attempts):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "wowforever-gold-logger/1.0"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                return resp.read()
        except Exception as e:  # network hiccup: back off and retry
            last = e
            time.sleep(5 * (i + 1))
    raise last


def parse_stamp(s):
    return datetime.strptime(s, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)


def snapshot_epoch(text):
    stamps = [r["updatedAt"] for r in csv.DictReader(io.StringIO(text)) if r.get("updatedAt")]
    if not stamps:
        raise ValueError("file has no updatedAt values (unexpected format or empty)")
    return int(parse_stamp(max(stamps)).timestamp())


def read_gz_csv(path):
    with gzip.open(path, "rt", encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def to_int(v):
    try:
        n = int(float(v))
    except (TypeError, ValueError):
        return None
    return n if n > 0 else None  # TSM writes 0 when nothing is listed


def to_float(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def list_snapshots(folder):
    folder = Path(folder)
    if not folder.exists():
        return []
    out = []
    for p in folder.glob("*.csv.gz"):
        try:
            out.append((int(p.name.split(".")[0]), p))
        except ValueError:
            pass
    return sorted(out)


# --------------------------------------------------------------------------- fetch

def save_if_new(url, folder):
    """Download url; save as <epoch>.csv.gz if that snapshot isn't saved yet."""
    data = http_get(url)
    text = data.decode("utf-8")
    epoch = snapshot_epoch(text)
    target = Path(folder) / f"{epoch}.csv.gz"
    if target.exists():
        return epoch, False
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_suffix(".tmp")
    tmp.write_bytes(gzip.compress(data, mtime=0))
    tmp.replace(target)
    return epoch, True


def prune_raw(folder, keep_days):
    cutoff = time.time() - keep_days * 86400
    removed = 0
    for epoch, path in list_snapshots(folder):
        if epoch < cutoff:
            path.unlink()
            removed += 1
    return removed


# --------------------------------------------------------------------------- history

def region_lookup(region_snaps):
    """Return (epochs, loader) for as-of joins against region snapshots."""
    epochs = [e for e, _ in region_snaps]
    cache = {}

    def get(realm_epoch):
        if not epochs:
            return {}
        i = bisect.bisect_right(epochs, realm_epoch) - 1
        if i < 0:
            i = 0  # no earlier region file yet: use the first one we have
        e, path = region_snaps[i]
        if e not in cache:
            cache.clear()
            cache[e] = {int(r["itemId"]): r for r in read_gz_csv(path) if r.get("itemId")}
        return cache[e]

    return get


def rows_for_snapshot(path, epoch, watch, tz, region_get, ah_label):
    utc = datetime.fromtimestamp(epoch, timezone.utc)
    local = utc.astimezone(tz)
    region = region_get(epoch)
    out = []
    for r in read_gz_csv(path):
        try:
            iid = int(r["itemId"])
        except (KeyError, ValueError):
            continue
        if iid not in watch:
            continue
        name, cat = watch[iid]
        reg = region.get(iid, {})
        out.append({
            "snapshot_local": local.strftime("%Y-%m-%d %H:%M"),
            "date_local": local.strftime("%Y-%m-%d"),
            "weekday_num": local.isoweekday(),
            "weekday": WEEKDAYS[local.isoweekday() - 1],
            "block": local.hour // 3,
            "block_label": BLOCK_LABELS[local.hour // 3],
            "hour_local": local.hour,
            "item_id": iid,
            "name": name or r.get("name", ""),
            "category": cat,
            "recent": to_int(r.get("recent")),
            "min_buyout": to_int(r.get("minBuyout")),
            "market_value": to_int(r.get("marketValue")),
            "historical": to_int(r.get("historical")),
            "region_market": to_int(reg.get("marketValue")),
            "region_avg_sale": to_int(reg.get("avgSalePrice")),
            "region_sale_rate": to_float(reg.get("saleRate")),
            "region_sold_per_day": to_float(reg.get("soldPerDay")),
            "ah": ah_label,
            "snapshot_utc": utc.strftime("%Y-%m-%dT%H:%M:%SZ"),
            "_epoch": epoch,
        })
    return out


def read_history(path):
    rows = []
    if not Path(path).exists():
        return rows
    with open(path, newline="", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            try:
                r["_epoch"] = int(parse_stamp(r["snapshot_utc"]).timestamp())
                r["item_id"] = int(r["item_id"])
            except (KeyError, ValueError):
                continue
            for k in ("recent", "min_buyout", "market_value", "historical",
                      "region_market", "region_avg_sale"):
                r[k] = to_int(r.get(k))
            for k in ("region_sale_rate", "region_sold_per_day"):
                r[k] = to_float(r.get(k))
            rows.append(r)
    return rows


def add_baseline(rows):
    """Centered 7-day mean of `recent` per item, and idx = recent / baseline.

    Detrending matters: a young economy drifts, so raw weekday averages would
    mostly reflect the drift. idx compares each snapshot with its own week.
    """
    by_item = {}
    for r in rows:
        by_item.setdefault(r["item_id"], []).append(r)
    half = int(BASELINE_HALF_WINDOW.total_seconds())
    for item_rows in by_item.values():
        item_rows.sort(key=lambda r: r["_epoch"])
        pts = [(r["_epoch"], r["recent"]) for r in item_rows if r["recent"]]
        ep = [p[0] for p in pts]
        prefix = [0]
        for _, v in pts:
            prefix.append(prefix[-1] + v)
        for r in item_rows:
            lo = bisect.bisect_left(ep, r["_epoch"] - half)
            hi = bisect.bisect_right(ep, r["_epoch"] + half)
            n = hi - lo
            if n >= 2 and r["recent"]:
                base = (prefix[hi] - prefix[lo]) / n
                r["baseline"] = round(base)
                # clipped so one bad scan of a thin item can't swamp weekday averages
                r["idx"] = round(min(IDX_CLIP[1], max(IDX_CLIP[0], r["recent"] / base)), 4) if base else None
            else:
                r["baseline"] = round((prefix[hi] - prefix[lo]) / n) if n else None
                r["idx"] = None


def write_history(rows, path):
    rows.sort(key=lambda r: (r["_epoch"], r["item_id"]))
    tmp = Path(path).with_suffix(".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(HISTORY_COLUMNS)
        for r in rows:
            out = []
            for c in HISTORY_COLUMNS:
                v = r.get(c)
                if v is None:
                    out.append("")
                elif isinstance(v, float):
                    out.append(f"{v:.4f}".rstrip("0").rstrip(".") if v != int(v) else str(int(v)))
                else:
                    out.append(v)
            w.writerow(out)
    tmp.replace(path)


def update_history(data_dir, cfg, watch, realm_dir, region_dir, ah_label, rebuild=False):
    tz = ZoneInfo(cfg["timezone"])
    hist_path = Path(data_dir) / "history.csv"
    existing = read_history(hist_path)
    realm_snaps = list_snapshots(realm_dir)
    region_get = region_lookup(list_snapshots(region_dir))

    raw_epochs = {e for e, _ in realm_snaps}
    if rebuild:
        # keep only rows whose raw snapshot is gone (older than raw retention)
        kept = [r for r in existing if r["_epoch"] not in raw_epochs and r["item_id"] in watch]
        todo = realm_snaps
    else:
        have = {r["_epoch"] for r in existing}
        kept = existing
        todo = [(e, p) for e, p in realm_snaps if e not in have]

    new_rows = []
    for epoch, path in todo:
        new_rows.extend(rows_for_snapshot(path, epoch, watch, tz, region_get, ah_label))

    rows = kept + new_rows
    cutoff = time.time() - cfg.get("history_keep_days", 365) * 86400
    rows = [r for r in rows if r["_epoch"] >= cutoff]
    if not new_rows and not rebuild:
        return 0, len(rows)
    add_baseline(rows)
    write_history(rows, hist_path)
    return len(todo), len(rows)


# --------------------------------------------------------------------------- commands

def cmd_fetch(args, cfg, watch):
    data_dir = Path(args.data_dir)
    base = BASE_URL.format(game=cfg["game"], region=cfg["region"])
    realm_dir = data_dir / "raw" / "realm" / cfg["auction_house"]
    region_dir = data_dir / "raw" / "region" / cfg["region"]
    changed = False
    errors = []
    for label, url, folder in (
        ("region", f"{base}/region/items.csv", region_dir),   # region first, so the realm row can join it
        ("realm", f"{base}/realm/{cfg['auction_house']}/items.csv", realm_dir),
    ):
        try:
            epoch, new = save_if_new(url, folder)
            stamp = datetime.fromtimestamp(epoch, timezone.utc).strftime("%Y-%m-%d %H:%MZ")
            log(f"{label}: snapshot {stamp} {'SAVED (new)' if new else 'already saved'}")
            changed |= new
        except Exception as e:
            errors.append(f"{label}: {type(e).__name__}: {e}")
            log(errors[-1])
    for folder in (realm_dir, region_dir):
        n = prune_raw(folder, cfg.get("raw_keep_days", 45))
        if n:
            log(f"pruned {n} old raw files in {folder}")
            changed = True
    added, total = update_history(data_dir, cfg, watch, realm_dir, region_dir,
                                  args.ah_label or cfg["auction_house"])
    if added:
        log(f"history: +{added} snapshot(s), {total} rows")
        changed = True
    write_status(data_dir, cfg, realm_dir, region_dir, errors)
    return changed, errors


def cmd_rebuild(args, cfg, watch):
    data_dir = Path(args.data_dir)
    realm_dir = Path(args.raw_realm_dir) if args.raw_realm_dir else data_dir / "raw" / "realm" / cfg["auction_house"]
    region_dir = Path(args.raw_region_dir) if args.raw_region_dir else data_dir / "raw" / "region" / cfg["region"]
    data_dir.mkdir(parents=True, exist_ok=True)
    n, total = update_history(data_dir, cfg, watch, realm_dir, region_dir,
                              args.ah_label or cfg["auction_house"], rebuild=True)
    log(f"rebuilt history from {n} realm snapshot(s): {total} rows")
    write_status(data_dir, cfg, realm_dir, region_dir, [])
    return True, []


def write_status(data_dir, cfg, realm_dir, region_dir, errors):
    realm = list_snapshots(realm_dir)
    region = list_snapshots(region_dir)
    fmt = lambda e: datetime.fromtimestamp(e, timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    gaps = [round((b - a) / 3600, 1) for (a, _), (b, _) in zip(realm, realm[1:])]
    status = {
        "checked_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "auction_house": cfg["auction_house"],
        "region": cfg["region"],
        "realm_snapshots": len(realm),
        "region_snapshots": len(region),
        "latest_realm_snapshot_utc": fmt(realm[-1][0]) if realm else None,
        "latest_region_snapshot_utc": fmt(region[-1][0]) if region else None,
        "median_hours_between_realm_snapshots": sorted(gaps)[len(gaps) // 2] if gaps else None,
        "errors": errors,
    }
    with open(Path(data_dir) / "status.json", "w", encoding="utf-8") as f:
        json.dump(status, f, indent=2)


def cmd_status(args, cfg, watch):
    p = Path(args.data_dir) / "status.json"
    print(p.read_text() if p.exists() else "no status.json yet - run `fetch` first")
    return False, []


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", choices=["fetch", "rebuild", "status"])
    ap.add_argument("--data-dir", required=True)
    ap.add_argument("--config", default=str(REPO_ROOT / "config.json"))
    ap.add_argument("--watchlist", default=str(REPO_ROOT / "watchlist.csv"))
    ap.add_argument("--raw-realm-dir")
    ap.add_argument("--raw-region-dir")
    ap.add_argument("--ah-label")
    args = ap.parse_args()

    cfg = load_config(args.config)
    watch = load_watchlist(args.watchlist)
    Path(args.data_dir).mkdir(parents=True, exist_ok=True)
    fn = {"fetch": cmd_fetch, "rebuild": cmd_rebuild, "status": cmd_status}[args.command]
    changed, errors = fn(args, cfg, watch)

    flag = f"changed={1 if changed else 0}"
    print(flag)
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as out:
            out.write(flag + "\n")
    # exit 2 only if every download failed, so schedulers can surface it
    sys.exit(2 if errors and len(errors) >= 2 else 0)


if __name__ == "__main__":
    main()
