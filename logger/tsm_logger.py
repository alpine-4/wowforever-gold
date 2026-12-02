#!/usr/bin/env python3
"""WoW Forever auction-house price logger.

TradeSkillMaster publishes the *latest* price snapshot for every WoW Forever
auction house and region as free CSV files (no key, no sign-in):
    https://public-data.tradeskillmaster.com/forever/<region>/realm/<ah>/items.csv
    https://public-data.tradeskillmaster.com/forever/<region>/region/items.csv
Nothing keeps the older snapshots, so this script saves each new one and
builds a long-format history table that the Excel workbook reads.

Nothing is ever deleted. The data dir keeps every snapshot and every history row; only the files
published to GitHub (and loaded by Excel) are rolling windows, so they stay small.

Commands
    python3 logger/tsm_logger.py fetch   --data-dir DIR   # download, save new snapshots, update history
    python3 logger/tsm_logger.py rebuild --data-dir DIR   # re-derive history from every saved raw snapshot
                                                           # (run after editing watchlist.csv)
    python3 logger/tsm_logger.py backup  --data-dir DIR   # copy the archive to the NAS (at most once a day)
    python3 logger/tsm_logger.py status  --data-dir DIR   # print what's been collected

Options
    --config PATH       config.json (default: repo root)
    --watchlist PATH    watchlist.csv (default: repo root)
    --raw-realm-dir     override where realm raw snapshots are read from (used to build demo data)
    --raw-region-dir    override where region raw snapshots are read from
    --ah-label TEXT     value written to the `ah` column (default: config auction_house)
    --to PATH           backup destination (default: backup_dir_mac in config.local.json,
                        else <live_dir_mac>/data-archive)
    --force             backup now even if one ran in the last 20 hours

Output (in DIR)
    Published to GitHub (rolling windows):
    raw/realm/<ah>/<epoch>.csv.gz      realm snapshots of the last raw_keep_days (45), named by TSM's updatedAt
    raw/region/<region>/<epoch>.csv.gz region snapshots of the last raw_keep_days
    history.csv                        one row per watchlist item per realm snapshot, last
                                       history_window_days (90) local days
    daily.csv                          one row per watchlist item per day, ALL history (small: ~4 MB a year)
    market.csv                         market-wide gauges per realm snapshot (every item, not just the
                                       watchlist): price index and breadth, overall and per watchlist category
    movers.csv                         biggest risers and fallers across every traded item, latest snapshot
    status.json                        last run summary
    Kept locally only (gitignored in DIR, copied to the NAS by `backup`):
    raw_archive/<kind>/<name>/<year>/  snapshots older than raw_keep_days (moved, never deleted)
    history_archive/<YYYY-MM>.csv.gz   history rows older than the window, one file per month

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
import shutil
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

# daily.csv: one row per watchlist item per local day, for all history (the workbook's long-term view).
# Prices in copper; month = YYYYMM as a number (locale-proof for Excel lookups).
DAILY_COLUMNS = ["date_local", "month", "item_id", "name", "category", "snapshots", "avg_recent",
                 "low_recent", "high_recent", "avg_market_value", "region_avg_sale", "region_sold_per_day"]

# Market-wide gauges (market.csv, movers.csv). Unlike history.csv's centered mean, these compare each
# snapshot with the MEDIAN `recent` of the previous 7 days (robust to one-off absurd listings), so a
# published row never changes.
MARKET_COLUMNS = ["snapshot_local", "date_local", "group", "items", "median_idx", "weighted_idx",
                  "share_up", "share_down", "snapshot_utc"]
MOVERS_COLUMNS = ["key", "direction", "rank", "item_id", "name", "category", "watched", "recent", "baseline",
                  "change_vs_7d", "change_vs_day_ago", "region_sold_per_day", "region_sale_rate",
                  "market_value", "snapshot_local"]
MARKET_ALL = "All traded items"
MARKET_WINDOW = timedelta(days=7)
MARKET_MIN_PRIOR = 3      # earlier snapshots an item needs inside the window
MARKET_MIN_SOLD = 5.0     # region units sold per day for an item to count as "traded"
MARKET_MIN_COPPER = 10    # ignore items worth under 10 copper (noise)
MARKET_UP, MARKET_DOWN = 1.05, 0.95
MOVERS_N = 25
MOVERS_MIN_COPPER = 100   # movers: items normally worth 1s+
MOVERS_MIN_SOLD = 25.0    # movers: 25+ sold per day in the region (mostly stackable goods, not single gear)
MOVERS_SANITY = 3.0       # movers: skip a price more than 3x away from the US-region market value
                          # (one absurd listing, e.g. Flash Powder "selling" for 5,000g)

# The archives stay on this machine (and the NAS backup), never on GitHub.
GITIGNORE_LINES = ["*.tmp", "raw_archive/", "history_archive/", ".backup_state.json"]
BACKUP_EVERY = 20 * 3600       # at most one backup per 20 hours...
BACKUP_RETRY = 3600            # ...and one try per hour while the NAS is unreachable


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


def list_snapshots(folder, recursive=False):
    folder = Path(folder)
    if not folder.exists():
        return []
    out = []
    for p in folder.glob("**/*.csv.gz" if recursive else "*.csv.gz"):
        try:
            out.append((int(p.name.split(".")[0]), p))
        except ValueError:
            pass
    return sorted(out)


def all_snapshots(live_dir, archive_dir):
    """Every saved snapshot: the recent ones in raw/, older ones moved to raw_archive/<year>/."""
    merged = dict(list_snapshots(archive_dir, recursive=True))
    merged.update(dict(list_snapshots(live_dir)))
    return sorted(merged.items())


def raw_dirs(data_dir, cfg):
    """(realm raw, realm archive, region raw, region archive) folders in the data dir."""
    d = Path(data_dir)
    ah, region = cfg["auction_house"], cfg["region"]
    return (d / "raw" / "realm" / ah, d / "raw_archive" / "realm" / ah,
            d / "raw" / "region" / region, d / "raw_archive" / "region" / region)


def ensure_gitignore(data_dir):
    """The data dir is the `data` branch's git repo: keep the archives out of it (and off GitHub)."""
    p = Path(data_dir) / ".gitignore"
    have = p.read_text(encoding="utf-8").splitlines() if p.exists() else []
    missing = [line for line in GITIGNORE_LINES if line not in have]
    if missing:
        p.write_text("\n".join([h for h in have if h] + missing) + "\n", encoding="utf-8")


def window_start(cfg, tz):
    """First local date kept in history.csv; older rows live in history_archive/."""
    days = int(cfg.get("history_window_days", 90))
    return (datetime.now(tz).date() - timedelta(days=days)).strftime("%Y-%m-%d")


def load_local():
    p = REPO_ROOT / "config.local.json"
    return json.load(open(p, encoding="utf-8")) if p.exists() else {}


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


def archive_raw(folder, archive_folder, keep_days):
    """Move snapshots older than keep_days from raw/ (published) to raw_archive/<year>/ (kept, never deleted)."""
    cutoff = time.time() - keep_days * 86400
    moved = 0
    for epoch, path in list_snapshots(folder):
        if epoch < cutoff:
            target = Path(archive_folder) / datetime.fromtimestamp(epoch, timezone.utc).strftime("%Y") / path.name
            target.parent.mkdir(parents=True, exist_ok=True)
            os.replace(path, target)
            moved += 1
    return moved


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


def _open_text(path, mode):
    if str(path).endswith(".gz"):
        return gzip.open(path, mode + "t", encoding="utf-8", newline="")
    return open(path, mode, newline="", encoding="utf-8")


def read_history(path):
    rows = []
    if not Path(path).exists():
        return rows
    with _open_text(path, "r") as f:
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


def read_archive(data_dir):
    rows = []
    for p in sorted((Path(data_dir) / "history_archive").glob("*.csv.gz")):
        rows.extend(read_history(p))
    return rows


def add_baseline(rows, freeze_before=None):
    """Centered 7-day mean of `recent` per item, and idx = recent / baseline.

    Detrending matters: a young economy drifts, so raw weekday averages would
    mostly reflect the drift. idx compares each snapshot with its own week.
    Rows older than freeze_before that already have a baseline keep it: their 7-day window
    reaches back into rows already moved to history_archive/, so recomputing would cut it short.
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
            if freeze_before and r["_epoch"] < freeze_before and r.get("baseline") not in (None, ""):
                continue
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
    """history.csv, or a history_archive/<month>.csv.gz (same columns)."""
    rows.sort(key=lambda r: (r["_epoch"], r["item_id"]))
    path = Path(path)
    tmp = path.with_name(path.name + ".tmp")
    with _open_text(tmp if not str(path).endswith(".gz") else str(tmp) + ".gz", "w") as f:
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
    os.replace(str(tmp) + ".gz" if str(path).endswith(".gz") else tmp, path)


def write_archive(data_dir, rows, replace=False):
    """Put rows into history_archive/<YYYY-MM>.csv.gz by local month (merged with what's there,
    unless replace=True, which rewrites those months from these rows: used by rebuild)."""
    adir = Path(data_dir) / "history_archive"
    adir.mkdir(parents=True, exist_ok=True)
    by_month = {}
    for r in rows:
        by_month.setdefault(r["date_local"][:7], []).append(r)
    for month, mrows in sorted(by_month.items()):
        path = adir / f"{month}.csv.gz"
        merged = {} if replace else {(r["_epoch"], r["item_id"]): r for r in read_history(path)}
        for r in mrows:
            merged[(r["_epoch"], r["item_id"])] = r
        write_history(list(merged.values()), path)
    return len(by_month)


def daily_rows(rows):
    groups = {}
    for r in rows:
        groups.setdefault((r["date_local"], r["item_id"]), []).append(r)
    avg = lambda v: sum(v) / len(v)  # noqa: E731
    out = []
    for (day, iid), g in sorted(groups.items()):
        g.sort(key=lambda r: r["_epoch"])
        rec = [r["recent"] for r in g if r["recent"]]
        mv = [r["market_value"] for r in g if r["market_value"]]
        ras = [r["region_avg_sale"] for r in g if r["region_avg_sale"]]
        spd = [r["region_sold_per_day"] for r in g if r["region_sold_per_day"] is not None]
        out.append({"date_local": day, "month": int(day[:4] + day[5:7]), "item_id": iid,
                    "name": g[-1]["name"], "category": g[-1]["category"], "snapshots": len(g),
                    "avg_recent": round(avg(rec)) if rec else "", "low_recent": min(rec) if rec else "",
                    "high_recent": max(rec) if rec else "", "avg_market_value": round(avg(mv)) if mv else "",
                    "region_avg_sale": round(avg(ras)) if ras else "",
                    "region_sold_per_day": round(avg(spd), 1) if spd else ""})
    return out


def update_daily(data_dir, recent_rows, full=False):
    """daily.csv for all history. Days still in history.csv are recomputed from it; older days are final
    (kept from the previous daily.csv, or computed from history_archive/ when full=True)."""
    path = Path(data_dir) / "daily.csv"
    first = min((r["date_local"] for r in recent_rows), default="9999-99-99")
    if full or not path.exists():
        rows = daily_rows(read_archive(data_dir) + recent_rows)
    else:
        with open(path, newline="", encoding="utf-8") as f:
            rows = [r for r in csv.DictReader(f) if r["date_local"] < first] + daily_rows(recent_rows)
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=DAILY_COLUMNS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    tmp.replace(path)
    return len(rows)


def update_history(data_dir, cfg, watch, realm_snaps, region_snaps, ah_label, rebuild=False):
    """Returns (snapshots processed, rows in history.csv, rows moved to history_archive/).

    fetch: add rows for new snapshots in raw/, then move rows older than the window to the archive.
    rebuild: re-derive every row from every saved snapshot (raw/ + raw_archive/), so a new watchlist item
    gets its whole history; history.csv gets the window, history_archive/ the rest."""
    tz = ZoneInfo(cfg["timezone"])
    data_dir = Path(data_dir)
    hist_path = data_dir / "history.csv"
    region_get = region_lookup(region_snaps)
    start = window_start(cfg, tz)
    start_epoch = datetime.strptime(start, "%Y-%m-%d").replace(tzinfo=tz).timestamp()

    if rebuild:
        rows = []
        for epoch, path in realm_snaps:
            rows.extend(rows_for_snapshot(path, epoch, watch, tz, region_get, ah_label))
        # rows whose raw snapshot isn't saved (e.g. from before raw snapshots were archived) are kept
        raw_epochs = {e for e, _ in realm_snaps}
        kept = [r for r in read_archive(data_dir) + read_history(hist_path)
                if r["_epoch"] not in raw_epochs and r["item_id"] in watch]
        rows = kept + rows
        add_baseline(rows)
        recent = [r for r in rows if r["date_local"] >= start]
        old = [r for r in rows if r["date_local"] < start]
        # history_archive/ becomes exactly the rebuilt rows older than the window, plus any archived row this
        # rebuild couldn't re-derive (e.g. an item since dropped from the watchlist): no row is ever lost, and no
        # row sits in both history.csv and the archive (which happens if the window was made longer).
        rebuilt = {(r["_epoch"], r["item_id"]) for r in rows}
        months = {}
        for r in old:
            months.setdefault(r["date_local"][:7], []).append(r)
        adir = data_dir / "history_archive"
        for p in sorted(adir.glob("*.csv.gz")):
            extra = [r for r in read_history(p) if (r["_epoch"], r["item_id"]) not in rebuilt]
            if extra:
                months.setdefault(p.name[:7], []).extend(extra)
            elif p.name[:7] not in months:
                p.unlink()  # every row in it is back in history.csv: the file is a duplicate
        if months:
            adir.mkdir(parents=True, exist_ok=True)
        for month, mrows in months.items():
            write_history(mrows, adir / f"{month}.csv.gz")
        write_history(recent, hist_path)
        update_daily(data_dir, recent, full=True)
        return len(realm_snaps), len(recent), len(old)

    existing = read_history(hist_path)
    have = {r["_epoch"] for r in existing}
    todo = [(e, p) for e, p in realm_snaps if e not in have and e >= start_epoch]
    new_rows = []
    for epoch, path in todo:
        new_rows.extend(rows_for_snapshot(path, epoch, watch, tz, region_get, ah_label))
    rows = existing + new_rows
    aging = [r for r in rows if r["date_local"] < start]
    if not new_rows and not aging:
        if not (data_dir / "daily.csv").exists():
            update_daily(data_dir, rows, full=True)
        return 0, len(rows), 0
    add_baseline(rows, freeze_before=start_epoch + BASELINE_HALF_WINDOW.total_seconds() + 3600)
    recent = [r for r in rows if r["date_local"] >= start]
    if aging:
        write_archive(data_dir, aging)  # archive first: if we stop halfway, the rows are in both, not lost
    write_history(recent, hist_path)
    update_daily(data_dir, recent)
    return len(todo), len(recent), len(aging)


# --------------------------------------------------------------------------- market-wide gauges

def realm_prices(path):
    """{item_id: (recent, name, market_value)} for every item in one realm snapshot."""
    out = {}
    for r in read_gz_csv(path):
        try:
            iid = int(r["itemId"])
        except (KeyError, ValueError):
            continue
        out[iid] = (to_int(r.get("recent")), r.get("name", ""), to_int(r.get("marketValue")))
    return out


def _median(vals):
    s = sorted(vals)
    n = len(s)
    return (s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2) if n else None


def _gauge(pairs):
    """pairs: [(recent, baseline, units_per_day)] -> (n, median_idx, weighted_idx, share_up, share_down)."""
    idx = [min(IDX_CLIP[1], max(IDX_CLIP[0], rec / base)) for rec, base, _ in pairs]
    w_base = sum(base * w for _, base, w in pairs)
    w_now = sum(min(2 * base, max(0.5 * base, rec)) * w for rec, base, w in pairs)
    return (len(idx), _median(idx), (w_now / w_base) if w_base else None,
            sum(1 for v in idx if v >= MARKET_UP) / len(idx), sum(1 for v in idx if v <= MARKET_DOWN) / len(idx))


def update_market(data_dir, cfg, watch, snaps, region_snaps, rebuild=False):
    """Append market.csv rows for realm snapshots that don't have them yet, and rewrite movers.csv
    for the latest snapshot. Every item in the realm file counts, not just the watchlist:
      - "All traded items": items the US region sells at least MARKET_MIN_SOLD of per day;
      - one group per watchlist category (those items only, however fast they sell).
    idx = recent / median(recent over the previous 7 days), clipped to 0.5-2.0. weighted_idx weights each
    item by units sold per day x its baseline price, so it tracks where the gold actually moves.
    market.csv keeps all history (about 3 MB a year)."""
    tz = ZoneInfo(cfg["timezone"])
    data_dir = Path(data_dir)
    m_path, mv_path = data_dir / "market.csv", data_dir / "movers.csv"
    if not snaps:
        return 0
    region_get = region_lookup(region_snaps)
    existing = []
    if m_path.exists() and not rebuild:
        with open(m_path, newline="", encoding="utf-8") as f:
            existing = list(csv.DictReader(f))
    done = {int(parse_stamp(r["snapshot_utc"]).timestamp()) for r in existing}
    todo = [e for e, _ in snaps if e not in done]
    if not todo and mv_path.exists():
        return 0
    latest = snaps[-1][0]
    need_from = min(todo + [latest]) - int(MARKET_WINDOW.total_seconds())
    window = []  # [(epoch, {iid: recent})] of earlier snapshots, oldest first
    cats = {}
    for iid, (_, cat) in watch.items():
        cats.setdefault(cat or "Other", set()).add(iid)
    new_rows, movers = [], []
    for epoch, path in snaps:
        if epoch < need_from:
            continue
        prices = realm_prices(path)
        window = [(e, p) for e, p in window if e >= epoch - int(MARKET_WINDOW.total_seconds())]
        if epoch in todo or epoch == latest:
            region = region_get(epoch)
            prior = {}
            for _, p in window:
                for iid, rec in p.items():
                    prior.setdefault(iid, []).append(rec)
            stats = {}  # iid -> (recent, baseline, sold_per_day)
            for iid, (rec, _, _) in prices.items():
                vals = prior.get(iid)
                if not rec or not vals or len(vals) < MARKET_MIN_PRIOR:
                    continue
                base = _median(vals)
                if base < MARKET_MIN_COPPER:
                    continue
                stats[iid] = (rec, base, to_float(region.get(iid, {}).get("soldPerDay")) or 0.0)
            utc = datetime.fromtimestamp(epoch, timezone.utc)
            local = utc.astimezone(tz)
            if epoch in todo:
                groups = [(MARKET_ALL, [v for v in stats.values() if v[2] >= MARKET_MIN_SOLD])]
                groups += [(c, [stats[i] for i in sorted(ids) if i in stats]) for c, ids in sorted(cats.items())]
                for g, pairs in groups:
                    row = {"snapshot_local": local.strftime("%Y-%m-%d %H:%M"), "date_local": local.strftime("%Y-%m-%d"),
                           "group": g, "items": 0, "snapshot_utc": utc.strftime("%Y-%m-%dT%H:%M:%SZ")}
                    if pairs:
                        n, med, wtd, up, down = _gauge(pairs)
                        row.update(items=n, median_idx=round(med, 4), weighted_idx=round(wtd, 4) if wtd else "",
                                   share_up=round(up, 4), share_down=round(down, 4))
                    elif g != MARKET_ALL:
                        continue
                    # the "All" row is written even when empty (too little history yet), so every
                    # processed snapshot leaves a row and is never recomputed or republished
                    new_rows.append(row)
            if epoch == latest:
                day_ago = [p for e, p in window if e <= epoch - 20 * 3600]
                day_ago = day_ago[-1] if day_ago else {}
                cand = []
                for iid, (rec, base, spd) in stats.items():
                    reg = region.get(iid, {})
                    rm = to_int(reg.get("marketValue"))
                    if spd < MOVERS_MIN_SOLD or base < MOVERS_MIN_COPPER or not rm \
                            or not rm / MOVERS_SANITY <= rec <= rm * MOVERS_SANITY \
                            or not rm / MOVERS_SANITY <= base <= rm * MOVERS_SANITY:
                        continue
                    prev = day_ago.get(iid)
                    cand.append({"item_id": iid, "name": prices[iid][1], "category": watch.get(iid, ("", ""))[1],
                                 "watched": "Y" if iid in watch else "", "recent": rec, "baseline": round(base),
                                 "change_vs_7d": round(rec / base - 1, 4),
                                 "change_vs_day_ago": round(rec / prev - 1, 4) if prev else "",
                                 "region_sold_per_day": round(spd, 1),
                                 "region_sale_rate": to_float(reg.get("saleRate")) if reg.get("saleRate") else "",
                                 "market_value": prices[iid][2] or "", "snapshot_local": local.strftime("%Y-%m-%d %H:%M")})
                cand.sort(key=lambda c: c["change_vs_7d"])
                ups = [c for c in cand[::-1] if c["change_vs_7d"] > 0][:MOVERS_N]
                downs = [c for c in cand if c["change_vs_7d"] < 0][:MOVERS_N]
                for direction, lst in (("up", ups), ("down", downs)):
                    for k, c in enumerate(lst, start=1):
                        movers.append(dict(c, key=f"{direction}-{k}", direction=direction, rank=k))
        window.append((epoch, {i: v[0] for i, v in prices.items() if v[0]}))

    rows = existing + new_rows
    if cfg.get("market_keep_days"):
        cutoff = time.time() - cfg["market_keep_days"] * 86400
        rows = [r for r in rows if int(parse_stamp(r["snapshot_utc"]).timestamp()) >= cutoff]
    rows.sort(key=lambda r: (r["snapshot_utc"], r["group"] != MARKET_ALL, r["group"]))
    for path, cols, data in ((m_path, MARKET_COLUMNS, rows), (mv_path, MOVERS_COLUMNS, movers)):
        tmp = path.with_suffix(".tmp")
        with open(tmp, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
            w.writeheader()
            w.writerows(data)
        tmp.replace(path)
    return len(todo)


# --------------------------------------------------------------------------- commands

def cmd_fetch(args, cfg, watch):
    data_dir = Path(args.data_dir)
    ensure_gitignore(data_dir)
    base = BASE_URL.format(game=cfg["game"], region=cfg["region"])
    realm_dir, realm_arch, region_dir, region_arch = raw_dirs(data_dir, cfg)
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
    keep = cfg.get("raw_keep_days", 45)
    for folder, arch in ((realm_dir, realm_arch), (region_dir, region_arch)):
        n = archive_raw(folder, arch, keep)
        if n:
            log(f"moved {n} raw file(s) older than {keep} days to {arch}")
            changed = True
    added, total, aged = update_history(data_dir, cfg, watch, list_snapshots(realm_dir), list_snapshots(region_dir),
                                        args.ah_label or cfg["auction_house"])
    if added:
        log(f"history: +{added} snapshot(s), {total} rows")
        changed = True
    if aged:
        log(f"history: moved {aged} rows older than {cfg.get('history_window_days', 90)} days to history_archive/")
        changed = True
    try:  # market gauges are extra: never let them break the price history
        n = update_market(data_dir, cfg, watch, list_snapshots(realm_dir), list_snapshots(region_dir))
        if n:
            log(f"market: +{n} snapshot(s)")
            changed = True
    except Exception as e:
        log(f"market gauges skipped: {type(e).__name__}: {e}")
    write_status(data_dir, cfg, errors)
    return changed, errors


def cmd_rebuild(args, cfg, watch):
    data_dir = Path(args.data_dir)
    data_dir.mkdir(parents=True, exist_ok=True)
    ensure_gitignore(data_dir)
    realm_dir, realm_arch, region_dir, region_arch = raw_dirs(data_dir, cfg)
    realm = list_snapshots(args.raw_realm_dir) if args.raw_realm_dir else all_snapshots(realm_dir, realm_arch)
    region = list_snapshots(args.raw_region_dir) if args.raw_region_dir else all_snapshots(region_dir, region_arch)
    n, total, archived = update_history(data_dir, cfg, watch, realm, region,
                                        args.ah_label or cfg["auction_house"], rebuild=True)
    log(f"rebuilt history from {n} realm snapshot(s): {total} rows in history.csv, {archived} in history_archive/")
    m = update_market(data_dir, cfg, watch, realm, region, rebuild=True)
    log(f"rebuilt market gauges for {m} realm snapshot(s)")
    write_status(data_dir, cfg, [])
    return True, []


def _copy_if_changed(src, dst):
    s = src.stat()
    if dst.exists():
        d = dst.stat()
        if d.st_size == s.st_size and d.st_mtime >= s.st_mtime - 2:
            return 0
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(dst.name + ".tmp")
    shutil.copyfile(src, tmp)
    try:
        os.utime(tmp, (s.st_atime, s.st_mtime))
    except OSError:
        pass  # some network shares won't set times; the size + time check above copes
    os.replace(tmp, dst)
    return 1


def cmd_backup(args, cfg, watch):
    """Copy the data dir's history to the NAS: every raw snapshot ever (raw/ and raw_archive/ land together
    under raw/<kind>/<name>/<year>/), history_archive/, and the current CSVs. Only copies what's new or
    changed, never deletes anything there, and runs at most once per 20 hours unless --force."""
    data_dir = Path(args.data_dir)
    ensure_gitignore(data_dir)
    local = load_local()
    dest = args.to or local.get("backup_dir_mac") or (
        str(Path(local["live_dir_mac"]) / "data-archive") if local.get("live_dir_mac") else None)
    if not dest:
        log("backup: no destination (set backup_dir_mac in config.local.json, or pass --to)")
        return False, []
    state_path = data_dir / ".backup_state.json"
    state = json.load(open(state_path, encoding="utf-8")) if state_path.exists() else {}
    now = time.time()
    if not args.force and (now - state.get("last_success", 0) < BACKUP_EVERY
                           or now - state.get("last_attempt", 0) < BACKUP_RETRY):
        return False, []
    state["last_attempt"] = now
    state_path.write_text(json.dumps(state), encoding="utf-8")
    dest = Path(dest)
    copied = 0
    try:
        realm_dir, realm_arch, region_dir, region_arch = raw_dirs(data_dir, cfg)
        for (live, arch), (kind, name) in (((realm_dir, realm_arch), ("realm", cfg["auction_house"])),
                                           ((region_dir, region_arch), ("region", cfg["region"]))):
            for epoch, src in all_snapshots(live, arch):
                year = datetime.fromtimestamp(epoch, timezone.utc).strftime("%Y")
                copied += _copy_if_changed(src, dest / "raw" / kind / name / year / src.name)
        for src in sorted((data_dir / "history_archive").glob("*.csv.gz")):
            copied += _copy_if_changed(src, dest / "history_archive" / src.name)
        for nm in ("history.csv", "daily.csv", "market.csv", "movers.csv", "status.json"):
            if (data_dir / nm).exists():
                copied += _copy_if_changed(data_dir / nm, dest / nm)
    except OSError as e:
        log(f"backup: failed after {copied} file(s) ({type(e).__name__}: {e}); will retry within the hour")
        return False, []
    state["last_success"] = now
    state["last_copied"] = copied
    state_path.write_text(json.dumps(state), encoding="utf-8")
    log(f"backup: {copied} new or changed file(s) copied to {dest}")
    return False, []


def write_status(data_dir, cfg, errors):
    data_dir = Path(data_dir)
    realm_dir, realm_arch, region_dir, region_arch = raw_dirs(data_dir, cfg)
    realm = list_snapshots(realm_dir)
    region = list_snapshots(region_dir)
    fmt = lambda e: datetime.fromtimestamp(e, timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    gaps = [round((b - a) / 3600, 1) for (a, _), (b, _) in zip(realm, realm[1:])]
    months = sorted(p.name[:7] for p in (data_dir / "history_archive").glob("*.csv.gz"))
    status = {
        "checked_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "auction_house": cfg["auction_house"],
        "region": cfg["region"],
        "realm_snapshots": len(realm),
        "region_snapshots": len(region),
        "realm_snapshots_archived": len(list_snapshots(realm_arch, recursive=True)),
        "history_window_days": cfg.get("history_window_days", 90),
        "history_archive_months": f"{months[0]} to {months[-1]}" if months else None,
        "latest_realm_snapshot_utc": fmt(realm[-1][0]) if realm else None,
        "latest_region_snapshot_utc": fmt(region[-1][0]) if region else None,
        "median_hours_between_realm_snapshots": sorted(gaps)[len(gaps) // 2] if gaps else None,
        "errors": errors,
    }
    with open(data_dir / "status.json", "w", encoding="utf-8") as f:
        json.dump(status, f, indent=2)


def cmd_status(args, cfg, watch):
    p = Path(args.data_dir) / "status.json"
    print(p.read_text() if p.exists() else "no status.json yet - run `fetch` first")
    return False, []


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", choices=["fetch", "rebuild", "backup", "status"])
    ap.add_argument("--data-dir", required=True)
    ap.add_argument("--config", default=str(REPO_ROOT / "config.json"))
    ap.add_argument("--watchlist", default=str(REPO_ROOT / "watchlist.csv"))
    ap.add_argument("--raw-realm-dir")
    ap.add_argument("--raw-region-dir")
    ap.add_argument("--ah-label")
    ap.add_argument("--to", help="backup destination")
    ap.add_argument("--force", action="store_true", help="backup now, even if one ran recently")
    args = ap.parse_args()

    cfg = load_config(args.config)
    watch = load_watchlist(args.watchlist)
    Path(args.data_dir).mkdir(parents=True, exist_ok=True)
    fn = {"fetch": cmd_fetch, "rebuild": cmd_rebuild, "backup": cmd_backup, "status": cmd_status}[args.command]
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
