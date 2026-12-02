#!/usr/bin/env python3
"""Daily WoW: Forever news check for the market report. Standard library only, no keys.

Reads three public feeds (no sign-in, nothing posted anywhere):
    official  Blizzard staff posts on the US WoW forums (the Blizzard Tracker), Forever topics only.
              New posts are opened and cut down to the lines about the economy (gold, professions,
              loot, consumables, raids, the auction house).
    news      Wowhead's WoW: Forever news feed.
    news      MassivelyOP's feed, entries that mention WoW: Forever.

Keeps a rolling 21-day list in <research_dir>/news.json (first_seen kept per item), so a missed
day loses nothing. report_inputs.py calls update_news(); run this file directly to test:

    /usr/bin/python3 report/news.py [research_dir]
"""

import html
import json
import re
import sys
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path

UA = "wowforever-gold-news/1.0 (personal price logger)"
FORUM = "https://us.forums.blizzard.com/en/wow"
TRACKER = FORUM + "/groups/blizzard-tracker/posts.json"
WOWHEAD = "https://www.wowhead.com/news/rss/forever"
MOP = "https://massivelyop.com/feed/"
FOREVER_CATEGORIES = {347, 352}   # forum categories of the Forever tracker posts (hotfixes, adjustments)
KEEP_DAYS = 21
MAX_POST_FETCHES = 8              # full text of at most this many new Blizzard posts per run
ECON = re.compile(
    r"auction|\bgold\b|vendor|sell price|profession|craft|recipe|pattern|plans|blueprint|formula|enchant|"
    r"blacksmith|mining|\bore\b|\bherb|alchem|fishing|\bfish|cooking|\bfood|drink|potion|flask|elixir|bandage|"
    r"first aid|\bcloth|leather|skinning|\bloot|drop rate|\bdrops?\b|\braid|onyxia|hyjal|barrow|reputation|"
    r"economy|exploit|lockbox|reagent|\bwrit|salvager|\bdust\b|essence|shard|riding|mount|quest reward|\bbags?\b",
    re.I)


def _get(url, timeout=30):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "*/*"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _text(s, n=None):
    """HTML or markdown -> one plain line."""
    s = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    s = re.sub(r"[*_#>`]+", "", s)
    s = s.replace("Continue reading »", "").replace("—", ", ")
    s = " ".join(s.split())
    return (s[: n - 1].rstrip() + "…") if n and len(s) > n else s


def _iso(dt):
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def econ_lines(raw, limit=12, width=240):
    """Lines of a Blizzard post that touch the economy, with the heading they sit under."""
    out, heading = [], ""
    for line in (raw or "").splitlines():
        t = _text(line)
        if not t:
            continue
        if re.match(r"^\s*(#|\*\*|\[h\d\])", line) and len(t) < 60:
            heading = t
            continue
        if ECON.search(t):
            out.append((f"{heading}: " if heading and not t.startswith(heading) else "") + _text(t, width))
            if len(out) >= limit:
                break
    return out


def blizzard(seen_urls):
    items = []
    posts = json.loads(_get(TRACKER)).get("posts", [])
    fetched = 0
    for p in posts:
        title = p.get("topic_title") or ""
        if p.get("category_id") not in FOREVER_CATEGORIES and "forever" not in title.lower():
            continue
        url = FORUM + "/t/" + str(p.get("topic_slug") or "x") + f"/{p.get('topic_id')}/{p.get('post_number')}"
        if (p.get("post_number") or 1) > 1:  # a reply in a running thread (the hotfix thread keeps one title)
            title = re.sub(r"\s+-\s+[A-Z][a-z]+ \d{1,2}(, \d{4})?$", "", title) + f" (posted {p.get('created_at', '')[:10]})"
        item = {"source": "Blizzard (forums)", "tier": "official", "title": title, "url": url,
                "published": p.get("created_at", "")[:19] + "Z", "summary": _text(p.get("excerpt"), 300),
                "economy_lines": []}
        if url not in seen_urls and fetched < MAX_POST_FETCHES and p.get("id"):
            fetched += 1
            try:
                full = json.loads(_get(f"{FORUM}/posts/{p['id']}.json"))
                item["economy_lines"] = econ_lines(full.get("raw") or full.get("cooked"))
            except Exception as e:  # keep the excerpt if the full post can't be read
                item["economy_lines"] = [f"(full post not read: {type(e).__name__})"]
        items.append(item)
    return items


def rss(url, source, keep):
    root = ET.fromstring(_get(url))
    items = []
    for it in root.findall("./channel/item"):
        title = _text(it.findtext("title"))
        desc = _text(it.findtext("description"), 300)
        cats = [c.text or "" for c in it.findall("category")]
        if not keep(title, desc, cats):
            continue
        try:
            pub = _iso(parsedate_to_datetime(it.findtext("pubDate")))
        except Exception:
            pub = ""
        items.append({"source": source, "tier": "news", "title": title, "url": it.findtext("link") or "",
                      "published": pub, "summary": desc, "economy_lines": []})
    return items


def update_news(research_dir):
    """Refresh <research_dir>/news.json. Returns {"checked_at", "items", "errors"}; items newest first,
    each with first_seen. Never raises for a feed problem: it's listed in errors instead."""
    research_dir = Path(research_dir)
    research_dir.mkdir(parents=True, exist_ok=True)
    path = research_dir / "news.json"
    old = json.load(open(path, encoding="utf-8")) if path.exists() else {"items": []}
    by_url = {i["url"]: i for i in old.get("items", [])}
    now = datetime.now(timezone.utc)
    errors = []
    fetchers = [
        ("Blizzard (forums)", lambda: blizzard(set(by_url))),
        ("Wowhead", lambda: rss(WOWHEAD, "Wowhead", lambda t, d, c: "Forever" in c or "forever" in t.lower())),
        ("MassivelyOP", lambda: rss(MOP, "MassivelyOP",
                                    lambda t, d, c: re.search(r"(wow|warcraft)\W{0,3}forever", t + " " + d, re.I))),
    ]
    for name, fn in fetchers:
        try:
            for item in fn():
                prev = by_url.get(item["url"])
                item["first_seen"] = prev["first_seen"] if prev else _iso(now)
                if prev and not item["economy_lines"]:
                    item["economy_lines"] = prev.get("economy_lines", [])
                by_url[item["url"]] = item
        except Exception as e:
            errors.append(f"{name}: {type(e).__name__}: {e}")
    cutoff = _iso(now - timedelta(days=KEEP_DAYS))
    items = sorted((i for i in by_url.values() if (i.get("published") or i["first_seen"]) >= cutoff),
                   key=lambda i: i.get("published") or i["first_seen"], reverse=True)
    out = {"checked_at": _iso(now), "items": items, "errors": errors}
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(out, indent=1, ensure_ascii=False), encoding="utf-8")
    tmp.replace(path)
    return out


if __name__ == "__main__":
    d = sys.argv[1] if len(sys.argv) > 1 else "."
    res = update_news(d)
    for i in res["items"][:25]:
        print(i["published"][:10], i["tier"], i["source"], "|", i["title"])
        for line in i["economy_lines"][:4]:
            print("     -", line)
    print("errors:", res["errors"] or "none")
