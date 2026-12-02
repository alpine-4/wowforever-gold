# WoW Forever gold pipeline: context for Claude Code

Owner: Stephen. Plays WoW Forever (Alliance, **PvP ruleset, US**). Level 33 Paladin; Mining,
Blacksmithing, Enchanting, Fishing, Cooking, all under 200. Farms copper/tin (bronze) for now.
Has the Arcane Salvager blueprint. About 15g; building toward a first bulk "buy greens and
disenchant" session. Uses desktop Microsoft 365 Excel on his PC; this Mac mini is always on.
TSM Premium user (his own TSM sales data is a planned second iteration, not built yet).

## What this repo does

1. `logger/tsm_logger.py` downloads TradeSkillMaster's **free public price files** for WoW
   Forever every 10 minutes (launchd on this Mac mini), saves every new snapshot, and builds
   `history.csv` (one row per watchlist item per snapshot, last 90 days), `daily.csv` (one row per
   item per day, all history) and the market-wide gauges `market.csv` and `movers.csv` (every item
   on the auction house, not just the watchlist). Nothing is deleted: see "Retention and archive".
2. `mac-mini/run_logger.sh` publishes the data dir to the repo's `data` branch (single commit,
   force-pushed) so Excel and Claude can read
   `https://raw.githubusercontent.com/<owner>/wowforever-gold/data/history.csv`.
3. `workbook/build_workbook.py` builds `WoWForever_Gold.xlsx` with five embedded **Power Queries**
   (`workbook/pq_inject.py`): prices, daily history, market gauges and movers from the `data` branch,
   and the AI report from the secret gist. In Excel: Data > Refresh All.
4. The **live workbook** sits on Stephen's NAS (`config.local.json`), so he opens it from any PC on
   his network and the Mac mini can read his Settings. Rebuilds keep his inputs (carry-over).
5. A **daily AI market report** (desktop-app scheduled task `wowforever-daily-report`, 4:00 AM):
   `report/report_inputs.py` works out the numbers, Claude writes the rows per
   `report/REPORT_SPEC.md`, `report/publish_report.py` validates it, writes `report.csv` on the
   NAS and mirrors it to a secret gist, and the workbook's Game Plan tab loads the gist on
   Refresh All (works in Excel for Windows and Mac).
6. **News and research** (built Dec 1): `report/news.py` checks Blizzard's staff posts and WoW:
   Forever news feeds during each daily run, and a weekly scheduled task
   (`wowforever-weekly-research`) researches the economy and strategy online per
   `report/RESEARCH_SPEC.md`; `report/publish_research.py` publishes its notes (read by the daily
   report's Market news section) and a weekly brief (NAS + the same secret gist, `weekly.md`).

## Data source facts (verified Nov 29 2026)

- Realm file: `https://public-data.tradeskillmaster.com/forever/us/realm/pvp-alliance/items.csv`
  Columns: `itemId,name,marketValue,minBuyout,recent,historical,updatedAt`. Prices in copper.
  ~7,600 items. Forever has one AH per ruleset and faction per region (megaservers), so the
  "realm" slug is `<ruleset>-<faction>`.
- Region file: `https://public-data.tradeskillmaster.com/forever/us/region/items.csv`
  Columns: `itemId,name,marketValue,historical,avgSalePrice,saleRate,soldPerDay,updatedAt`.
- `forever/us/commodities.csv` does **not** exist (404); commodities are in the realm file.
- No key, no sign-in, no history: each file is only the latest snapshot. That is why we log.
- **Cadence** (measured from 46 Normal-Alliance snapshots, Nov 15-29): TSM's AH snapshots sit
  on a 3-hour grid (hh:17 or hh:25 UTC) but the public file only changes every 3 to 12 hours,
  median 6 h, so roughly 3 to 4 snapshots/day. Region file updates once a day (~08:20-09:00 UTC).
  Consequences: time-of-day analysis uses 3-hour blocks; the weekday x block grid needs ~6-8
  weeks; weekday-only and block-only views need ~1-3 weeks.
- `recent` (TSM DBRecent) = market value of the latest scan only. Use it for timing.
  `marketValue` is smoothed (~2 weeks) and hides intraday/weekday moves.
- `0` in minBuyout/recent means nothing listed; the logger writes blanks instead.
- US Forever has 4 auction-house files: `normal-alliance`, `normal-horde`, `pvp-alliance`,
  `pvp-horde` (hardcore/seasonal slugs 404). The region file covers all 4, so this house is
  roughly a quarter of region sales (Settings `AHShare`, default 25%).
- Realm file item IDs: ~6,300 Classic-range IDs plus ~1,240 Forever-only IDs (200000+, e.g.
  Forever elixirs, patterns, writs). Random-suffix greens are pooled under the base item ID.
- Reference: github.com/physixtential/wowforever-tsm-public snapshots Normal-Alliance with a
  GitHub Action every 5 min (notes that GitHub only starts some scheduled runs). Our demo data
  came from its `data` branch.

## history.csv schema (do not reorder: Excel formulas use column letters)

A snapshot_local, B date_local, C weekday_num (1=Mon), D weekday, E block (0-7, 3-hour block of
local day), F block_label, G hour_local, H item_id, I name, J category, K recent, L min_buyout,
M market_value, N historical, O baseline, P idx, Q region_market, R region_avg_sale,
S region_sale_rate, T region_sold_per_day, U ah, V snapshot_utc.

- `baseline` = mean of `recent` for that item over a **centered** 7-day window (+/-84 h),
  recomputed every run. `idx = recent / baseline`, clipped to 0.5-2.0. This detrends: the
  economy is weeks old and drifting, so raw weekday averages would mostly show the drift.
- Local time zone is `config.json: timezone` (America/New_York). Weekly reset is Tuesday.
- Region columns are an as-of join (latest region snapshot at or before the realm snapshot).
- Adding a column: append it at the end (after V), then update `HISTORY_COLUMNS` in both
  `logger/tsm_logger.py` and `workbook/build_workbook.py`, and rebuild the workbook.

## Retention and archive (built Dec 2; Stephen: "history is important")

- Nothing is ever deleted. GitHub and Excel get rolling windows; the data dir keeps everything:
  - `raw/` (published): full snapshots of the last `raw_keep_days` (45). Older ones are MOVED to
    `raw_archive/<realm|region>/<name>/<year>/` (local only, gitignored in the data dir).
  - `history.csv` (published, what Excel loads): the last `history_window_days` (90) local days.
    Older rows are moved, whole days at a time, into `history_archive/<YYYY-MM>.csv.gz` (local only).
    Rows near the window's old edge keep their baseline (frozen) once their 7-day window reaches
    into the archive.
  - `daily.csv` (published): one row per watchlist item per local day for ALL history (about 4 MB a
    year): `date_local, month (YYYYMM number), item_id, name, category, snapshots, avg_recent,
    low_recent, high_recent, avg_market_value, region_avg_sale, region_sold_per_day` (copper).
    Days still in history.csv are recomputed each run; older days are final.
  - `market.csv` keeps all history (about 3 MB a year; `market_keep_days` can cap it).
- `rebuild` re-derives everything from every saved snapshot (`raw/` + `raw_archive/`), so a new
  watchlist item gets its full history, back to Nov 29 2026. It rewrites `history_archive/` to
  exactly the rows older than the window (keeping any archived row it can't re-derive, e.g. an item
  since dropped from the watchlist) and removes a month file only when every row in it is back in
  history.csv (the window was made longer). Rebuild time grows with history (minutes per year).
- `backup` (run by `run_logger.sh` every cycle, but it acts at most once per 20 hours, retrying
  hourly if the NAS is down) copies new or changed files to `backup_dir_mac` in config.local.json
  (the NAS `wowforever-gold/data-archive/`): every snapshot ever under `raw/<kind>/<name>/<year>/`
  (recent and archived together), `history_archive/`, and the current CSVs. It never deletes on
  the NAS. State in `<data>/.backup_state.json`. NAS: 16 TB free; Mac mini: 612 GB free (Dec 2).
- Growth (Dec 2): ~8 realm snapshots/day x 127 items ~ 1,000 history rows/day (90-day window =
  ~91,000 rows, 15 MB); raw ~440 MB/year; daily.csv ~48,000 rows/year.
- The GitHub Actions fallback runs on a fresh clone, so its archives are not kept: in that mode,
  rows that age out of the window and snapshots older than 45 days are lost.

## Watchlist and market gauges

- `watchlist.csv` columns `item_id,name,category,use`. `use` = `sell` (his goods: ores, bars,
  stones, gems, cloth, enchanting mats, fish, cooking) or `watch` (market context he doesn't have:
  the 43 raid-related herbs, potions and flasks, raid food, reagents, Arcanite, Mooncloth, Felcloth,
  Malleable Essence of Nature, added Dec 1 for the Dec 9 raids). Watch items stay out of the Post
  picks (Prices!V, `post_now`) and Sell rows; they feed the gauges, the brief's watch-only table and
  Market news. Forever IDs: Flask of Natural Accuracy/Aggression/Precision/Swiftness 274273-274276,
  Malleable Essence of Nature 274030 (from foreverdb.net item URLs).
- `market.csv` (long format): `snapshot_local,date_local,group,items,median_idx,weighted_idx,
  share_up,share_down,snapshot_utc`. Groups: "All traded items" (every realm-file item with 5+
  region sold/day) and each watchlist category. idx = recent / MEDIAN of that item's `recent` over
  the previous 7 days (trailing, so published rows never change; median because one absurd listing
  wrecks a mean), clipped 0.5-2.0; weighted_idx weights by region units/day x baseline. Snapshots
  with too little history still get an empty "All" row, so they're never recomputed or republished.
- `movers.csv`: top 25 risers and fallers among items with 25+ region sold/day, baseline 1s+, and
  both price and baseline within 3x of the region market value (filters Flash Powder "selling" at
  5,000g and similar junk). `key` = `up-1`..`down-25` for the workbook's lookups.
- Dec 1 snapshot: overall flat (price index 1.00, weighted 1.11), but Potion 1.45 (90% of items up),
  Herb 1.26, Consumable 1.39 ahead of the Dec 9 raids.

## Workbook (built by workbook/build_workbook.py)

Tabs: Start Here, Game Plan, Prices, Market, BoE Sniper, Disenchant, Crafting, Farms, Planner,
Trends, Timing, DE Table, Settings, Data, Report Data, plus hidden Market Data, Movers Data and Daily Data.
- Game Plan: B2 says when the AI report was written and turns into a red "OLD REPORT" warning when
  it's over 26 hours old (`generated` is `YYYY-MM-DD HH:MM` text; older reports' text dates fall
  back via IFERROR); B4 is a one-line market pulse from the Market tab; K5 links to the weekly
  research brief (gist page, from `config.local.json`). Then the daily AI report (40 rows, INDEX
  formulas over Report Data), live picks ranked by profit per day (buy now, post now, best crafts,
  best farms; LARGE over hidden score columns Prices!U:V, Crafting!Z, Farms!T), and an on-demand
  area with a prompt for Claude in Excel.
- Planner (weekend planner, built Dec 2): is it worth leveling or raising a skill before farming?
  Everything is valued at NORMAL prices (`PriceNormal` = Prices!W, Resell At: lowest of 7-day avg,
  TSM market value, region avg sale) so a spike can't make a goal look good. Hidden helpers: Farms
  U:Y (routes: normal value/h now, mail x PvP factor, level for Easy, normal value if Easy, normal
  value now or -1; yields U:W: normal price, value/h if gatherable, value/h now) and Crafting AA
  (profit per day buying mats). Blue speed tables (LevelFrom/LevelHours, SkillProf/SkillRate/
  SkillEarns; carried over on rebuild by name). Level goals: next 12 levels, hours from the speed
  table, best Easy route then (MAXIFS on level for Easy), gain vs now, payback = hours x (best now -
  LevelGoldPerHour) / gain. Skill goals: every threshold > 1 in farm_yields.csv and recipes.csv
  (`planner_skill_goals`), gain = best Easy route after the unlock (hidden matrix AA.. per route) +
  newly unlocked recipes' profit/day / FarmHours; payback 0 when the skill is raised while gathering
  (SkillEarns = Yes). Gains add up as the threshold rises, so a goal adding nothing over the one
  below says "Same as ...". Verdicts: Fits a weekend (hours <= WeekendHours and payback <=
  PaybackLimit), More than a weekend, Slow payback, No new farm, No gain yet, Have it. Hidden T:Y =
  one line per goal for Game Plan's "Weekend goals" block. `report_inputs.py` `weekend_planner()`
  mirrors the formulas for brief.md (Dec 2: same numbers as Excel within rounding).
- Market: latest gauges per group (with a day and a week before), a 30-day chart of the group
  picked in B4 (hidden helpers X:Z; `#N/A` gaps by design), and the top 15 risers and fallers
  (MATCH row in hidden X). Prices!Y = the watchlist `use`.
- BoE Sniper: disenchant max buys per required-level bracket (from Disenchant), TSM Sniper strings
  built with `ifeq(ItemQuality, ...)` / `ifgte(RequiredLevel, ...)` (helper chain in hidden V:X),
  a flip string from `DBRegionSaleRate`/`DBRegionSoldPerDay`/`DBMarket`/`DBRegionSaleAvg`, and a
  flip checker (Prices lookups in hidden P:S).
- Farms: routes from `workbook/farms.csv`, yields from `workbook/farm_yields.csv` (per-hour numbers
  are rough guesses Stephen can edit). Easy = level minus toughest mob >= `LevelGap`; value per
  hour after `MailRuns` round trips; contested zones get `PvPPenalty`.
- Settings: sections Your character, Prices and disenchanting, Flips and sales speed, Farming,
  About this file, Calculated. Every input and calc is a workbook name, so rows can move freely.
- "You Can Sell / Day" everywhere = region sold per day x `SalesShare` (`AHShare` x `YourShare`).
- Buy picks (Prices!U, Game Plan, `report_inputs.py` `buy_now`): resale value = the LOWEST of the
  7-day average of Recent, TSM market value and region average sale (Prices!W, `resell_at_s`);
  Buy Below = that x (1 - AHCut) x (1 - FlipMargin) (Prices!X, `buy_below_s`). A pick needs
  Recent <= Buy Below, >= 1 sellable per day, sale rate >= MinSaleRate, and profit per day >=
  MinProfitPerDay (default 5s). Before Nov 29 it used
  the 7-day average alone, and with 3 snapshots one spiky scan made Soul Dust look like a buy
  above what it sells for.
- Data = Power Query table `PriceHistory`; Report Data = table `AIReport` (query `AIReport`,
  columns `generated,data_through,section,rank,headline,detail,profit_per_day_s,sells,confidence`);
  Market Data = `MarketPulse` (market.csv), Movers Data = `MarketMovers` (movers.csv), Daily Data =
  `DailyHistory` (daily.csv; Trends' monthly view, rows 38-65, month keys in hidden Z); all three fall
  back to an empty table if the file can't be read.
  A sheet can't be named "History" (Excel reserves it).
- Named ranges: inputs CharLevel, NetGold, SkillMining, SkillBlacksmithing, SkillEnchanting,
  SkillFishing, SkillCooking, PriceBasis, AHCut, SalvagerOn, SalvagerChance, DEsPerSalvager,
  TargetMargin, SignalThreshold, MinObs, FlipMargin, MaxShareGold, MinProfitPerDay, MinSaleRate, MinSoldPerDay,
  AHShare, YourShare, LevelGap, FarmHours, MailRuns, PvPPenalty, WeekendHours, LevelGoldPerHour,
  PaybackLimit; calcs BasisNum,
  SalvagerPlacement, SalvagerCostPerDE, SalvagerCheck, GoldS, MaxBuyOne, SalesShare, GreyLevel,
  EasyMobMax, LatestSnap, DataRows, DataMode, MarketLatest; lists BasisOptions, YesNo, DETypes,
  MarketGroups; planner PlanBestNow, PriceNormal, FarmZone, FarmRoute, FarmLevelNeeded,
  FarmNormalIfEasy, FarmNormalNow, YieldRoute, YieldSkill, YieldMin, YieldNormalAll, CraftProf,
  CraftSkill, CraftGainDay, LevelFrom, LevelHours, SkillProf, SkillRate, SkillEarns; tables PriceIDs,
  PriceNames, PriceUsed, SoldPerDay, DEMatID, DEMatValue, DE_Type, DE_Req, DE_Chance, DE_Salv,
  DE_Val, DE_EV. `report_inputs.py` and the carry-over read Settings by these names.
- A blank skill cell means "not set": formulas test `SkillX=""` before comparing (a bare
  reference to a blank cell returns 0).
- Formulas avoid XLOOKUP/FILTER/UNIQUE/LET/TEXTJOIN (LibreOffice-compatible; newer functions
  need the `_xlfn.` prefix). LibreOffice isn't installed on the Mac mini; Excel is, and
  AppleScript can drive it (`open workbook workbook file name`, `calculate`, put a probe formula
  `=SUMPRODUCT(--ISERROR(sheet!range))` in a spare cell). Nov 29 check: 0 errors on every sheet
  except the deliberate `#N/A` chart gaps in hidden Trends!X:Z and Market!Y (one per empty day).
  Dec 1 check (132 items, Market tab): 0 errors. Dec 2 check (Daily Data, Trends monthly view):
  0 errors. AppleScript variable names `rd`, `st` and `l` misbehave in Excel's dictionary; read a
  row into a variable before passing it to a handler.
- `check_formulas()` stops a build when any formula has unbalanced parentheses: one bad formula
  (Dec 2, the Planner's skill verdicts) made Excel open the file with a "We found a problem with some
  content" repair prompt, which blocks AppleScript, and this Mac mini's screen is usually locked so
  nobody can click it. If Excel gets stuck on a dialog with only test files open, `kill -TERM` its
  process (AppleScript `quit` is cancelled by the dialog).
- After a Claude app update (Dec 2, 5:54 AM), macOS held a privacy prompt for access to Excel's
  container (`~/Library/Containers/com.microsoft.Excel`), and anything touching that folder hung
  (0% CPU) until it was answered. Build test workbooks in the scratchpad first, and wrap container
  file operations in `perl -e 'alarm 20; exec @ARGV' ...` so a hang fails fast.
- Prices are shown in silver. Units in Data are copper.
- Power Query sources: prices URL from `config.json` (github_owner/github_repo/data_branch); AI
  report from `config.local.json`: `report_url` (the secret gist's raw URL), else a file path
  from `live_dir_pc`. Rebuild after changing either. First refresh: Anonymous + Public for both
  GitHub hosts (raw.githubusercontent.com, gist.githubusercontent.com). The report query falls
  back to a one-row note that includes Power Query's error message.
- Why a gist: Stephen opens the workbook in Excel for Mac as well as Windows. Mac Excel can't use
  a Windows `\\server\share` path at all, and its sandbox stalls Power Query file reads, so a
  NAS file only worked on Windows. HTTPS works on both.
- Mac Excel on this Mac mini can't fully test the queries: the web sources stop at their
  Anonymous sign-in prompt (don't save credentials in Stephen's Excel for him). Test refreshes on
  Stephen's machines.
- `pq_inject.py` writes the DataMashup in the same layout as Microsoft's
  `@microsoft/connected-workbooks` library. If Excel ever reports a repair, the fallback is
  manual: Data > Get Data > From Web > the URL > Load To the Data sheet's table.

## Live workbook, carry-over and the AI report (NAS)

- `config.local.json` (gitignored, this Mac only; read it for the actual values): `live_dir_mac`
  = the NAS share as mounted on this Mac (automounted SMB), `live_dir_pc` = the same folder as
  a UNC path from Stephen's PC. Live workbook: `<live_dir>/WoWForever_Gold.xlsx`; report
  folder: `<live_dir>/report/` (inputs.json, brief.md, draft.json, draft.prev.json, report.csv,
  report.md, archive/, research/ with news.json, notes.json, weekly.md, weekly/, archive/).
- `build_workbook.py --live` (or `--out` an existing file) reads the old file's blue inputs first
  (Settings by name, Prices overrides by item ID, Disenchant deal checker, BoE flip checker, farm
  mail minutes and yields, extra Crafting rows, DE Table edits, Trends/Timing/Market picks, on-demand
  report rows), copies the old file to `backups/`, builds in a temp dir, then swaps it in. It
  refuses while Excel's `~$` lock file sits next to the workbook (Stephen has it open) unless
  `--force`. `--report-path` overrides the report query path (testing).
- The NAS has no AutoSave: the daily report sees Settings as of Stephen's last save.
- The report mentions his level, gold and skills, so it lives on the NAS plus one secret
  (unlisted) gist, `report_gist_id` in `config.local.json`, which `publish_report.py` updates via
  `gh api -X PATCH gists/<id>`. Never commit it or put it on the `data` branch. A secret gist is
  readable by anyone with the link, and Stephen chose that trade-off (Nov 29).
- Scheduled task `wowforever-daily-report` (Claude desktop app on this Mac, 4:00 AM daily, cron
  `50 3 * * *` plus the app's fixed 10-minute dispatch delay; runs only while the app is open, or
  on next launch). Its prompt: run `report_inputs.py`, follow `REPORT_SPEC.md`, read `brief.md`,
  write `draft.json`, then run `publish_report.py`. The spec's core rule: rank by profit per day
  and always state sales speed; skip slow sellers and buys over his bankroll. Sections: Summary,
  Market news, Buy, Sell, Craft, Disenchant, Farm, Skill-ups, Watch out.
- **Unattended runs stop at any tool call that wasn't approved before.** The Nov 30 and Dec 1 runs
  both stalled on a one-off `python3 -c` the writer made up to explore inputs.json (Nov 30 never
  published; Dec 1 only after Stephen typed "publish report" at 6:40 PM, and its Write failed
  because the old draft.json hadn't been read, so the first publish used yesterday's draft). Since
  Dec 1: `report_inputs.py` writes `brief.md` (a ~17 KB digest the writer reads with one Read) and
  moves the old draft to `draft.prev.json`; the prompts allow only exact commands; and
  `publish_report.py` refuses a draft older than inputs.json. Approvals granted during a run are
  stored on the task. Never add permission rules or change a task's mode yourself; Stephen does.
- `publish_report.py` rejects drafts that break the spec (sections, lengths, first row Summary,
  stale or missing draft) and replaces em dashes. The CSV's `generated` is `YYYY-MM-DD HH:MM`.
- News (`report/news.py`, run by `report_inputs.py`, stdlib, honest User-Agent): Blizzard Tracker
  JSON `us.forums.blizzard.com/en/wow/groups/blizzard-tracker/posts.json` (Forever categories 347
  and 352, or "Forever" in the title; full text via `/posts/<id>.json`, cut to economy lines),
  Wowhead `wowhead.com/news/rss/forever`, MassivelyOP `/feed/` filtered to WoW Forever. Rolling 21
  days in `research/news.json`. Dead ends (Dec 1): Blizzard news has no RSS, Icy Veins is behind
  Cloudflare (403), the Warcraft Tavern feed is empty, Blizzard Watch blocks scripts.
- Weekly research task `wowforever-weekly-research` (Tuesdays, cron `50 20 * * 2`, so about
  8:53 PM): WebSearch plus WebFetch on a fixed site list (in RESEARCH_SPEC.md, so approvals stick),
  writes `research/notes_draft.json` and `weekly_draft.md`; `publish_research.py` validates them
  (dates, tiers official/news/data/guide/community, source ids, lengths, required sections),
  writes `notes.json`, `weekly.md`, `weekly/<date>.md`, archives the drafts and adds `weekly.md`
  to the secret gist. `report_inputs.py` joins its watch items with today's prices for the brief.

## Disenchanting model (workbook/de_table.csv)

- WoW Forever's table is keyed by **required level** (tooltip), brackets 1-10, 11-15, ..., 56-60.
  Green armor: dust 75% / essence 20% / shard 5% (1-10: 80/20/0; 16-20: 75/15/10).
  Green weapons: dust and essence chances swapped (Classic rule; not yet verified in Forever).
  Blues: shard 100%; 51+ is 99.5% shard + 0.5% Nexus Crystal.
- Arcane Salvager (Enchanting 140, from a blueprint; reagents 2 Vision Dust + 1 Lesser Nether
  Essence, placed at a campfire): from the original community sheet's 7,000+ disenchant test,
  **50% chance of +1 dust or essence; shards unaffected**. Modeled as +0.5 x chance per material.
  Placement cost is spread over `DEsPerSalvager` (Stephen's estimate, default 100).
- Green armor values reproduce the original "Arcane Salvager" sheet exactly (checked: req 21-25
  = 15.15s with demo prices) except the original's 51-55 row, which skipped the 5% AH cut.
- Essences use the better of selling as-is or converting (3 lesser = 1 greater).
- You can disenchant any level item from Enchanting skill 1 in Forever.

## Commands

```bash
python3 logger/tsm_logger.py fetch   --data-dir ~/wowforever-gold-data   # one cycle
python3 logger/tsm_logger.py rebuild --data-dir ~/wowforever-gold-data   # after editing watchlist.csv
python3 logger/tsm_logger.py status  --data-dir ~/wowforever-gold-data
python3 logger/tsm_logger.py backup  --data-dir ~/wowforever-gold-data --force   # copy archive to the NAS now
bash mac-mini/run_logger.sh                                              # fetch + backup (daily) + publish
bash mac-mini/install.sh                                                 # install launchd job
tail -f ~/Library/Logs/wowforever-gold-logger.log
launchctl print gui/$(id -u)/com.wowforever.gold-logger | head -30
/usr/bin/python3 -m pip install --user openpyxl                         # one time
/usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --live   # rebuild the NAS copy, keeping inputs
/usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --out /tmp/test.xlsx --no-carry
/usr/bin/python3 report/report_inputs.py      # numbers + news -> <live_dir>/report/inputs.json, brief.md
/usr/bin/python3 report/report_inputs.py --out /tmp/t/inputs.json --no-news   # test run, no network
/usr/bin/python3 report/publish_report.py     # draft.json -> report.csv, report.md, archive/
/usr/bin/python3 report/news.py /tmp/t        # test the news feeds into a scratch folder
/usr/bin/python3 report/publish_research.py   # research drafts -> notes.json, weekly.md, gist
```

`run_logger.sh` publishes when TSM has a new snapshot, and also when `history.csv`, `daily.csv`,
`market.csv`, `movers.csv`, `raw/` or `.gitignore` have unpublished edits (e.g. after `rebuild`);
`status.json` alone doesn't trigger a push.

On this Mac mini plain `python3`/`pip3` are Homebrew's Python 3.14, which refuses `pip install
--user`; openpyxl is installed for the system Python (`/usr/bin/python3`, 3.9), so always run
the workbook builder with `/usr/bin/python3`. The logger is standard library only and runs
under either.

Raw snapshots are kept forever (45 days in `raw/`, older in `raw_archive/`), so `rebuild` can
backfill a new watchlist item for all of history.

## Rules for changes

- Only one scheduled writer for the `data` branch: the Mac mini. The GitHub Actions workflow
  is a manual fallback (schedule commented out); never run both on a schedule.
- `DATA_DIR` (~/wowforever-gold-data) is the master copy; GitHub is a mirror of its rolling windows
  and the NAS `data-archive/` is its backup. Never delete it, `raw_archive/` or `history_archive/`.
- Ask Stephen before deleting files, creating public repos, or changing the AH/timezone.
- Keep the AI report and anything personal (level, gold, skills, NAS paths, the gist URL) out of
  the repo and the `data` branch. The secret report gist is the one exception.
- If the live workbook goes missing from the NAS folder (it vanished once on Nov 29, moved or
  deleted from a Mac), `build_workbook.py --live` recreates it with default Settings.
- Rebuild the live workbook only with carry-over (`--live`), never `--no-carry` onto it.
- Stephen prefers documents without em dashes (three at most).

## Ideas for the next iteration (not built)

1. TSM Accounting (his sales/purchases) to see when his own posts sell and his realized
   disenchant yields vs the model. TSM's desktop app can export Accounting to CSV; the raw data
   also sits in `WTF/Account/<acct>/SavedVariables/TradeSkillMaster.lua` on his gaming PC.
2. Finer timing: the TSM desktop app (Premium) on the gaming PC refreshes AppData.lua more often
   than the public file; parsing it could fill gaps. Only when that PC is on.
3. Live green prices by level bracket for disenchant sniping: needs item metadata (quality,
   required level, armor/weapon) for the realm file's IDs; Forever-only IDs (200000+) aren't in
   Classic item databases.
4. Verify Forever-specific farm facts (zone levels, mailboxes marked "(verify)" in farms.csv) and
   replace the per-hour yield guesses with Stephen's own counts.
5. Small event bets (agreed Dec 1, not built): an `EventBetShare` setting (e.g. 10% of gold) and a
   sell-by date per researched event; a candidate needs a dated event, a price not already spiked
   against its baseline, fast sales, and the cap. First test case: the Dec 9 raids.
6. Weekend planner: built Dec 2 (the Planner tab; see Workbook). Next steps could be time-to-level
   measured from his /played instead of guesses, and skill-up speeds that vary by skill band.
7. Item metadata (idea 3) could come from ForeverDB's API (`foreverdb.net/api/v1`, free key after a
   Battle.net sign-in and manual approval, 5,000 requests/day, credit required); its item pages
   show quality, required level, slot and binding.

(The daily market brief from the original list is built: see "Live workbook, carry-over and the
AI report".)
