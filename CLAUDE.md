# WoW Forever gold pipeline: context for Claude Code

Owner: Stephen. Plays WoW Forever (Alliance, **PvP ruleset, US**). Level 33 Paladin; Mining,
Blacksmithing, Enchanting, Fishing, Cooking, all under 200. Farms copper/tin (bronze) for now.
Has the Arcane Salvager blueprint. About 15g; building toward a first bulk "buy greens and
disenchant" session. Uses desktop Microsoft 365 Excel on his PC; this Mac mini is always on.
TSM Premium user (his own TSM sales data is a planned second iteration, not built yet).

## What this repo does

1. `logger/tsm_logger.py` downloads TradeSkillMaster's **free public price files** for WoW
   Forever every 10 minutes (launchd on this Mac mini), saves every new snapshot, and builds
   `history.csv` (one row per watchlist item per snapshot).
2. `mac-mini/run_logger.sh` publishes the data dir to the repo's `data` branch (single commit,
   force-pushed) so Excel and Claude can read
   `https://raw.githubusercontent.com/<owner>/wowforever-gold/data/history.csv`.
3. `workbook/build_workbook.py` builds `WoWForever_Gold.xlsx` with an embedded **Power Query**
   (`workbook/pq_inject.py`) pointing at that URL. In Excel: Data > Refresh All.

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

## Workbook (built by workbook/build_workbook.py)

Tabs: Start Here, Prices, Disenchant, Crafting, Trends, Timing, DE Table, Settings, Data.
- Data = Power Query table `PriceHistory` (query name `PriceHistory`). Sheet can't be named
  "History" (Excel reserves it).
- Named ranges: PriceBasis, AHCut, SalvagerOn, SalvagerChance, DEsPerSalvager, TargetMargin,
  SignalThreshold, MinObs, BasisNum, SalvagerCostPerDE, PriceIDs, PriceNames, PriceUsed,
  SoldPerDay, DEMatID, DEMatValue, DE_Type, DE_Req, DE_Chance, DE_Salv, DE_Val, DE_EV.
- Formulas avoid XLOOKUP/FILTER/UNIQUE so LibreOffice can verify them headlessly:
  `soffice --headless --convert-to pdf` or a LibreOffice recalc. The only expected errors are
  45 deliberate `#N/A` in hidden Trends!X:Z (chart gaps for days with no data).
- Prices are shown in silver. Units in Data are copper.
- Power Query URL comes from `config.json` (github_owner/github_repo/data_branch). Rebuild after
  changing those. First refresh in Excel: choose Anonymous; privacy level Public.
- `pq_inject.py` writes the DataMashup in the same layout as Microsoft's
  `@microsoft/connected-workbooks` library. If Excel ever reports a repair, the fallback is
  manual: Data > Get Data > From Web > the URL > Load To the Data sheet's table.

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
bash mac-mini/run_logger.sh                                              # fetch + publish
bash mac-mini/install.sh                                                 # install launchd job
tail -f ~/Library/Logs/wowforever-gold-logger.log
launchctl print gui/$(id -u)/com.wowforever.gold-logger | head -30
/usr/bin/python3 -m pip install --user openpyxl                         # one time
/usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --out ~/Desktop/WoWForever_Gold.xlsx
```

On this Mac mini plain `python3`/`pip3` are Homebrew's Python 3.14, which refuses `pip install
--user`; openpyxl is installed for the system Python (`/usr/bin/python3`, 3.9), so always run
the workbook builder with `/usr/bin/python3`. The logger is standard library only and runs
under either.

Raw snapshots stay 45 days (`raw_keep_days`), so `rebuild` can backfill a new watchlist item
for up to 45 days. History keeps 365 days.

## Rules for changes

- Only one scheduled writer for the `data` branch: the Mac mini. The GitHub Actions workflow
  is a manual fallback (schedule commented out); never run both on a schedule.
- `DATA_DIR` (~/wowforever-gold-data) is the master copy; GitHub is a mirror. Never delete it.
- Ask Stephen before deleting files, creating public repos, or changing the AH/timezone.
- Stephen prefers documents without em dashes (three at most).

## Ideas for the next iteration (not built)

1. TSM Accounting (his sales/purchases) to see when his own posts sell and his realized
   disenchant yields vs the model. TSM's desktop app can export Accounting to CSV; the raw data
   also sits in `WTF/Account/<acct>/SavedVariables/TradeSkillMaster.lua` on his gaming PC.
2. Finer timing: the TSM desktop app (Premium) on the gaming PC refreshes AppData.lua more often
   than the public file; parsing it could fill gaps. Only when that PC is on.
3. A weekly "market brief": a scheduled Claude task reads history.csv from GitHub and posts
   what to buy, post and smelt this week.
4. A green-item watchlist for disenchant sniping (needs the full realm file, not just mats).
