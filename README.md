# wowforever-gold

Price history and gold-making calculators for **WoW Forever** (Alliance, PvP ruleset, US).

- **Logger** (`logger/tsm_logger.py`): saves every new TradeSkillMaster snapshot of the
  pvp-alliance auction house and the US region, and builds `history.csv` (last 90 days) with a
  detrended price index for weekday and time-of-day analysis, `daily.csv` (one row per item per day,
  all history), plus market-wide gauges for every item on the auction house (`market.csv`: price
  index and breadth by group; `movers.csv`: biggest risers and fallers). It never deletes anything:
  older snapshots and rows move to local archives, and `backup` copies them to a NAS once a day.
  Python standard library only.
- **Mac mini runner** (`mac-mini/`): launchd job, every 10 minutes, publishes the data to this
  repo's `data` branch.
- **Workbook** (`workbook/build_workbook.py`): Excel file fed by Power Query from the `data`
  branch. Tabs: Game Plan (daily AI report, market pulse and live picks ranked by profit per
  day), Prices, Market (the whole auction house: price index by group, trend, risers and fallers),
  BoE Sniper (disenchant snipe limits, TSM Sniper strings, flip checker), Disenchant, Crafting,
  Farms (routes ranked for your level and skills), Planner (is it worth leveling or raising a skill
  first, sized to a weekend of play), Trends, Timing, DE Table, Settings.
- **Daily AI report** (`report/`): `report_inputs.py` works out the numbers, checks Blizzard's
  hotfix posts and WoW: Forever news (`news.py`) and writes a short `brief.md`; a scheduled Claude
  task writes the report from it following `REPORT_SPEC.md`, and `publish_report.py` saves it as a
  CSV that the workbook's Game Plan tab loads. Optional: it needs a private folder both the Mac
  mini and your PC can reach (set in a gitignored `config.local.json`), because the report talks
  about your character and gold.
- **Weekly research** (`report/RESEARCH_SPEC.md`, `publish_research.py`): a weekly scheduled
  Claude task searches the web for patches, events and gold-making strategy, and publishes notes
  the daily report's Market news section uses, plus a weekly brief.

Setup steps for Claude Code are in `KICKOFF_PROMPT.md`; project context is in `CLAUDE.md`;
research notes are in `docs/findings.md`.

## Quick start (manual)

```bash
git clone https://github.com/<you>/wowforever-gold ~/wowforever-gold && cd ~/wowforever-gold
# set github_owner in config.json
python3 logger/tsm_logger.py fetch --data-dir ~/wowforever-gold-data
gh auth login && gh auth setup-git
bash mac-mini/run_logger.sh        # first publish
bash mac-mini/install.sh           # every 10 minutes from now on
/usr/bin/python3 -m pip install --user openpyxl
/usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --out WoWForever_Gold.xlsx
```

The workbook builder needs openpyxl, so install it into the macOS system Python
(`/usr/bin/python3`, the same one the logger uses) and run the builder with that Python too.
On a Mac with Homebrew, plain `python3` and `pip3` are usually Homebrew's Python, which
refuses `pip install --user` and won't see a package installed for the system Python.

### Optional: live workbook and AI report on a shared folder

Create `config.local.json` (it's gitignored) with the folder as the Mac sees it and as your PC
sees it:

```json
{"live_dir_mac": "/Volumes/share/wowforever-gold", "live_dir_pc": "\\\\nas\\share\\wowforever-gold"}
```

Then build with `--live`. Rebuilds keep the values you typed into the workbook and back up the
old copy first:

```bash
/usr/bin/python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --live
/usr/bin/python3 report/report_inputs.py
```

`watchlist.csv` lists the items the logger tracks (`use` = `sell` for things you gather or make,
`watch` for market context such as raid consumables). After editing it, run
`python3 logger/tsm_logger.py rebuild --data-dir ~/wowforever-gold-data` to backfill its whole history
from the saved snapshots.

Prices from [TradeSkillMaster](https://www.tradeskillmaster.com) public data. News from Blizzard's
forums and Wowhead's public feeds.

<a href="https://foreverdb.net">Data from ForeverDB.net</a>
