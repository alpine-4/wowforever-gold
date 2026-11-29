# wowforever-gold

Price history and gold-making calculators for **WoW Forever** (Alliance, PvP ruleset, US).

- **Logger** (`logger/tsm_logger.py`): saves every new TradeSkillMaster snapshot of the
  pvp-alliance auction house and the US region, and builds `history.csv` with a detrended price
  index for weekday and time-of-day analysis. Python standard library only.
- **Mac mini runner** (`mac-mini/`): launchd job, every 10 minutes, publishes the data to this
  repo's `data` branch.
- **Workbook** (`workbook/build_workbook.py`): Excel file with Prices, Disenchant profit,
  Crafting profit, Trends and Timing tabs, fed by Power Query from the `data` branch.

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

Prices from [TradeSkillMaster](https://www.tradeskillmaster.com) public data.
