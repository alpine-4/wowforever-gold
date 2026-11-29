# Paste this into Claude Code on the Mac mini

Run Claude Code from the unzipped `wowforever-gold` folder, then paste everything below the line.

---

I'm setting up a WoW Forever gold-making price logger on this Mac mini. This folder has the code
plus a CLAUDE.md with everything from my planning session. Read CLAUDE.md first.

Please do the following, checking with me where noted:

1. Move this folder to `~/wowforever-gold` if it isn't there already. Check prerequisites:
   `/usr/bin/python3` is 3.9+ and has `zoneinfo`, git works, Homebrew is present. Install the
   GitHub CLI with Homebrew if it's missing. Run `gh auth status`; if I'm not signed in, stop and
   tell me to run `gh auth login` myself, then continue after I confirm.
2. Get my GitHub username from `gh api user --jq .login` and put it in `config.json`
   (`github_owner`). Leave the other config values as they are (pvp-alliance, us,
   America/New_York) unless I say otherwise.
3. Ask me to confirm, then create a **public** repo named `wowforever-gold` under my account,
   commit everything to `main` and push. Run `gh auth setup-git` so plain `git push` works.
4. First run by hand: `python3 logger/tsm_logger.py fetch --data-dir ~/wowforever-gold-data`.
   Show me `status.json`. Then run `bash mac-mini/run_logger.sh` once and confirm
   `https://raw.githubusercontent.com/<me>/wowforever-gold/data/history.csv` returns CSV.
5. Install the schedule with `bash mac-mini/install.sh`. Confirm it's loaded
   (`launchctl print gui/$(id -u)/com.wowforever.gold-logger`) and tail the log. Check
   `pmset -g` and tell me if sleep settings could stop it.
6. `pip3 install --user openpyxl`, then rebuild the workbook with my real URL:
   `python3 workbook/build_workbook.py --history ~/wowforever-gold-data/history.csv --out ~/Desktop/WoWForever_Gold.xlsx`
   (with only 1 or 2 snapshots so far, the charts will be mostly empty; that's expected).
7. Finish with a short summary: what's running, where the logs are, and how I refresh the
   workbook in Excel on my PC.

Rules: don't reorder the columns in history.csv (the Excel formulas depend on them), don't
enable the GitHub Actions schedule while the Mac mini job runs, and ask before deleting anything.
