# Research notes (Nov 29 2026)

## Where the prices come from

- TradeSkillMaster publishes free CSV snapshots with no key or sign-in:
  https://tradeskillmaster.com/public-data. For Forever the paths are
  `forever/us/realm/<ruleset>-<faction>/items.csv` and `forever/us/region/items.csv`.
  Confirmed working for `pvp-alliance` and `normal-alliance` on Nov 29.
- The files are current snapshots only. TSM's page says realm data changes every few hours and
  region data daily.
- A public GitHub project already snapshots Normal-Alliance every 5 minutes:
  https://github.com/physixtential/wowforever-tsm-public. Its workflow notes that GitHub only
  starts some scheduled runs, which is why this project uses the always-on Mac mini instead.
- TSM's addon supports Forever (4.15+), and its desktop app supplies Forever prices to the addon.

## Measured cadence (46 Normal-Alliance snapshots, Nov 15-29)

Gaps between new realm snapshots: 3 h (6x), 6 h (16x), 9 h (16x), 12 h (5x), plus one 1 h and
one 7 h. Median 6 h, so about 3 to 4 per day, landing on a 3-hour UTC grid (xx:17 until Nov 17,
xx:25 or xx:26 after). Region snapshots: daily around 08:15 to 09:00 UTC, with two 2-day gaps.

What that means for analysis:
- One 3-hour block per snapshot, so time-of-day uses 8 blocks, not 24 hours.
- Each weekday x block cell gets about 0.4 snapshots per week; the full grid needs ~6-8 weeks.
- Weekday averages (about 3 per weekday per week) and block averages (about 3 per block per
  week) become usable after 1 to 3 weeks.
- `recent` (latest scan only) is the right series for timing; `marketValue` is smoothed.

## The Forever auction house

- No realms: one AH per ruleset and faction per region; the three faction capitals share it.
- Modern AH interface: ore, herbs and cloth sell as commodities (bought by quantity, cheapest first).
- Black Market AH exists (Powderfuse Port); not modeled.

## Disenchanting

- Forever keys outcomes by required level: 1-10, 11-15, ..., 56-60 (wow-professions.com/forever).
- You can disenchant any item from Enchanting skill 1.
- Arcane Salvager: Enchanting 140, from a blueprint (not a trainer), reagents 2 Vision Dust +
  1 Lesser Nether Essence, placed at a campfire; all camp features share a 1-hour cooldown;
  campfires last about 10 minutes (warcrafttavern.com). Its exact effect isn't documented by
  Blizzard. The community sheet this replaces measured, over 7,000+ disenchants, a 50% chance of
  one extra common or uncommon material (dust or essence).
- That sheet covered green armor, required levels 21-60 only, priced mats by hand, and its 51-55
  row skipped the 5% AH cut.

## Snapshot of prices in the demo data (Normal-Alliance, Nov 29, silver)

Copper Ore 0.99, Tin Ore 1.94, Copper Bar 1.02, Tin Bar 1.98, Bronze Bar 1.72, Soul Dust 3.99,
Greater Astral Essence 22.33, Large Glimmering Shard 33.88. Smelting a copper + tin ore pair into
2 bronze bars was worth about 0.48s more than selling the ore raw (both after the AH cut). Coarse Sharpening Stones showed a large markup
over Coarse Stone, but sell only ~90/day region-wide.

## Open questions

- Weapon disenchant odds in Forever (assumed Classic: dust and essence swapped).
- How many disenchants one Salvager placement covers (depends on how long it stays up).
- Whether Forever's AH cut is still 5% (assumed; it's a setting).
