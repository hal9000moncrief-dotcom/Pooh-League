# 2026–27 Pooh League rollover — review candidate
Prepared January 1, 2027. Hal approved publication and live scoring.

## What changes
- Home links to `docs/regular-2026-27/`, explicitly separate from the preserved `docs/regular-2025-26.html` archive index. The original 2025–26 HTML, Finals PD1–19, spreadsheet exports, roster inputs, schedule, team pages, and today's pages stay byte-for-byte at their original URLs. Preseason is unchanged. Existing direct bookmarks to last season remain historical; new scoring pages are under `/regular-2026-27/`.
- New input files are in `app/regular-2026-27/`: ByCoach.xlsx (84 drafted players), rosters.xlsx (242 distinct entries including undrafted), PD.xlsx (19 final dates), play_dates.json (144 scheduled matchups). The schedule view derives from the post-draft Schedule tab. One same-school undrafted alias "Mark Mitchell" was merged into drafted "Mark Mitchell Jr." to match the existing name-normalization rule. The seven previous-season display names are retained provisionally; review any renames.
- Today/Final player and owner files, standings, team pages and stat pages write only to the 2026–27 directory. Categories derive from the same finalized player snapshots instead of re-fetching ESPN.
- Regular runs retain Central date handling; off days skip entirely. Midweek groups accumulate the first and second days. Finals require the last date of the mapped PD, all five starters for each owner, all expected games marked final, player statistics for both teams, and team point reconciliation. Incomplete lineup scores show Pending, not zero. Final lineup workbook is retained per PD and reused on historical rerun. A manually corrected historical lineup can be supplied by updating that PD's archived workbook before rerun.
- Existing Pooh formula unchanged. Normalization remains name-based; athlete-ID migration is a future improvement.

## PD1 readiness
Six submitted lineups were imported (Booz, Clay, Hal, Mark, Ron and Tar). CDL's actual lineup was not found in the checked mail as of 5:43 p.m. CST on Jan 1. CDL Started values are blank. **Do not infer starters from draft order, previous season, or projected scores.** Enter CDL's confirmed lineup before Final; review all 35 starters. Live scoring may run with pending lineups.

## Tests
- All 19 dates resolved by original PD resolver; the 19 groups account for all 144 SEC matchups.
- ESPN school schedules agree with all 144 matchups after recognizing nine TBD tipoff placeholders as advertised Eastern dates, not a prior Central day. PD1 scoreboard contained all eight expected games and no January 1 games; a real pregame Normal run captured no player stats, correctly.
- Tested real completed ESPN boxes: Texas 97–66 East Texas A&M and Florida 77–48 LIU; parsed player points reconciled to both teams, and final status recognized.
- Five local regression tests: schedule mapping/off days, TBD timezone, pending-lineup handling, block premature/missing/incomplete final games, and successful simulated final with seven 55-point owner totals and real summary builders, stat pages, team pages, and historical lineup replay. Simulated scores were isolated in a temporary directory and no simulated finals are shipped.
- Site link check and old-season byte comparison; no live deployment or GitHub Actions run tested.
- Existing scoreboard feed can delay or omit data; the final guard intentionally fails closed if a game/box is missing. Recheck date groups if a game is rescheduled.
- Review local static pages at `docs/index.html` in the included repo snapshot. The review was approved for publication on January 1.

## Apply after approval
Base commit: 575b003b7ba66fe214a776f6139541fc229848ce. The accompanying binary Git patch is relative to that exact commit. Review latest main and merge any subsequent preseason updates before applying. Enable the workflow only after the season files are committed on main. No DNS changes required.

## Lineup submissions and eligibility
`app/regular-2026-27/SubmittedLineups/PDn.xlsx` contains the confirmed submissions for that play date. The scorer uses the finalized archive if one exists, otherwise that play date's submitted workbook; when none exists all owners remain pending. Earlier play dates' starters do not carry over automatically. The master ByCoach workbook remains the roster reference. Build or revise a submission with `python app/build_lineups.py --pd N --owner OWNER --players "Name 1" "Name 2" "Name 3" "Name 4" "Name 5"`. Player names must match the owner's roster. The command updates both the stable play-date page and the latest submitted play date's current lineup page; commit the updated submitted workbook and generated HTML together. The command reports any player whose school has no game in the play date and any lineup with fewer than two guards or two forwards (centers count as forwards). The submitted names are preserved as given, even when a rule issue is flagged; notify the commissioner privately. Do not change a finalized play date without explicit instructions.
