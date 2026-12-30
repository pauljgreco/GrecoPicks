# Greco Picks — Progress Log

How the app got to where it is: one entry per version, newest first. Add the entry in the same
change it describes. Skip doc-only changes. Log a failed attempt only if it taught something.

**Template**

```
## x.y.z — Mon DD, YYYY
- Changed: what's different, in plain language
- Touched: files / areas
- Tests: what was checked and how
- Notes: gotchas, anything a future session should know
```

There are no automated tests in the repo. "Tests" means the checks run before going live:
phone-size screenshots of mock data in light and dark, page-error checks, and small one-off
scripts (for example, the readability checker or a logic test of a server function).

## Milestones

| Phase | Versions | When |
|---|---|---|
| Core game, deploy pipeline, groups, nudges | up to 2.6 | Oct 2026 |
| Wrapped, upsets, themes, recaps, notifications tuned | 2.7 – 2.14 | Oct 2026 |
| Lock-in picks + time slots, share picture, auto-update | 2.15 – 2.20 | Nov 10–18 |
| Avatars, invite links, group privacy, profiles | 2.21 – 2.26 | Nov 18–19 |
| Admin tab, playoffs, Super Bowl props, holidays, header | 2.27 – 2.29 | Nov 24–30 |
| Big tidy-up: Settings, access, buttons, Picks rows | 2.30 – 2.32 | Dec 16 |
| Look and readability, pick privacy, logo fix | 2.33 – 2.36 | Dec 16–22 |

---

## 2.37.0 — Dec 30, 2026
- Changed: "one game at a time" picking for the playoffs. Switches on by itself when a playoff week is
  the current week (same moment as the new-week push). First open: popup "Let's try it" (no skip);
  quitting early re-asks, up to 3 times, the 3rd with "Don't ask me again". After finishing once:
  "How'd you like it?" keep / back to the list. Settings → Picking style; "Make your … picks" button
  on Picks. No tie button in the playoffs (games can't tie). Seeds on cards when ESPN has them.
- Touched: index.html (flow*, #flowSheet, #flowAsk, Settings pstyle page, CTA in slotsView);
  Code.gs (seed collection in parseGames_, updateSeeds_ / seedsFromStandings_ / seedOf_,
  seed on away/home in gameView_). Script properties SEEDS_<season>, SEEDS_TRY_<season>.
- Tests: fake-server run of the whole flow (6 games, lock, keep-it, 3 re-asks then stop, Settings,
  CTA, regular season shows nothing); seed paths (game data, standings, none, ESPN down).
- Notes: couldn't confirm ESPN puts seeds on games — verify on real Wild Card data. localStorage:
  nflpicks_pstyle, nflpicks_flowtried, nflpicks_flowpop, nflpicks_flowstop.

## 2.36.1 — Dec 30, 2026
- Changed: tiebreaker −/+ saves on its own (no Save button; a refresh can't undo the number);
  −/+ counts from the 45 shown in an empty box. No tiebreaker in Wild Card–Conference weeks.
  From 2027, ties for the week's 👑 are shared. Help answer changes on its own when it's off.
- Touched: Code.gs (`tbOn_`, `tbWeekly_`, `tiebreakView_`, `crown_`, reminders, `tbWeekly` in state);
  index.html (`tbSoon`, `saveTb`, `tbInput`, Help `faqTb`/`faqTbOff`, Getting started list).
- Tests: logic test of `tbOn_` and `crown_` (2026 decided vs 2027 shared); fake-server test of the
  box: 5 fast taps + a forced refresh → shows 50, saved once.
- Notes: the old −/+ only changed the screen until Save, and any refresh reset it — that was the
  "glitchy" feel. Sheet check (Wks 7–17): 5 ties for first, tiebreaker decided 4 (2 by real guesses).
  When testing with a fake server, block the service worker or it reloads the page mid-test.

## 2.36.0 — Dec 22, 2026
- Changed: ✏️ now clearly means "picked, not locked yet" (Group table note and tooltip, the line
  under each game, Help). Paul kept the pencil instead of switching to ✓.
- Touched: index.html (wording only); version bump in Code.gs.
- Tests: page loads with no errors; Group note text checked.
- Notes: came from a report that Ryan's and Jess's picks looked missing. The sheet showed Ryan
  never picked JAX @ HOU (locked 15 of 16) and Jess's pick was unlocked, so nothing was lost.

## 2.35.0 — Dec 16, 2026
- Changed: you only see someone's pick once you've both locked it, or at kickoff (rule change
  Paul approved). Team logos are saved on the phone so they stop blanking on refresh.
- Touched: Code.gs `gameView_` (new `shows()` helper); sw.js (logo cache `greco-logos-v1`,
  app cache v9); index.html (game-row logos no longer lazy-loaded).
- Tests: logic test of `gameView_` (locked/unlocked/after kickoff); fake-network test of the
  logo cache (3 loads = 1 download); mock pages load with no errors.
- Notes: the first version of `shows()` crashed for a player with no pick after kickoff; the
  test caught it before going live. Logo cache survives app updates on purpose.

## 2.34.0 — Dec 16, 2026
- Changed: picked team box gets a deeper team-color tint and thicker outline. Midnight Green
  stays green in dark mode (was silver). Team color changes now reach every phone automatically.
- Touched: index.html (`.side.on` style, Eagles Midnight theme colors, startup color refresh).
- Tests: readability check on Default and Eagles colors; full-week screenshots light/dark.
- Notes: Paul compared 4 styles, then tint vs solid over a full week; solid was too heavy.

## 2.33.0 — Dec 16, 2026
- Changed: Inter font, one text-size scale, three weights, faint team-color page background,
  soft card shadows. Every piece of text now passes the readability standard; team colors that
  are too light or dark get nudged automatically.
- Touched: index.html (CSS, `readable()` and `--accent-ink`), fonts/inter.woff2, sw.js (cache v8).
- Tests: readability checker over every screen, light and dark (first all teams, then
  Default + Eagles only per Paul).
- Notes: the first checker runs didn't actually switch team colors on — always confirm a theme
  really applied before trusting a screenshot. Gold teams (Packers, Steelers) had unreadable
  yellow links even before this change. The "Wrapped" button is a known false alarm.

## 2.32.0 — Dec 16, 2026
- Changed: last week's 👑 Winner / 💩 Bottom card at the top of Picks (big until the next
  kickoff, then a slim line). Gray layer over the whole unpicked team box.
- Touched: index.html (`podium()`, picks row styles).
- Tests: mock weeks (before, live, final, all set) light/dark screenshots.

## 2.31.0 – 2.31.1 — Dec 16, 2026
- Changed: Picks screen is one row per game (tap a team, "@" for a tie), quiet week summary,
  finished time slots fold up, who-picked only after kickoff, every logo in the same round badge,
  live scores refresh every 60 s only during games.
- Touched: index.html (`gameRow`, slots, live polling); Code.gs (`liveTick_`).
- Tests: realistic Week 15 mocks in four states; Super Bowl mocks.
- Notes: Super Bowl slot must stay open after the game so props results stay visible.

## 2.30.0 — Dec 16, 2026
- Changed: Settings is a short list of pages; team colors as a logo grid; hiding people is
  admin-only; players can invite for their own groups; everyone joining waits for approval;
  one button system across the app.
- Touched: index.html (Settings pages, invite page, waiting screen, buttons); Code.gs
  (`playerInvite_`, join approval, Players col 20 Pending, Invites "By" column).
- Tests: access audit of every server action by role; screenshots of each page.

## 2.29.0 – 2.29.4 — Nov 24–30, 2026
- Changed: GRECO PICKS title row, Thanksgiving/Christmas themes, new header layout, admin can
  rename anyone and edit groups with chips, confirm sheet for risky actions, head-to-head on profiles.
- Touched: index.html (header, holidays, admin people); Code.gs (`adminRename_`).

## 2.26.0 – 2.28.1 — Nov 19–24, 2026
- Changed: notifications phone-only; admin delete; Admin tab; bigger tiebreaker; playoffs as
  their own season; 🏆/🥇 champs; Super Bowl props; Stats Breakdown, Head to head, Fun stats.
- Notes: playoffs and props only tested in simulation so far (see STATUS.md next steps).

## 2.21.0 – 2.25.2 — Nov 18–19, 2026
- Changed: avatars (photo, emoji or team logo), invite links, profile page, team names,
  group photos, group privacy (you only see people who share a group).
- Notes: OneSignal's send reply falsely flagged Paul's phone for weeks; fixed in 2.25.2 by
  double-checking the phone is linked before flagging "needs a fix".

## 2.15.0 – 2.20.0 — Nov 10–18, 2026
- Changed: lock-in picks with time slots, share standings picture, ▲▼ movement and
  👑/💩/💯 columns, one-page recap, install steps, auto-update to the newest version,
  update notice, bounced-notification detection with "Fix it".

## 2.9.9 – 2.14.1 — Oct 25–27, 2026
- Changed: fewer notifications, request-a-player, What's new card, streaks removed, recaps
  for every week, results push opens the recap, Manage people activity, next week opens early.

## Up to 2.8 — Oct 2026
- Changed: the core game, deploy pipeline, groups, hide/retire, nudges, Wrapped, upset alerts,
  team themes, light/dark, confetti, Monday tiebreaker, milestones, offseason archive.
