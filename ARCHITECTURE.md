# Greco Picks — Architecture

## Directory structure

```
index.html              The whole app: HTML, CSS and JavaScript in one file. Holds APP_VERSION.
sw.js                   Service worker: offline cache (nfl-picks-vN), saved team logos
                        (greco-logos-v1), and the OneSignal push worker import.
config.js               window.NFL_PICKS_API = the Apps Script /exec web-app address.
manifest.webmanifest    Install info (name, icons, colors) for "Add to Home Screen".
icon*.png, icon.svg     App icons.
fonts/inter.woff2       Inter font (self-hosted, cached offline).
logos/                  Extra theme logos (Eagles looks: Kelly, Kelly White, bee, etc.).
push/                   OneSignal worker file.
diag.html               Notification check page (pauljgreco.github.io/GrecoPicks/diag.html).
script/Code.gs          The whole backend (Apps Script). Holds SCRIPT_VERSION.
script/README.md        Backend notes.
.github/workflows/
  deploy-script.yml     On push to main touching script/Code.gs: clasp pull → replace Code.js →
                        clasp push --force → clasp deploy to the SAME deployment (same /exec URL).
  version-check.yml     Fails if APP_VERSION and SCRIPT_VERSION differ.
  context-pack.yml      Rebuilds CONTEXT_PACK.md when a project note changes
                        (script: .github/scripts/build_context_pack.py).
CLAUDE.md / AGENTS.md   Rules and start-here notes for AI assistants.
ARCHITECTURE.md, STATUS.md, DECISIONS.md, PROGRESS.md   These project notes.
CONTEXT_PACK.md         All notes in one file (built automatically; don't edit).
```

Pushing to `main` deploys everything: GitHub Pages serves the app; the Action deploys the script
(~1 minute). Phones pick up the new app on their next open with internet (network-first worker,
auto-update once per version).

## Data flow

```
Phone (index.html) ──GET ?api=<route>&k=<player key>&…──▶ Apps Script doGet / doPost
        ▲                                                     │ reads/writes
        └──────────── { ok, data } or { ok:false, error } ────┤
                                                              ▼
                                                   Google Sheet "Greco Picks"
ESPN scoreboard ──▶ refreshGames (every 30 min trigger) + liveTick_ (during games, via getState)
                     → upsert Games → grade Picks → rebuild Records → notifications_ → OneSignal
```

- Each player opens a personal link `AppURL?k=<32-hex key>`; the app remembers it.
  Player IDs are P1, P2… (P1 = Paul, the admin). Push identity is `gp_<ID>`.
- `state` is the main call: the week's games, your picks, others' picks (only what you're allowed
  to see — see `gameView_` / `shows()`), standings, people you share a group with, version.
- Privacy: non-admins only receive people who share a group with them (`canSee_`).
- Live scores: while a game is on and the app is open, the app re-asks `state` every 60 s;
  the server refreshes ESPN at most every 90 s while live (`liveTick_`, cached).
- App-side cache: `nflpicks_*` keys in localStorage (sign-in key, last state, theme, team colors,
  avatars, tips seen, etc.).

## Google Sheet tabs (the database)

The script creates missing tabs itself. **Columns are written by number — add new ones at the end.**

| Tab | Holds |
|---|---|
| Settings | AdminPlayer, AppURL, OneSignalKey (secret), WebAppURL, LiveVersion, LiveSince |
| Players | 1 ID · 2 Name · 3 Key · 4 Link · 5 Active · 6 Remind · 7 NewWeek · 8 Results · 9 Evening · 10 Groups · 11 Hidden · 12 Upsets · 13 LastSeen · 14 AppVersion · 15 Device · 16 Notifications · 17 NotifIssue · 18 Avatar · 19 Team · 20 Pending |
| Games | GameID, Season, SeasonType (2 reg / 3 playoffs), Week, Kickoff, teams, logos, scores, Status, Detail, Winner, records |
| Picks | GameID, Season, SeasonType, Week, Player, Pick, PickedAt, Override, Result, Locked (time, blank = draft) |
| Records | Per-week records per player (rebuilt by rebuildRecords_) |
| Tiebreakers | Weekly last-game total-points guesses |
| Props | Super Bowl props answers (never archived) |
| Groups | Group, Avatar |
| Invites | Invite links (7-day for players), with By (who made it) |
| Requests / Issues | Add-a-player requests; "Report a problem" reports |
| Notifications | Log of every push sent and OneSignal's reply |
| Games Archive / Picks Archive | Prior seasons, moved each summer (still read by Stats) |
| Preview / Reactions | Dry-run output / unused |

Script properties: SEEDS_<season> / SEEDS_TRY_<season> (playoff seeds), SHEET_ID, CURRENT_WEEK (season\|type\|week), LAST_NEW_WEEK, NOTIFIED (sent-push
keys, de-dupes), ARCHIVED_YEAR, MILESTONES, CHAMPS_<season>, SB_CONF_/SB_AUTO_/SB_ROSTER_<season>.

## Server routes (`?api=`)

Players: state, pick, lock, tiebreak, props, history, prefs, rename, team, avatar (POST), avatars,
invite, invites, join, joininfo, joinme, request, report, testme, pushok.
Admin only: admin (override a pick), people, addperson, adminname, newlink, groups, groupav (POST),
hide, active, delete, nudge, resolve, resolvejoin, updnotice, sbadmin, sbroster.

Editor-only functions (run in the Apps Script editor): setup, dryRunPreview, refreshGames,
installTriggers, showLinks, rotateKeys, testFeeds, testPush.

## Key dependencies

- **Google Sheets + Apps Script** (Paul's Google account, greco.paul.j@gmail.com). Script ID and
  deployment ID live in `deploy-script.yml`. Repo secret `CLASPRC_JSON` = clasp login.
- **GitHub Pages** (pauljgreco/grecopicks, branch main) hosts the app.
- **ESPN** public scoreboard/summary feeds (schedule, scores, records, Super Bowl data) and
  team logos from a.espncdn.com (saved on the phone by the service worker).
- **OneSignal** web push (app id in index.html/diag.html; REST key only on the Settings tab).
  iPhone push needs "Add to Home Screen" and iOS 16.4+.
