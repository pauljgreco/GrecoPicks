# Greco Picks — Project Rules

Greco Picks is a weekly NFL straight-up pick'em for Paul's family and friends. It's a phone app
(installable web app on GitHub Pages) backed by a Google Sheet and Apps Script, built so a small
group can pick winners, see standings and keep every season's history with no upkeep.

**Read these too before changing anything:** ARCHITECTURE.md (how it fits together),
STATUS.md (where things stand), DECISIONS.md (what was chosen or ruled out, and why),
PROGRESS.md (what changed in each version).

## About me
- I'm Paul. I have zero coding experience — I build this by describing what I want.
- Explain things in plain English. No jargon without a one-line explanation.
- Before making changes, tell me your plan and wait for my OK (dry run first).
- Keep changes small: one feature or fix at a time.

## What this app is
- Weekly NFL pick'em: pick the straight-up winner of each game. No spreads, no betting.
- Installable app hosted on GitHub Pages (repo: pauljgreco/GrecoPicks).
- Named "Greco Picks" everywhere — app name, titles, notifications, wording.
- Push notifications go through OneSignal. Don't send too many notifications.

## Game rules (do not change without asking me)
- Picks stay changeable until kickoff, then lock.
- A player can't see someone else's pick for a game until BOTH have locked that pick
  (or the game kicks off). An unlocked pick is a draft and stays private.
- "Tie" is a pickable option (minor/secondary in the UI). A tied game counts as a
  loss for everyone who didn't pick Tie.
- Blank picks stay uncounted until filled. I can mark a blank as "missed" = loss.
- Only I (Paul) can override or enter late picks.
- Records are each person's own weekly and season record — not head-to-head.
- Exception: another person's profile shows a view-only "Head to head" section
  (this season: weeks won, wins when picks differed, picked the same; playoffs separate).
  It never changes records, the leaderboard, crowns or poops.
- Leaderboard for everyone.
- Tiebreaker (total-points guess on the week's last game): regular season 2026 only. None in
  Wild Card–Conference weeks; from the 2027 season, people tied for the week's 👑 all get it.
  The Super Bowl keeps its props + final-score guess. The Tie pick option stays.

## Players and groups
- Players are tagged into groups. One group is "Greco" (never "Greco's").
- "Friends" group is currently Paul and Cash.
- Avatars can be any picture (logos, bands, etc.), not just face photos.
- Last season's regular-season champ keeps a gold outline on their picture through
  the next season. The playoff champ does not carry over that way.

## Who can do what
- Only Paul (admin) manages people: hiding people, names, groups, links, retire/delete.
- Players can invite others with a link for one of THEIR groups (they pick which if
  they're in several), or send Paul a name. Anyone joining by invite link — new
  players and players joining another group — waits for Paul's approval first.
- Anything that can't be undone, or that notifies everyone, asks Paul to confirm.

## Look and feel
- Buttons use one system everywhere: main buttons are full width with the same
  height, corners and text; outlined for second choices; red for can't-undo.
  Only buttons sitting in a row next to a box (or chips) stay compact.
- Settings is a short list; each row opens its own page with "‹ Settings" back.
- Picks screen: one row per game (tap a team; tap the "@" between teams for a tie).
  Others' picks show as small pictures only after you lock or the game starts.
  Finished time slots fold to one line. Live scores refresh about once a minute,
  but ONLY while a game is being played and someone has the app open.
- Once a team is picked, the other team's whole box gets a gray see-through layer
  (both boxes for a Tie pick). Both boxes are always the same size.
- Picked team box: 30% team-color tint with a 2.5px team-color outline (Paul chose this over a solid fill).
  Midnight Green stays green in dark mode (not silver).
- Type: Inter font (self-hosted in fonts/), one size scale (11/13/14/16/18/22px; big numbers
  untouched), three weights (400/700/800). Page background has a faint wash of the team color.
- Readability: every piece of text must be easy to read (4.5:1 contrast) in light and dark.
  Team colors are nudged automatically (readable() in index.html) when they'd be too light/dark.
  Only check Default and the Eagles colors when testing — Paul doesn't want time spent on other teams.
- Last week's 👑 Winner / 💩 Bottom: a big card at the top of Picks until the next
  week's first kickoff, then a slim one-line version for the rest of that week.

## Seasons
- Only the current week's schedule is loaded (or auto-updates).
- Must carry over every season with no manual rebuild.
- NEVER lose pick history. Every pick and stat is kept season to season.
- Playoffs are tracked separately from the regular season: no weekly crowns,
  poops, or 100s in the playoffs. The Super Bowl gets extra props.

## Working rules
- App version and script version numbers must ALWAYS match. Bump both together.
- I approve all user-facing wording before it goes live. Show me the exact text.
- Commit with a clear one-line message describing what changed and why.
- If a decision gets made during a session that future sessions need to know,
  add it to this file before we finish.

## Tech stack
- App: one file, `index.html` (plain HTML/CSS/JavaScript, no framework, no build step).
  `sw.js` = service worker (offline cache + OneSignal). `config.js` = backend address.
- Backend: Google Apps Script (`script/Code.gs`, JavaScript V8) bound to the "Greco Picks" Google Sheet.
- Data: the Google Sheet tabs (see ARCHITECTURE.md). Script properties for small settings.
- Push: OneSignal Web Push SDK v16. Scores/schedule: ESPN's public scoreboard feed.
- Deploys: GitHub Actions (clasp 2.4.2) + GitHub Pages. Font: Inter (self-hosted).

## Coding standards
- Keep it one app file and one script file; no new frameworks, libraries or build tools.
- Match the existing style: short helper functions, server helpers end in `_`, app storage
  keys start with `nflpicks_`, CSS uses the existing variables (--accent, --ink, --muted, …).
- New Sheet columns go at the END of a tab only (code writes some columns by number).
- Every change bumps APP_VERSION and SCRIPT_VERSION together: patch for fixes/wording
  (2.36.1), minor for features (2.37.0). Keep the line format `APP_VERSION = 'x.y.z'`.
- Preview on a branch with phone-size screenshots (light + dark when it's visual) before main.

## Hard constraints (never)
- Never merge to main / go live without Paul saying so ("live", "go live", "yes" to going live).
- Never send notifications on Paul's behalf, and never add new notification types without asking.
- Never paste or commit secrets: OneSignal REST key, CLASPRC_JSON, anyone's player key or link.
- Never delete or rewrite pick history, records, tiebreakers, props or champs.
- Never change a game rule above without asking.
- No betting lines or spreads anywhere.

## Keep the project notes current
After every change that goes live, update in the same session:
- STATUS.md (what's working, current task, known bugs, next steps)
- DECISIONS.md (any choice Paul made or ruled out, with the why)
- PROGRESS.md (a new entry at the top for the version, using its template; skip doc-only changes)
- ARCHITECTURE.md (if files, data, routes or services changed)
- this file (if a rule changed), plus the handoff doc linked in STATUS.md.
CONTEXT_PACK.md (all notes in one file) rebuilds itself on GitHub when any note changes; never edit it by hand.
