# Greco Picks — Status

_Last updated: Dec 30, 2026 · Live version: 2.37.0 (app and script)_

Longer history: the handoff doc at https://claude.ai/artifact/94YEva29Nwh7P7NXHV6jyB

## What's working
- Weekly picks: one row per game, tap a team (or "@" for a tie), drafts lock on their own at
  kickoff, lock early to see others' locked picks. Admin can override or enter late picks.
- Pick privacy (2.35.0): you see someone's pick only once you've both locked it, or at kickoff.
- Live scores during games (only while a game is on and the app is open).
- Standings, weekly 👑 Winner / 💩 Bottom card, 💯 perfect weeks, recaps, share picture, Stats
  (Breakdown, Head to head, Fun stats), Wrapped, milestones, holiday headers (Thanksgiving, Christmas).
- Groups with privacy (you only see people who share a group), group photos, avatars.
- Invites: players share links for their own groups; everyone joining waits for Paul's approval.
- Admin tab: People (rename, groups, links, hide, retire, delete), Invites, Groups, Tools.
- Notifications via OneSignal: pick reminders, night before, new week, results, upsets,
  tiebreaker reminders; bounce detection with a one-tap "Fix it".
- Playoffs as their own season, 🏆 regular-season champ (gold ring next season), 🥇 playoff champ,
  Super Bowl props. Tested in simulation only so far.
- One game at a time (playoffs): popup on first open (max 3 asks, last with "Don't ask me again"),
  one card per game, summary to lock, "How'd you like it?", Settings → Picking style. Seeds if ESPN has them.
- Look: Inter font, one text size scale, team-color tint, readable() keeps every team color
  readable; saved team logos so they don't blank on refresh.

## Current task
- None in progress. Last shipped: 2.37.0 "one game at a time" (hidden until Wild Card week is current).
- When Wild Card week opens (~Jan 4): check the popup appears, cards work, and whether seeds show
  (if not, cards show records only; check script property SEEDS_2026 and the Apps Script log).

## Known bugs and open issues
- None open in the app.
- Readability checker always flags the colorful "Wrapped" button; that's a false alarm
  (it can't read the gradient). Checker is a throwaway test script, not in the repo.
- Some phones lag on old versions until opened with internet (Admin → People shows each version;
  "Send update notice" nudges them).
- Players can lock "N picks (1 still open)" and miss a game without noticing (Ryan, Week 15,
  JAX @ HOU). Working as designed; no change approved.

## Next steps (in priority order)
1. Week 18 (early Jan 2027): watch that the 🏆 regular-season champ is named correctly in the
   results push and Stats.
2. First real playoff week (Wild Card): check playoff records are separate, no 👑/💩/💯,
   TBD matchups skipped, week pill names.
3. Week before the Super Bowl: in Admin → Tools → 🏈 Super Bowl answers, check the line,
   likely MVPs and full rosters filled in from ESPN. During the game, check the auto-scored props
   (first score, first score type, halftime leader) and enter coin toss, Gatorade, MVP.
4. After the Super Bowl: confirm the 🥇 playoff champ and "That's a wrap" card.
5. Summer: confirm the season archive runs and the new season starts with no manual rebuild.
