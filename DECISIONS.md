# Greco Picks — Decision Log

Choices Paul made or ruled out, and why. Don't suggest undoing these without asking him.
Newest first within each section.

## How it's built
- **Installable web app (PWA), not a native iOS/Android app.** Works on every phone from one
  link, no app store, and updates reach everyone automatically.
- **Google Sheet + Apps Script as the backend.** Free, Paul can see and fix the data himself,
  and it's plenty for ~20 people with a 30-minute refresh.
- **One app file, one script file, no framework or build step.** Keeps deploys simple and lets
  any session read the whole thing.
- **Push to main deploys everything (GitHub Pages + clasp Action to the same deployment).**
  The app's backend address never changes.
- **OneSignal for push.** Free web push that works on iPhone home-screen apps.
- **Never trust OneSignal's send reply alone** for "notifications broken"; confirm the phone is
  linked first (it falsely flagged Paul for weeks).
- **Keep every season's data forever;** old seasons move to archive tabs, never deleted.

## Game rules
- **Tiebreaker only in the 2026 regular season (2.36.1).** It can't matter in Wild Card–Conference
  weeks (no weekly crowns), and Paul wants it simple from 2027: tied for the week = everyone gets 👑.
  The Tie pick option stays.
- **Straight-up winners only; no spreads or betting lines anywhere.** It's a family game.
- **Unlocked picks stay private until that person locks or kickoff (2.35.0).** An unlocked pick
  is a draft they might change; Paul's dad didn't want his drafts visible.
- **Drafts still count and lock on their own at kickoff.** Nobody loses a game for forgetting to lock.
- **Tie is pickable but minor** (tap the "@"). A tie is a loss for anyone who didn't pick Tie.
- **Blank picks stay uncounted until Paul marks them "missed".**
- **Playoffs are their own season:** no weekly 👑/💩/💯; the regular-season 🏆 champ keeps a gold
  ring next season, the playoff 🥇 champ doesn't.
- **Head to head is view-only on profiles;** records stay each person's own.

## People and access
- **Only Paul manages people** (hide, names, groups, links, retire, delete). Players can invite
  for their own groups or send Paul a name.
- **Everyone joining by invite waits for Paul's approval,** including existing players joining
  another group.
- **Players only see people who share a group with them.**
- **Anything that can't be undone, or notifies everyone, asks Paul to confirm.**

## Look and feel
- **One game at a time is playoffs-only for now (2.37.0),** a trial: everyone tries it once, then keeps
  it or goes back to the list. Popup asks at most 3 times. Decide after the playoffs whether to keep it
  for the regular season.
- **Seeds come only from ESPN (games, then standings); otherwise records only.** No new outside service
  for one label, and nothing breaks if seeds are missing.
- **✏️ stays as the "picked, not locked yet" icon (2.36.0);** Paul chose fixing the wording over
  switching to ✓, so the icon matches everywhere.
- **Picked team box: 30% team-color tint + thick outline (2.34.0),** chosen over a solid fill:
  solid was bolder but too heavy across a full week of picks.
- **Midnight Green stays green in dark mode,** not Eagles silver (silver looked like the grayed-out team).
- **Inter font + one size scale + faint team-color background (2.33.0, "Option B").**
- **All text must pass 4.5:1 contrast; team colors auto-adjust (readable()).** Test only Default
  and the Eagles colors; Paul doesn't want time spent on other teams.
- **Unpicked team gets a gray layer over its whole box;** both boxes always the same size.
- **Every logo in the same white round badge,** so wide and square logos match.
- **Winner / Bottom card big until the next week's first kickoff, then a slim line.**
- **"@" between teams is the tie button,** not a separate Tie button.
- **One button system** (full width, same size; outlined for second choices; red for can't-undo).
- **Settings is a short list;** each row opens its own page.

## Notifications
- **Keep volume low:** reminders max one per person per day; new-week alert only 9 AM–9 PM ET
  and only if they have picks to make; no new types without asking.
- **Phone only;** computers don't prompt for notifications (they get a QR code instead).

## Ruled out (don't bring back without asking)
- Streaks ("dumb"), emoji reactions, locking themes, a tiebreaker note in the recap.
- 👑/💩 counts next to names (they have their own columns).
- "No thanks" on day one of prompts; scary "Force update" wording; "Lock these 1".
- Home/away splits and the old Splits table; Favorites stat.
- Live scores refreshing all week (only during games, and only with the app open).
