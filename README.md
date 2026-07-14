# calendar-shadow

Mirrors busy time from an employer Google Calendar onto a client Microsoft 365
(Outlook/Teams) calendar as opaque blocks titled **"Busy - Employer"** — no titles,
descriptions, locations, or guests cross the boundary. Designed for a consultant
setup where the client tenant makes all event details public internally and blocks
third-party OAuth apps, so neither event visibility settings nor commercial sync
tools (CalendarBridge, OneCal, Reclaim) are usable.

## How it works

```
Employer Google primary calendar
        │  Google Apps Script (calendar-change trigger + hourly reconcile)
        ▼
Shadow Google calendar: merged "Busy - Employer" blocks only
        │  Power Automate flow inside the client tenant (first-party connectors)
        ▼
Primary Outlook calendar → colleagues see Busy in Scheduling Assistant
```

The shadow calendar is the trust boundary. It contains only block start/end times
and the fixed title, so anything that reads it can leak nothing. Stage 1 runs
serverless in the employer Google account. Stage 2 runs inside the client tenant
using only Microsoft first-party connectors, so no third-party admin consent is
needed.

Behaviour, configurable at the top of `appsscript/Code.js`:

- Only events that show as **Busy** are mirrored. Events marked Free, declined or
  tentative invites, cancelled events, working-location and birthday entries are
  skipped. All-day events count only if explicitly marked Busy (Google defaults
  them to Free).
- Overlapping and back-to-back events are **merged** into single blocks
  (`MERGE_GAP_MINUTES` widens this to also swallow short gaps), which also hides
  your exact meeting structure from the client.
- Rolling window of `DAYS_AHEAD` (default 21) days.
- Blocks have no reminders and are recreated/removed as the source calendar
  changes; the sync is a stateless diff, so it self-heals if you ever edit or
  delete blocks by hand.

## Stage 1 — Apps Script in the employer Google account

Do this once, signed in to the **employer** Google account:

1. Go to [script.google.com](https://script.google.com) → **New project**. Name it
   `calendar-shadow`.
2. Project Settings (gear icon) → tick **Show "appsscript.json" manifest file**.
3. Replace the contents of `appsscript.json` with
   [`appsscript/appsscript.json`](appsscript/appsscript.json) and `Code.gs` with
   [`appsscript/Code.js`](appsscript/Code.js). (Set `timeZone` in the manifest if
   you are not in Europe/London.) Save.
4. In the editor, select the `setup` function and **Run**. Grant the permission
   prompts (calendar access + trigger management, employer account only).

`setup()` installs two triggers (sync on any calendar change, plus hourly
reconciliation), creates the **"Busy - Employer (shadow)"** calendar and runs the
first sync. It is idempotent — re-run it after changing `CONFIG`.

To sanity-check the logic without touching any calendar, run `runTests()` in the
editor; it exercises the merge and filter functions against fixtures.

Prefer working from this repo? `npm i -g @google/clasp`, `clasp login`,
`clasp create --type standalone --rootDir appsscript`, `clasp push` — then run
`setup()` from the editor as above. `.clasp.json` is gitignored.

### Verifying stage 1

Open Google Calendar: the shadow calendar should show one "Busy - Employer" block
per contiguous run of busy events. Check that a Free-marked event produces no
block, back-to-back meetings appear as one block, and deleting a source event
removes its block (instant, or within the hour via the reconcile trigger).

## Stage 2 — Power Automate flow in the client tenant

Do this once on the client laptop, signed in to the **client** Microsoft account.
Power Automate ([make.powerautomate.com](https://make.powerautomate.com)) is
included in most Microsoft 365 licences; the Google Calendar and Office 365
Outlook connectors are both standard tier.

**Preferred: import a proven flow.** Use
[MShekow/ng-outlook-google-calendar-sync](https://github.com/MShekow/ng-outlook-google-calendar-sync),
a maintained Power Automate flow for Google↔Outlook sync. Configure it
**one-way, Google → Outlook**, with the *shadow* calendar (not your real one) as
the source. When the Google Calendar connector asks you to sign in, use the
employer Google account; the grant goes to Microsoft's first-party connector and
covers calendar scope only.

**Or build it manually** — full click-by-click walkthrough in
[docs/stage2-power-automate.md](docs/stage2-power-automate.md). In outline:

1. **Recurrence** trigger: every 15 minutes.
2. **Google Calendar – List the events on a calendar**: calendar =
   `Busy - Employer (shadow)`, window = now → now + 21 days.
3. **Office 365 Outlook – Get events (V4)** on your calendar for the same window,
   filtered to subject `Busy - Employer` (these are the flow-owned events).
4. Diff by start/end: **Create event (V4)** for shadow blocks with no Outlook
   counterpart (subject `Busy - Employer`, Show as = Busy, reminder off, no
   attendees) and **Delete event (V4)** for flow-owned Outlook events with no
   shadow counterpart. Never touch events whose subject differs.

### If the Google connector is blocked (tenant DLP policy)

Fall back to the shadow calendar's **secret ICS address** (Google Calendar →
shadow calendar settings → "Secret address in iCal format") fetched with the HTTP
connector (premium licence required) and parsed in the flow. The secret URL
exposes only the busy blocks; reset it from the same settings page if it ever
leaks. If neither connector route is available, the design needs revisiting —
options get worse from here (e.g. meeting invites), so check licences first.

Note: subscribing Outlook directly to the ICS URL ("Add calendar → Subscribe from
web") shows the blocks to *you* but lands them on an overlay calendar that does
not feed Exchange free/busy — colleagues could still book over you. That is why
the flow writes real events to the primary calendar. The subscription is still a
handy stopgap while setting the flow up.

### Verifying stage 2

After the flow's first run, check the blocks appear on your primary Outlook
calendar, that Show As is Busy, and ask a colleague (or use another mailbox) to
confirm Scheduling Assistant shows you as busy during a block. Then delete a
source event in Google and confirm the Outlook block disappears within two flow
runs.
