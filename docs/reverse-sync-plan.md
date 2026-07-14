# Plan: reverse direction (Outlook → Google)

Status: planned, not built. Written 2026-07-14.

## Context

The forward sync (employer Google → client Outlook) is built, verified, and
published. The reverse is the mirror image: busy time from the client Outlook
calendar should appear on the employer Google calendar as opaque
"Busy - Client" blocks, so employer colleagues see Busy.

Decisions already made:
- Employer colleagues must see Busy in Google "Find a time" / appointment
  scheduling. Google free/busy lookup by email reads only the **primary**
  calendar, so the blocks must land on the Google primary — a secondary
  calendar isn't enough. This forces an Apps Script stage, exactly like the
  Outlook side forced the Power Automate stage in the forward direction.
- Only Outlook events with Show As = **Busy** count. Tentative, Free, Working
  Elsewhere, and Out of Office are skipped.

Same constraints as before: nothing third-party in the client tenant (the two
existing first-party connector connections are reused, no new consent), and
the repo stays generic with `<YOUR_...>` placeholders.

## Architecture (mirror of the forward design)

```
Client Outlook primary calendar
        │  NEW Power Automate flow in the client tenant (every 15 min)
        ▼
Second shadow Google calendar: "Busy - Client (shadow)" — start/end times only
        │  Apps Script (calendar-change trigger on the shadow + hourly reconcile)
        ▼
Google primary calendar: merged "Busy - Client" blocks → colleagues see Busy
```

The second shadow calendar keeps Power Automate dumb (no merging or diffing in
PA expressions, which lack sort) and lets Apps Script reuse the proven
`mergeIntervals` + stateless-diff logic where it's easy to test.

### Loop prevention (the one genuinely new problem)

Each primary calendar now contains the other side's blocks, so both directions
must exclude the other's block title or every block echoes back and forth:
- Forward Apps Script `isBusyEvent()` additionally skips events whose summary
  equals the client block title ("Busy - Client") — they live on Google
  primary.
- Reverse PA flow excludes Outlook events whose subject equals the forward
  `BLOCK_TITLE` ("Busy - Employer") — they live on Outlook primary.
With both exclusions the system is a fixed point: each real meeting produces
exactly one block on the other side and nothing else.

### Avoiding transient gaps on the Google primary

The forward flow's delete-then-recreate is fine because it writes directly to
the final calendar. Here the Apps Script trigger fires on shadow-calendar
changes, so a delete-then-create flow would expose an empty shadow mid-run and
briefly wipe the primary blocks every 15 minutes. Fix: the reverse flow
**creates first, then deletes stale blocks** (identified by a per-run marker in
the event description, e.g. the trigger timestamp — the Google connector's
Create event has a Description field and List events returns it). Mid-run the
shadow only ever over-states busy (old + new blocks overlap), and overlapping
intervals merge to the same result, so the primary diff never flaps. If the
marker approach fights the connector during the build, fall back to
delete-then-create and accept brief churn that self-corrects on the next
trigger; decide during verification.

## Stage A — new Power Automate flow (client tenant)

New scheduled flow `shadow-sync-reverse`, every 15 minutes, reusing the two
existing connections:

1. **Office 365 Outlook → Get calendar view of events (V3)** on `Calendar`,
   window `utcNow()` → `addDays(utcNow(), 21)`. Calendar view expands
   recurring events (Get events V4 does not).
2. **Filter array**: keep `showAs eq 'busy'`, drop
   `subject eq '<YOUR_BLOCK_TITLE>'` (the forward flow's blocks) and cancelled
   events. Done in-flow rather than OData because Graph calendarView $filter
   support on showAs is unreliable.
3. **Apply to each → Google Calendar: Create event** on the
   `<YOUR_CLIENT_SHADOW_CALENDAR>` calendar: fixed title, start/end normalised
   to UTC, description = this run's marker. No other fields — the shadow is
   the trust boundary and carries times only.
4. **Google Calendar: List events** on the shadow (window as above), then
   **Apply to each → Delete event** for every event whose description is not
   this run's marker.

Deliverables: `docs/reverse-power-automate.md` (manual walkthrough, mirroring
`docs/stage2-power-automate.md`) and `docs/reverse-flow-clipboard.json`
(pasteable Scope). Exact Google-connector operation IDs and parameter keys
(`ListEvents`/`CreateEvent`/`DeleteEvent` or similar) and the Outlook
`GetEventsCalendarViewV3` ID must be pulled from the Microsoft connector
reference pages during implementation, as was done for the forward flow. Same
for the exact datetime-normalisation expression (V3 returns UTC-naive strings;
validate the `formatDateTime` form against a real run).

Known limitation carried over: all-day Outlook events (date-only) are
documented as unsupported until needed, matching the forward flow.

## Stage B — Apps Script extension (`appsscript/Code.js`)

Reuses `mergeIntervals`, `listEvents_`, `shadowKey_`, and the diff pattern
unchanged. Changes:

- `CONFIG` gains a `CLIENT` sub-block: `SHADOW_CALENDAR_NAME:
  'Busy - Client (shadow)'`, `BLOCK_TITLE: 'Busy - Client'`, reusing
  `DAYS_AHEAD`/`MERGE_GAP_MINUTES`.
- Generalise `getOrCreateShadowCalendar_()` to take (name, scriptPropertyKey);
  second property `CLIENT_SHADOW_CALENDAR_ID`. Keep the CalendarList
  soft-delete check as is.
- New `syncFromClient()`: lock (same LockService), read the client shadow's
  events in the window, merge intervals, then diff against the **primary**
  calendar — considering as flow-owned ONLY events whose summary equals
  `CLIENT.BLOCK_TITLE`. Everything else on the primary is untouchable; the
  delete branch must be inside that title guard (this is the safety-critical
  line — the forward sync owns its whole shadow calendar, this one shares the
  primary with real events).
- `isBusyEvent()` gains the echo guard: summary equals `CLIENT.BLOCK_TITLE` →
  false (pure function, add fixtures to `runTests()`).
- `setup()` additionally: remove old `syncFromClient` triggers, create the
  client shadow calendar, install `forUserCalendar(clientShadowId)
  .onEventUpdated()` → `syncFromClient` plus an hourly `syncFromClient`
  reconcile, and run it once. Still idempotent.
- Blocks created on primary: title only, `transparency: 'opaque'`, reminders
  off — same resource shape as forward.

## Docs

- `README.md`: diagram becomes bidirectional, add reverse-stage setup section,
  explain the two title exclusions (and that both titles must be distinct and
  match their respective flow/script config), one line noting this also moves
  client availability times (no detail) into employer systems — check
  policies.
- Fix any forward-doc references that assume one shadow calendar.

## Verification

1. `runTests()` in the editor: new fixtures for the echo guard pass.
2. Stage A: after the flow is built and run, check the client shadow calendar
   contains sanitised blocks matching real client meetings, with the forward
   blocks excluded.
3. Stage B: after re-running `setup()`, check the Google primary for merged
   "Busy - Client" blocks; delete/decline a client meeting and confirm the
   block disappears within ~15 min + trigger.
4. Loop check: confirm Outlook gains no forward blocks over client meetings
   and the Google primary block count is stable across several cycles.
5. Ask an employer colleague (or use Find a time from another account) to
   confirm Busy shows during a client meeting.
