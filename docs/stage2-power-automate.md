# Stage 2: Power Automate flow (manual build)

Shortcut: [stage2-flow-clipboard.json](stage2-flow-clipboard.json) contains all four
steps as a single pasteable scope. Create the Office 365 Outlook and Google Calendar
connections first (Connections → New connection), make a Scheduled cloud flow
(15 min), then in the designer open the **My clipboard** tab of the add-action panel
and press Ctrl+V with the file contents in your clipboard (classic designer; in the
new designer use right-click → paste). Fix any connection warnings on the pasted
actions, save, test. Operation IDs and parameter keys are from the Microsoft
connector references. Before pasting, replace the two placeholders in the JSON:
`<YOUR_BLOCK_TITLE>` (in two places — must match `BLOCK_TITLE` in the Apps Script
`CONFIG`, e.g. `Busy - Acme`) and `<YOUR_SHADOW_CALENDAR_ID>` (Google Calendar →
shadow calendar settings → "Integrate calendar" → Calendar ID, ends in
`@group.calendar.google.com`). If the Create event card pastes with empty fields
or "Show as" rejects `busy`, re-enter those from the steps below.

Runs inside the client Microsoft 365 tenant on first-party connectors only.
Design: each run deletes all flow-owned future blocks and recreates them from the
shadow calendar. Simple and self-healing; the flow owns every event with the block
title and touches nothing else. If the 15-minute churn ever matters, switch to the
diff-based flow from
[MShekow/ng-outlook-google-calendar-sync](https://github.com/MShekow/ng-outlook-google-calendar-sync).

`<YOUR_BLOCK_TITLE>` below means the block title from the Apps Script `CONFIG`
(`BLOCK_TITLE`), and `<YOUR_SHADOW_CALENDAR_NAME>` the shadow calendar's name
(`SHADOW_CALENDAR_NAME`). They must match exactly.

## Steps

Signed in as the client account at make.powerautomate.com:

1. **Create** → Scheduled cloud flow, name `shadow-sync`, repeat every
   **15 minutes**.

2. **Office 365 Outlook → Get events (V4)**
   - Calendar id: `Calendar`
   - Filter Query: `subject eq '<YOUR_BLOCK_TITLE>' and end/dateTime ge '@{utcNow()}'`
   - Top Count: `250`

3. **Apply to each** (rename `Delete old blocks`) over step 2's `value`:
   - **Office 365 Outlook → Delete event (V2)** (there is no V4 delete):
     Calendar id `Calendar`, Id = event `Id` token.

4. **Google Calendar → List the events on a calendar** (after the loop, not inside)
   - Sign in with the employer Google account when prompted (grant covers calendar
     scope only). A "blocked by policy" error here means tenant DLP blocks the
     connector — see fallback below.
   - Calendar id: `<YOUR_SHADOW_CALENDAR_NAME>` (pick it from the dropdown)
   - Time window (optional fields): min `utcNow()`, max `addDays(utcNow(), 21)`

5. **Apply to each** (rename `Create blocks`) over step 4's events:
   - **Office 365 Outlook → Create event (V4)**
     - Calendar id: `Calendar`
     - Subject: `<YOUR_BLOCK_TITLE>`
     - Start time: `formatDateTime(addSeconds(item()?['start'], 0), 'yyyy-MM-ddTHH:mm:ss')`
     - End time: `formatDateTime(addSeconds(item()?['end'], 0), 'yyyy-MM-ddTHH:mm:ss')`
     - Time zone: `(UTC) Coordinated Universal Time`
     - Show as: `Busy`, Is reminder on: `No`, no attendees, empty body.
   - `addSeconds(..., 0)` normalises Google's datetime (offset or UTC) to UTC,
     which `formatDateTime` alone does not; with the UTC time zone setting this is
     also DST-proof. If `item()?['start']` errors, insert the Google event
     Start-time dynamic-content token inside the expression instead.

6. Save, then Test → Manually. Deletes run before creates, so no duplicates.

## Verification

- Blocks appear on the primary Outlook calendar, Show As = Busy, no reminders.
- A colleague's Scheduling Assistant (or another mailbox) shows Busy during a block.
- Deleting a source event in Google removes the Outlook block within two runs.

Own-calendar events with no attendees generate no notification emails.

## Known limitation

All-day Google events arrive date-only and would become midnight-to-midnight UTC
blocks. Fine to ignore until all-day busy events (e.g. leave) are in use.

## Fallback if the Google connector is DLP-blocked

Use the shadow calendar's secret ICS address (Google Calendar → calendar settings →
"Secret address in iCal format") fetched with the HTTP connector (premium licence)
and parse VEVENT blocks in the flow. The secret URL exposes only busy blocks; reset
it from the same settings page if it leaks.
