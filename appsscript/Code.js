/**
 * Calendar Shadow — stage 1 (Google side).
 *
 * Mirrors busy time from the primary Google calendar into a secondary
 * "shadow" calendar as anonymous blocks titled "Busy - Employer".
 * The shadow calendar contains no titles, descriptions, or guests from the
 * real events, so it is safe to expose to a client-side sync (stage 2).
 *
 * One-time setup: run setup() once from the Apps Script editor and grant
 * the requested permissions. It installs the triggers and performs the
 * first sync. Everything after that is automatic.
 */

// Customise these before running setup(). BLOCK_TITLE and SHADOW_CALENDAR_NAME
// must match what the stage 2 flow filters on (see docs/stage2-power-automate.md).
const CONFIG = {
  SHADOW_CALENDAR_NAME: 'Busy - Employer (shadow)',
  BLOCK_TITLE: 'Busy - Employer',
  DAYS_AHEAD: 21,
  // Events separated by a gap of at most this many minutes are merged into
  // one block. 0 merges only overlapping/back-to-back events.
  MERGE_GAP_MINUTES: 0,
};

const SHADOW_ID_PROPERTY = 'SHADOW_CALENDAR_ID';

/** Run once by hand. Idempotent: safe to re-run after changing CONFIG. */
function setup() {
  ScriptApp.getProjectTriggers().forEach((trigger) => {
    if (trigger.getHandlerFunction() === 'sync') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  const email = Session.getEffectiveUser().getEmail();
  // Near-instant sync when the primary calendar changes.
  ScriptApp.newTrigger('sync').forUserCalendar(email).onEventUpdated().create();
  // Hourly reconciliation; also advances the rolling DAYS_AHEAD window.
  ScriptApp.newTrigger('sync').timeBased().everyHours(1).create();
  sync();
}

/** Recomputes the desired set of shadow blocks and diffs the shadow calendar. */
function sync() {
  // Calendar-change triggers can fire in bursts; serialise runs.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) return;
  try {
    const shadowId = getOrCreateShadowCalendar_();
    const timeMin = new Date();
    const timeMax = new Date(timeMin.getTime() + CONFIG.DAYS_AHEAD * 24 * 60 * 60 * 1000);

    const sourceEvents = listEvents_('primary', timeMin, timeMax);
    const busy = sourceEvents.filter(isBusyEvent);

    const desired = {};
    const timed = busy
      .filter((e) => e.start && e.start.dateTime)
      .map((e) => ({
        start: new Date(e.start.dateTime).getTime(),
        end: new Date(e.end.dateTime).getTime(),
      }));
    mergeIntervals(timed, CONFIG.MERGE_GAP_MINUTES * 60 * 1000).forEach((iv) => {
      desired['T' + iv.start + '|' + iv.end] = iv;
    });
    // All-day events marked Busy become all-day blocks (not merged with timed ones).
    busy
      .filter((e) => e.start && e.start.date)
      .forEach((e) => {
        desired['D' + e.start.date + '|' + e.end.date] = {
          startDate: e.start.date,
          endDate: e.end.date,
        };
      });

    const matched = {};
    let removed = 0;
    listEvents_(shadowId, timeMin, timeMax).forEach((e) => {
      const key = shadowKey_(e);
      // Title mismatch (e.g. BLOCK_TITLE was changed) counts as stale, so the
      // block is deleted here and recreated below with the current title.
      if (desired[key] && !matched[key] && e.summary === CONFIG.BLOCK_TITLE) {
        matched[key] = true;
      } else {
        Calendar.Events.remove(shadowId, e.id);
        removed++;
      }
    });

    let created = 0;
    Object.keys(desired).forEach((key) => {
      if (matched[key]) return;
      const iv = desired[key];
      const resource = {
        summary: CONFIG.BLOCK_TITLE,
        transparency: 'opaque',
        reminders: { useDefault: false, overrides: [] },
      };
      if (iv.startDate) {
        resource.start = { date: iv.startDate };
        resource.end = { date: iv.endDate };
      } else {
        resource.start = { dateTime: new Date(iv.start).toISOString() };
        resource.end = { dateTime: new Date(iv.end).toISOString() };
      }
      Calendar.Events.insert(resource, shadowId);
      created++;
    });

    console.log(
      'sync: %s source events, %s busy, %s blocks desired, %s created, %s removed',
      sourceEvents.length, busy.length, Object.keys(desired).length, created, removed
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * Whether an event should count towards busy time.
 * Pure function (also exercised by runTests()).
 */
function isBusyEvent(event) {
  if (event.status !== 'confirmed') return false;
  // Events marked "Free" (includes Google's default for all-day events).
  if (event.transparency === 'transparent') return false;
  if (event.eventType === 'workingLocation' || event.eventType === 'birthday') return false;
  if (event.attendees) {
    const self = event.attendees.find((a) => a.self);
    if (self && self.responseStatus === 'declined') return false;
  }
  return true;
}

/**
 * Coalesces {start, end} millisecond intervals that overlap or sit within
 * gapMs of each other. Pure function (also exercised by runTests()).
 */
function mergeIntervals(intervals, gapMs) {
  const sorted = intervals
    .slice()
    .sort((a, b) => a.start - b.start || a.end - b.end);
  const out = [];
  sorted.forEach((iv) => {
    const last = out[out.length - 1];
    if (last && iv.start <= last.end + gapMs) {
      last.end = Math.max(last.end, iv.end);
    } else {
      out.push({ start: iv.start, end: iv.end });
    }
  });
  return out;
}

/** Identity of a shadow event for diffing: its exact start/end. */
function shadowKey_(event) {
  return event.start.dateTime
    ? 'T' + new Date(event.start.dateTime).getTime() + '|' + new Date(event.end.dateTime).getTime()
    : 'D' + event.start.date + '|' + event.end.date;
}

function getOrCreateShadowCalendar_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(SHADOW_ID_PROPERTY);
  if (savedId) {
    try {
      // Check the calendar list, not the calendar itself: Calendars.get can
      // still return a soft-deleted calendar, which would swallow events.
      const entry = Calendar.CalendarList.get(savedId);
      if (!entry.deleted) return savedId;
    } catch (e) {
      // Calendar was deleted; fall through and recreate.
    }
    props.deleteProperty(SHADOW_ID_PROPERTY);
  }
  const list = Calendar.CalendarList.list({ minAccessRole: 'owner' });
  const existing = (list.items || []).find(
    (c) => c.summary === CONFIG.SHADOW_CALENDAR_NAME
  );
  if (existing) {
    props.setProperty(SHADOW_ID_PROPERTY, existing.id);
    return existing.id;
  }
  const created = Calendar.Calendars.insert({
    summary: CONFIG.SHADOW_CALENDAR_NAME,
    timeZone: Calendar.Calendars.get('primary').timeZone,
  });
  props.setProperty(SHADOW_ID_PROPERTY, created.id);
  return created.id;
}

function listEvents_(calendarId, timeMin, timeMax) {
  let items = [];
  let pageToken;
  do {
    const response = Calendar.Events.list(calendarId, {
      timeMin: timeMin.toISOString(),
      timeMax: timeMax.toISOString(),
      singleEvents: true,
      showDeleted: false,
      maxResults: 2500,
      pageToken: pageToken,
    });
    items = items.concat(response.items || []);
    pageToken = response.nextPageToken;
  } while (pageToken);
  return items;
}

/** Fixture tests for the pure functions. Run by hand from the editor. */
function runTests() {
  const assertEqual = (actual, expected, label) => {
    const a = JSON.stringify(actual);
    const b = JSON.stringify(expected);
    if (a !== b) throw new Error(label + ': expected ' + b + ', got ' + a);
  };
  const MIN = 60 * 1000;
  const iv = (start, end) => ({ start: start * MIN, end: end * MIN });

  assertEqual(mergeIntervals([], 0), [], 'empty input');
  assertEqual(mergeIntervals([iv(0, 30)], 0), [iv(0, 30)], 'single interval');
  assertEqual(
    mergeIntervals([iv(60, 90), iv(0, 30)], 0),
    [iv(0, 30), iv(60, 90)],
    'disjoint intervals stay separate and get sorted'
  );
  assertEqual(
    mergeIntervals([iv(0, 30), iv(30, 60)], 0),
    [iv(0, 60)],
    'back-to-back intervals merge'
  );
  assertEqual(
    mergeIntervals([iv(0, 45), iv(30, 60)], 0),
    [iv(0, 60)],
    'overlapping intervals merge'
  );
  assertEqual(
    mergeIntervals([iv(0, 60), iv(10, 20)], 0),
    [iv(0, 60)],
    'contained interval is absorbed'
  );
  assertEqual(
    mergeIntervals([iv(0, 30), iv(40, 60)], 15 * MIN),
    [iv(0, 60)],
    'gap within tolerance merges'
  );
  assertEqual(
    mergeIntervals([iv(0, 30), iv(46, 60)], 15 * MIN),
    [iv(0, 30), iv(46, 60)],
    'gap beyond tolerance stays split'
  );

  const base = { status: 'confirmed', start: { dateTime: '2026-07-14T09:00:00Z' } };
  assertEqual(isBusyEvent(base), true, 'plain confirmed event is busy');
  assertEqual(
    isBusyEvent({ ...base, transparency: 'transparent' }),
    false,
    'free event skipped'
  );
  assertEqual(
    isBusyEvent({ ...base, status: 'cancelled' }),
    false,
    'cancelled event skipped'
  );
  assertEqual(
    isBusyEvent({ ...base, status: 'tentative' }),
    false,
    'tentative event skipped'
  );
  assertEqual(
    isBusyEvent({
      ...base,
      attendees: [{ email: 'me@x.com', self: true, responseStatus: 'declined' }],
    }),
    false,
    'declined invite skipped'
  );
  assertEqual(
    isBusyEvent({
      ...base,
      attendees: [{ email: 'me@x.com', self: true, responseStatus: 'accepted' }],
    }),
    true,
    'accepted invite is busy'
  );
  assertEqual(
    isBusyEvent({ ...base, eventType: 'workingLocation' }),
    false,
    'working location skipped'
  );

  console.log('runTests: all assertions passed');
}
