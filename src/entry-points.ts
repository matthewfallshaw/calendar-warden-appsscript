import type { EventWithCalendarId, Request } from './types';
import { createCapabilities } from './capabilities';
import { checkAndFixCalendar } from './calendar/processor';
import { checkEmailAccount } from './email/processor';
import { clearOldNagTimestamps } from './notifications/cleanup';
import { processBatchedNotifications } from './notifications/service';
import { getProperty } from './config/properties';
import { doGet as doGetHandler } from './web/handlers';

/** How long a calendar run waits for one already in progress before giving up. */
const SCRIPT_LOCK_WAIT_MS = 5000;

/**
 * checkCalendars
 */
export function checkCalendars(): void {
  sendingNotifications(() => {
    holdingScriptLock(() =>
      checkAndFixCalendar(getProperty('defaultCalendar'), createCapabilities())
    );
  });
}

/**
 * Check calendar, triggered from Calendar change event.
 */
export function checkCalendarFromChangeEvent(
  data: GoogleAppsScript.Events.CalendarEventUpdated
): EventWithCalendarId[] {
  return sendingNotifications(
    () => holdingScriptLock(() => checkAndFixCalendar(data.calendarId, createCapabilities())) ?? []
  );
}

/**
 * checkEmail
 */
export function checkEmail(): void {
  sendingNotifications(() => checkEmailAccount(createCapabilities()));
}

/**
 * Web App server. Handle GET requests (from links in generated emails).
 */
export function doGet(request: GoogleAppsScript.Events.DoGet): GoogleAppsScript.HTML.HtmlOutput {
  return sendingNotifications(() =>
    doGetHandler(request as unknown as Request, createCapabilities())
  );
}

/**
 * Run while no other run holds the script lock, so overlapping triggers don't both patch the
 * same events. Skips the run (returning undefined) if the lock stays held.
 */
function holdingScriptLock<T>(run: () => T): T | undefined {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(SCRIPT_LOCK_WAIT_MS)) {
    console.log('Another run holds the script lock; skipping this one.');
    return undefined;
  }
  try {
    return run();
  } finally {
    lock.releaseLock();
  }
}

/** Run, then send the notifications it queued, even if it failed (P2). */
function sendingNotifications<T>(run: () => T): T {
  try {
    return run();
  } finally {
    processBatchedNotifications();
  }
}

// Export the cleanup function directly
export { clearOldNagTimestamps };
