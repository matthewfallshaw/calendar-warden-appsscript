import type { EventWithCalendarId, Request } from './types';
import { createCapabilities } from './capabilities';
import { checkAndFixCalendar } from './calendar/processor';
import { checkEmailAccount } from './email/processor';
import { clearOldNagTimestamps } from './notifications/cleanup';
import { processBatchedNotifications } from './notifications/service';
import { getProperty } from './config/properties';
import { doGet as doGetHandler } from './web/handlers';

/**
 * checkCalendars
 */
export function checkCalendars(): void {
  sendingNotifications(() => {
    checkAndFixCalendar(getProperty('defaultCalendar'), createCapabilities());
  });
}

/**
 * Check calendar, triggered from Calendar change event.
 */
export function checkCalendarFromChangeEvent(
  data: GoogleAppsScript.Events.CalendarEventUpdated
): EventWithCalendarId[] {
  return sendingNotifications(() => checkAndFixCalendar(data.calendarId, createCapabilities()));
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
