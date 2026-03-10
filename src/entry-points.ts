import type { EventWithCalendarId, Request } from './types';
import { createCapabilities } from './capabilities';
import { checkAndFixCalendar } from './calendar/processor';
import { checkEmailAccount } from './email/processor';
import { clearOldNagTimestamps } from './notifications/cleanup';
import { getProperty } from './config/properties';
import { doGet as doGetHandler } from './web/handlers';

/**
 * checkCalendars
 */
export function checkCalendars(): void {
  const caps = createCapabilities();
  checkAndFixCalendar(getProperty('defaultCalendar'), caps);
}

/**
 * Check calendar, triggered from Calendar change event.
 */
export function checkCalendarFromChangeEvent(
  data: GoogleAppsScript.Events.CalendarEventUpdated
): EventWithCalendarId[] {
  const caps = createCapabilities();
  const calendarId = data.calendarId;
  return checkAndFixCalendar(calendarId, caps);
}

/**
 * checkEmail
 */
export function checkEmail(): void {
  const caps = createCapabilities();
  checkEmailAccount(caps);
}

/**
 * Web App server. Handle GET requests (from links in generated emails).
 */
export function doGet(request: GoogleAppsScript.Events.DoGet): GoogleAppsScript.HTML.HtmlOutput {
  const caps = createCapabilities();
  return doGetHandler(request as unknown as Request, caps);
}

// Export the cleanup function directly
export { clearOldNagTimestamps };
