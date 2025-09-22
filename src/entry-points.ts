import type { EventWithCalendarId } from './types';
import { checkAndFixCalendar } from './calendar/processor';
import { checkEmailAccount } from './email/processor';
import { clearOldNagTimestamps } from './notifications/cleanup';
import { getProperty } from './config/properties';

/**
 * checkCalendars
 */
export function checkCalendars(): void {
  checkAndFixCalendar(getProperty('defaultCalendar'));
}

/**
 * Check calendar, triggered from Calendar change event.
 */
export function checkCalendarFromChangeEvent(
  data: GoogleAppsScript.Events.CalendarEventUpdated
): EventWithCalendarId[] {
  // { calendarId=example@gmail.com, authMode=FULL, triggerUid=706555 }
  const calendarId = data.calendarId;
  return checkAndFixCalendar(calendarId);
}

/**
 * checkEmail
 */
export function checkEmail(): void {
  checkEmailAccount();
}

// Export the cleanup function directly
export { clearOldNagTimestamps };