import type { Capabilities } from './types';
import { getCalendarEvent, patchCalendarEvent, upcomingEvents } from '../calendar/events';
import type { EventWithCalendarId } from '../types';

/**
 * Real Capabilities implementation backed by the Calendar API.
 */
export function createCapabilities(): Capabilities {
  return {
    calendar: {
      upcoming: (calendarId: string): EventWithCalendarId[] => {
        return upcomingEvents(calendarId);
      },

      patch: (read: EventWithCalendarId, updated: EventWithCalendarId): EventWithCalendarId => {
        return patchCalendarEvent(read, updated);
      },

      insert: (event: EventWithCalendarId, calendarId: string): EventWithCalendarId => {
        const es = Calendar!.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
        const created = es.insert(event, calendarId, { sendUpdates: 'none' });
        if (!created || typeof created.id !== 'string') {
          throw new Error(`Failed to insert event into ${calendarId}`);
        }
        return {
          ...created,
          calendarId,
          id: created.id,
        } as EventWithCalendarId;
      },

      get: (calendarId: string, eventId: string): EventWithCalendarId | null => {
        return getCalendarEvent(calendarId, eventId);
      },

      nameOf: (calendarId: string): string => {
        try {
          const cal = Calendar!
            .Calendars as GoogleAppsScript.Calendar.Collection.CalendarsCollection;
          return cal.get(calendarId).summary || calendarId;
        } catch {
          return calendarId;
        }
      },
    },

    log: (entry): void => {
      const prefix = `[${entry.level}] ${entry.code}:`;
      console.log(`${prefix} ${entry.human}`);
      if (entry.meta) {
        console.log('  meta:', entry.meta);
      }
    },
  };
}
