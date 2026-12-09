import { MAX_EVENTS_TO_FETCH } from '../config/constants';
import type { EventWithCalendarId } from '../types';

function withCalendarId(
  calendarId: string,
  event: GoogleAppsScript.Calendar.Schema.Event | undefined
): EventWithCalendarId {
  if (!event) {
    throw new Error('Error: Missing Event!');
  }

  if (typeof event.id !== 'string') {
    throw new Error('Error: Event has no id. ' + JSON.stringify(event));
  }

  return {
    ...event,
    calendarId,
    id: event.id, // Assert non-null for type safety
  } as EventWithCalendarId;
}

function withCalendarIds(
  calendarId: string,
  events: GoogleAppsScript.Calendar.Schema.Event[]
): EventWithCalendarId[] {
  return events.map((event) => withCalendarId(calendarId, event));
}

/** The event, or null if Calendar can't return it (the advanced service throws on a 404). */
export function getCalendarEvent(calendarId: string, eventId: string): EventWithCalendarId | null {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  let gEvent: GoogleAppsScript.Calendar.Schema.Event;
  try {
    gEvent = es.get(calendarId, eventId);
  } catch (e: unknown) {
    console.log(`event ${eventId} in ${calendarId} not found:`, e);
    return null;
  }
  return withCalendarId(calendarId, gEvent);
}

function listCalendarEvents(calendarId: string): EventWithCalendarId[] {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  const gEvents = es.list(calendarId, {
    maxResults: MAX_EVENTS_TO_FETCH,
    orderBy: 'startTime',
    singleEvents: true,
    timeMin: new Date().toISOString(),
  });
  if (gEvents.items) {
    return withCalendarIds(calendarId, gEvents.items);
  } else {
    return [];
  }
}

export function patchCalendarEvent(event: EventWithCalendarId): EventWithCalendarId {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  const result = withCalendarId(
    event.calendarId,
    es.patch(event, event.calendarId, event.id as string)
  );
  console.log(`event: ${event.id} patched (transparency: ${event.transparency})`);
  return result;
}

/**
 * The next 50 upcoming events in a calendar.
 */
export function upcomingEvents(calendarId: string): EventWithCalendarId[] {
  return listCalendarEvents(calendarId);
}
