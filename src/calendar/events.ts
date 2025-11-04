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

export function getCalendarEvent(calendarId: string, eventId: string): EventWithCalendarId | null {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  let gEvent: GoogleAppsScript.Calendar.Schema.Event | null = null;
  try {
    gEvent = es.get(calendarId, eventId);
  } catch (e: unknown) {
    if (e instanceof Error) {
      console.log(e);
    } else {
      console.log('Unknown error occurred');
    }
  }
  if (gEvent && typeof gEvent.id === 'string') {
    return withCalendarId(calendarId, gEvent);
  } else if (gEvent === undefined) {
    return null; // Can't find event from email - probably already processed
  } else {
    throw new Error('Error: Event with no id!' + JSON.stringify(gEvent));
  }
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
