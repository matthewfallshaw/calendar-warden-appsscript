import isEqual from 'fast-deep-equal';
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

/**
 * The advanced service throws on HTTP errors, e.g. "API call to calendar.events.get failed with
 * error: Not Found". The `details.code` shape is reported in the wild but not documented.
 */
function isNotFound(error: unknown): boolean {
  // Duck-typed: whether these exceptions are `instanceof Error` is undocumented.
  const { details, message } = (error ?? {}) as { details?: { code?: unknown }; message?: unknown };
  return details?.code === 404 || (typeof message === 'string' && /Not Found$/.test(message));
}

/** The event, or null if Calendar has no such event. Other API errors throw. */
export function getCalendarEvent(calendarId: string, eventId: string): EventWithCalendarId | null {
  const es = Calendar!.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  let gEvent: GoogleAppsScript.Calendar.Schema.Event;
  try {
    gEvent = es.get(calendarId, eventId);
  } catch (error: unknown) {
    if (isNotFound(error)) {
      console.log(`event ${eventId} in ${calendarId} not found`);
      return null;
    }
    throw error;
  }
  return withCalendarId(calendarId, gEvent);
}

function listCalendarEvents(calendarId: string): EventWithCalendarId[] {
  const es = Calendar!.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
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

type Fields = Record<string, unknown>;

function isPlainObject(value: unknown): value is Fields {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * The body of a patch that turns `before` into `after`: only what changed, so a patch can't write
 * back fields someone else edited since `before` was read. Mirrors patch semantics
 * (https://developers.google.com/workspace/calendar/api/guides/performance#patch): "fields that
 * you omit are not cleared", nested objects are merged, and arrays are replaced whole. A field
 * `after` leaves undefined is left out, not cleared.
 */
function eventChanges(before: object, after: object): Fields {
  const changes: Fields = {};
  for (const [key, value] of Object.entries(after)) {
    if (value === undefined) continue;
    const old = (before as Fields)[key];
    if (isEqual(old, value)) continue;
    if (isPlainObject(old) && isPlainObject(value)) {
      const nested = eventChanges(old, value);
      if (Object.keys(nested).length > 0) changes[key] = nested;
    } else {
      changes[key] = value;
    }
  }
  return changes;
}

/** Patch the event as read into `updated`, sending only what changed; returns it as stored. */
export function patchCalendarEvent(
  read: EventWithCalendarId,
  updated: EventWithCalendarId
): EventWithCalendarId {
  const es = Calendar!.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  const changes = eventChanges(read, updated);
  const result = withCalendarId(read.calendarId, es.patch(changes, read.calendarId, read.id));
  console.log(`event: ${read.id} patched: ${Object.keys(changes).join(', ')}`);
  return result;
}

/**
 * The next 50 upcoming events in a calendar.
 */
export function upcomingEvents(calendarId: string): EventWithCalendarId[] {
  return listCalendarEvents(calendarId);
}
