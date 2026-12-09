import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import type { UrlAction } from './Action';

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function unescapeHtml(text: string): string {
  return text
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

/** An event an email links to (see eventLink). */
export type EventRef = { calendarId: string; eventId: string };

/** Web-app URL that applies `action` to `event` (handled by doGet). */
export function actionUrl(action: UrlAction, event: EventWithCalendarId): string {
  const query = [
    ['calendarId', event.calendarId],
    ['eventId', event.id],
    ['action', action.kind],
  ]
    .map(([key, value]) => `${key}=${encodeURIComponent(value)}`)
    .join('&');
  return `${getProperty('selfLink')}?${query}`;
}

export function actionLink(action: UrlAction, event: EventWithCalendarId): string {
  return `<a href="${escapeHtml(actionUrl(action, event))}">${action.linkText}</a>`;
}

/**
 * Link to the event. The data attributes identify it to anything reading our emails (checkEmail,
 * the Gmail add-on); eventRefsIn finds them.
 */
export function eventLink(event: EventWithCalendarId): string {
  return (
    `<a href="${escapeHtml(event.htmlLink ?? '')}" ` +
    `data-calendar-id="${escapeHtml(event.calendarId)}" ` +
    `data-event-id="${escapeHtml(event.id)}">` +
    `${escapeHtml(event.summary || '(no title)')}</a>`
  );
}

/** Start dateTime, or date for all-day events. */
export function eventStart(event: EventWithCalendarId): string {
  return event.start?.dateTime ?? event.start?.date ?? '';
}

/** The events `body` links to with eventLink, each once, in order of first appearance. */
export function eventRefsIn(body: string): EventRef[] {
  const refs = new Map<string, EventRef>();
  for (const match of body.matchAll(/data-calendar-id="([^"]+)" +data-event-id="([^"]+)"/g)) {
    const ref = { calendarId: unescapeHtml(match[1]), eventId: unescapeHtml(match[2]) };
    refs.set(JSON.stringify(ref), ref);
  }
  return [...refs.values()];
}
