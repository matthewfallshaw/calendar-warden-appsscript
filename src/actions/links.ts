import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import type { UrlAction } from './Action';

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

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
 * Link to the event. The data attributes identify it to checkEmail (and anything else reading
 * our emails), which finds them with /data-calendar-id="…" +data-event-id="…"/.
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
