import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import { ACTION_TYPE, type ActionType } from '../actions/registry';

export function jsonOut(json: object): string {
  return JSON.stringify(json, null, 2);
}

export function googleCalendarFavicon(): string {
  const baseUrl = 'https://calendar.google.com/googlecalendar/images/favicon_v2014_';
  return baseUrl + new Date().getDate() + '.ico';
}

export function eventActionURL(action: ActionType, event: EventWithCalendarId) {
  return (
    getProperty('selfLink') +
    '?calendarId=' +
    event.calendarId +
    '&eventId=' +
    event.id +
    '&action=' +
    action
  );
}

export function eventActionLink(action: ActionType, event: EventWithCalendarId): string {
  return (
    '<a href="' +
    eventActionURL(action, event) +
    '">' +
    'make <em>' +
    (action === ACTION_TYPE.makeFree ? 'Free' : 'Busy') +
    '</em>' +
    '</a>'
  );
}
