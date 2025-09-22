import { ACTION_MAKE_BUSY, ACTION_MAKE_FREE } from '../config/constants';
import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import { assert } from './helpers';

export function jsonOut(json: object): string {
  return JSON.stringify(json, null, 2);
}

export function googleCalendarFavicon(): string {
  const baseUrl = 'https://calendar.google.com/googlecalendar/images/favicon_v2014_';
  return baseUrl + new Date().getDate() + '.ico';
}

function eventActionURL(action: string, event: EventWithCalendarId) {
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

export function eventSummary(event: EventWithCalendarId) {
  return (
    eventLink(event) +
    '<br />' +
    '(' +
    (event.start ? event.start.date || event.start.dateTime : 'no start date') +
    ') ' +
    '[' +
    eventActionLink(ACTION_MAKE_FREE, event) +
    '] [' +
    eventActionLink(ACTION_MAKE_BUSY, event) +
    ']'
  );
}

function eventLink(event: EventWithCalendarId) {
  assert(!!event, 'No Event');
  assert(!!event.htmlLink, 'No event.htmlLink', event);
  assert(!!event.summary, 'No event.summary', event);
  return (
    '<a ' +
    'href="' +
    event.htmlLink +
    '" ' +
    'data-calendar-id="' +
    event.calendarId +
    '" data-event-id="' +
    event.id +
    '"' +
    '>' +
    event.summary +
    '</a>'
  );
}

function eventActionLink(action: string, event: EventWithCalendarId): string {
  return (
    '<a href="' +
    eventActionURL(action, event) +
    '">' +
    'make <em>' +
    (action === ACTION_MAKE_FREE ? 'Free' : 'Busy') +
    '</em>' +
    '</a>'
  );
}
