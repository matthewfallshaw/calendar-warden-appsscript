import type { EventWithCalendarId } from '../types';
import { assert } from './helpers';
import { ACTION_KIND } from '../actions/registry';
import { eventActionLink } from './formatting';

export function eventSummary(event: EventWithCalendarId) {
  return (
    eventLink(event) +
    '<br />' +
    '(' +
    (event.start ? event.start.date || event.start.dateTime : 'no start date') +
    ') ' +
    '[' +
    eventActionLink(ACTION_KIND.makeFree, event) +
    '] [' +
    eventActionLink(ACTION_KIND.makeBusy, event) +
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
