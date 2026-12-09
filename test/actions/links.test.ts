import { describe, it, expect } from 'vitest';
import { eventLink, eventRefsIn } from '../../src/actions/links';
import { createMockEvent } from '../helpers/factories';

describe('eventRefsIn', () => {
  it('finds the events our emails link to', () => {
    const body =
      '<p>Hi</p><a href="https://cal/1" data-calendar-id="me@example.com" ' +
      'data-event-id="abc123">Lunch</a> and ' +
      '<a href="x" data-calendar-id="team@group.calendar.google.com" ' +
      'data-event-id="def_456">Gym</a>';
    expect(eventRefsIn(body)).toEqual([
      { calendarId: 'me@example.com', eventId: 'abc123' },
      { calendarId: 'team@group.calendar.google.com', eventId: 'def_456' },
    ]);
  });

  it('reads back exactly the ids eventLink wrote, including escaped characters', () => {
    const event = createMockEvent({ calendarId: 'a&b"c@example.com', id: 'e<1>' });
    expect(eventRefsIn(`<div>${eventLink(event)}</div>`)).toEqual([
      { calendarId: 'a&b"c@example.com', eventId: 'e<1>' },
    ]);
  });

  it('lists each event once', () => {
    const link = '<a data-calendar-id="c" data-event-id="e">x</a>';
    expect(eventRefsIn(link + link)).toEqual([{ calendarId: 'c', eventId: 'e' }]);
  });

  it('finds nothing in an ordinary email', () => {
    expect(eventRefsIn('<p>Your parcel has shipped</p>')).toEqual([]);
  });
});
