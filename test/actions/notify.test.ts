import { describe, it, expect, vi, beforeEach } from 'vitest';
import { ACTION_REGISTRY } from '../../src/actions/registry';
import { addNotification } from '../../src/notifications/service';
import type { EventWithCalendarId, Notifiable } from '../../src/types';
import { createMockEvent } from '../helpers/factories';
import { createMockCapabilities } from '../helpers/mock-capabilities';

vi.mock('../../src/notifications/service', () => ({ addNotification: vi.fn() }));
vi.mock('../../src/config/properties', () => ({
  getProperty: vi.fn((key: string) =>
    key === 'selfLink' ? 'https://script.google.com/macros/s/APP/exec' : ''
  ),
}));

// The pattern checkEmail uses to find events in a labelled email.
const EMAIL_EVENT_PATTERN = /data-calendar-id="([^"]+)" +data-event-id="([^"]+)"/g;

function notifyAbout(event: EventWithCalendarId, template: string): Notifiable {
  const action = ACTION_REGISTRY.notify.parse({ kind: 'notify', template });
  action(event).jobs.forEach((job) => job.run(createMockCapabilities()));
  expect(addNotification).toHaveBeenCalledTimes(1);
  return vi.mocked(addNotification).mock.calls[0][0];
}

describe('notify template context', () => {
  const event = createMockEvent({
    id: 'evt1',
    calendarId: 'family@example.com',
    summary: 'Swim <lesson>',
    htmlLink: 'https://www.google.com/calendar/event?eid=EID',
    start: { dateTime: '2026-12-10T09:00:00+11:00' },
  });

  beforeEach(() => vi.clearAllMocks());

  it('event.link links to the event and carries ids that checkEmail can find', () => {
    const { message } = notifyAbout(event, '{{event.link}}');

    expect(message).toContain(
      '<a href="https://www.google.com/calendar/event?eid=EID" ' +
        'data-calendar-id="family@example.com" data-event-id="evt1">Swim &lt;lesson&gt;</a>'
    );
    const found = [...message.matchAll(EMAIL_EVENT_PATTERN)].map((m) => [m[1], m[2]]);
    expect(found).toEqual([['family@example.com', 'evt1']]);
  });

  it('event.link survives an event with no title', () => {
    const { message } = notifyAbout({ ...event, summary: undefined }, '{{event.link}}');

    expect(message).toContain('data-event-id="evt1">(no title)</a>');
  });

  it('event.start is the start dateTime, or the date for all-day events', () => {
    expect(notifyAbout(event, '{{event.start}}').message).toContain('2026-12-10T09:00:00+11:00');
    vi.clearAllMocks();
    const allDay = { ...event, start: { date: '2026-12-10' } };
    expect(notifyAbout(allDay, '[{{event.start}}]').message).toContain('[2026-12-10]');
  });

  it('action.<kind>.url is a web-app link that applies that action to this event', () => {
    const { message } = notifyAbout(event, '{{action.makeFree.url}} {{action.makeBusy.url}}');

    expect(message).toContain(
      'https://script.google.com/macros/s/APP/exec' +
        '?calendarId=family%40example.com&eventId=evt1&action=makeFree'
    );
    expect(message).toContain('&action=makeBusy');
  });

  it('action.<kind>.link is an anchor to that url', () => {
    const { message } = notifyAbout(event, '{{action.makeFree.link}} {{action.makeBusy.link}}');

    expect(message).toMatch(/<a href="[^"]*action=makeFree">make <em>Free<\/em><\/a>/);
    expect(message).toMatch(/<a href="[^"]*action=makeBusy">make <em>Busy<\/em><\/a>/);
  });

  it('offers links only for actions that can run from a URL', () => {
    const { message } = notifyAbout(event, '{{action.notify.url}} {{action.sync.url}}');

    expect(message).toContain('{{action.notify.url}} {{action.sync.url}}');
  });
});
