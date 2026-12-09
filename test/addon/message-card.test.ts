import { beforeEach, describe, expect, it, vi } from 'vitest';
import { buttonParameters, lookUpEvents, pressButton } from '../../src/addon/message-card';
import type { EventRef } from '../../src/actions/links';
import { addNotification, reportError } from '../../src/notifications/service';
import type { EventWithCalendarId } from '../../src/types';
import { createMockEvent } from '../helpers/factories';
import { createMockCapabilities } from '../helpers/mock-capabilities';

vi.mock('../../src/notifications/service', () => ({
  addNotification: vi.fn(),
  reportError: vi.fn(),
}));

const lunchRef: EventRef = { calendarId: 'cal', eventId: 'lunch' };
const gymRef: EventRef = { calendarId: 'cal', eventId: 'gym' };
const refs = [lunchRef, gymRef];

/** Capabilities over an in-memory calendar, so a patch shows up in the next get. */
type MockCapabilities = ReturnType<typeof createMockCapabilities>;

function calendarOf(events: EventWithCalendarId[]): {
  caps: MockCapabilities;
  store: Map<string, EventWithCalendarId>;
} {
  const store = new Map(events.map((event) => [event.id, event]));
  const caps = createMockCapabilities();
  caps.calendar.get.mockImplementation((_cal: string, id: string) => store.get(id) ?? null);
  caps.calendar.patch.mockImplementation(
    (_read: EventWithCalendarId, event: EventWithCalendarId) => {
      store.set(event.id, event);
      return event;
    }
  );
  return { caps, store };
}

/** The parameters the card's button for `kind` on the event `ref` carries. */
function pressed(kind: string, ref: EventRef, caps: MockCapabilities): Record<string, string> {
  const row = lookUpEvents(refs, caps).find((r) => r.ref.eventId === ref.eventId);
  if (!row?.found) throw new Error('no buttons for ' + ref.eventId);
  const button = row.buttons.find((b) => b.actionKind === kind);
  if (!button) throw new Error('no button ' + kind);
  return buttonParameters(button, row.ref, refs);
}

describe('the add-on card', () => {
  let lunch: EventWithCalendarId;
  let gym: EventWithCalendarId;

  beforeEach(() => {
    vi.clearAllMocks();
    lunch = createMockEvent({ calendarId: 'cal', id: 'lunch', summary: 'Lunch' });
    gym = createMockEvent({ calendarId: 'cal', id: 'gym', summary: 'Gym' });
  });

  it('lists each linked event with its current state', () => {
    const { caps } = calendarOf([lunch, { ...gym, transparency: 'transparent' }]);
    expect(lookUpEvents(refs, caps).map((r) => r.found && [r.summary, r.state])).toEqual([
      ['Lunch', 'Busy'],
      ['Gym', 'Free'],
    ]);
  });

  it('Make Free frees the event, logs it on the event, and refreshes every row', () => {
    const { caps, store } = calendarOf([lunch, gym]);

    const result = pressButton(pressed('makeFree', lunchRef, caps), caps);

    expect(store.get('lunch')?.transparency).toBe('transparent');
    expect(store.get('lunch')?.extendedProperties?.private?.['calendarWarden.log']).toContain(
      'made free'
    );
    expect(result.toast).toBe('Lunch made Free');
    expect(result.rows.map((r) => r.found && r.state)).toEqual(['Free', 'Busy']);
  });

  it('reports an event that has gone, without patching', () => {
    const { caps, store } = calendarOf([lunch, gym]);
    const params = pressed('makeBusy', gymRef, caps);
    store.delete('gym');

    const result = pressButton(params, caps);

    expect(caps.calendar.patch).not.toHaveBeenCalled();
    expect(result.toast).toBe('Event not found');
    expect(result.rows[1]).toEqual({ found: false, ref: gymRef });
  });

  it('reports a failed patch in the toast and as an error notification', () => {
    const { caps } = calendarOf([lunch, gym]);
    caps.calendar.patch.mockImplementation(() => {
      throw new Error('Forbidden');
    });

    const result = pressButton(pressed('makeFree', lunchRef, caps), caps);

    expect(result.toast).toBe('Couldn’t make Free “Lunch”: Forbidden');
    expect(reportError).toHaveBeenCalledOnce();
    expect(reportError).toHaveBeenCalledWith(
      expect.any(String),
      expect.any(String),
      new Error('Forbidden')
    );
    expect(addNotification).not.toHaveBeenCalled();
    expect(result.rows.map((r) => r.found && r.state)).toEqual(['Busy', 'Busy']);
  });
});

describe('pressButton with parameters no card of ours made', () => {
  it('throws a readable error', () => {
    expect(() => pressButton({}, createMockCapabilities())).toThrow(/^bad button parameters: /);
  });
});
