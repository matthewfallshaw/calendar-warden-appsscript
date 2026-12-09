import { describe, it, expect } from 'vitest';
import { eventRows } from '../../src/addon/card-model';
import { createMockEvent } from '../helpers/factories';

const ref = { calendarId: 'cal@example.com', eventId: 'e1' };

describe('eventRows', () => {
  it('shows a found event’s summary, start, state, and Make Free / Make Busy buttons', () => {
    const event = createMockEvent({
      ...{ calendarId: ref.calendarId, id: ref.eventId },
      summary: 'Lunch',
      start: { dateTime: '2026-12-10T09:05:00+11:00' },
      transparency: 'opaque',
    });
    expect(eventRows([{ ref, event }])).toEqual([
      {
        found: true,
        ref,
        summary: 'Lunch',
        start: 'Thu 10 Dec 09:05',
        state: 'Busy',
        buttons: [
          { text: 'Make Free', actionKind: 'makeFree', done: false },
          { text: 'Make Busy', actionKind: 'makeBusy', done: false },
        ],
      },
    ]);
  });

  describe('shows a button as done when its action would change nothing', () => {
    const buttonsFor = (overrides: Parameters<typeof createMockEvent>[0]) => {
      const row = eventRows([{ ref, event: createMockEvent(overrides) }])[0];
      return row.found ? row.buttons : [];
    };

    it('a Free event: Make Free done', () => {
      expect(buttonsFor({ transparency: 'transparent', description: 'Dinner' })).toEqual([
        { text: '✓ Made Free', actionKind: 'makeFree', done: true },
        { text: 'Make Busy', actionKind: 'makeBusy', done: false },
      ]);
    });

    it('a Busy event marked [busy]: Make Busy done', () => {
      expect(buttonsFor({ transparency: 'opaque', description: 'Dinner\n[busy]' })).toEqual([
        { text: 'Make Free', actionKind: 'makeFree', done: false },
        { text: '✓ Made Busy', actionKind: 'makeBusy', done: true },
      ]);
    });

    it('a Busy event not marked [busy]: both live', () => {
      expect(buttonsFor({ transparency: 'opaque', description: 'Dinner' })).toEqual([
        { text: 'Make Free', actionKind: 'makeFree', done: false },
        { text: 'Make Busy', actionKind: 'makeBusy', done: false },
      ]);
    });
  });

  it('calls an event with no transparency Busy (Google omits the default)', () => {
    const event = createMockEvent({ transparency: undefined });
    expect(eventRows([{ ref, event }])[0]).toMatchObject({ state: 'Busy' });
  });

  it('shows a free all-day event', () => {
    const event = createMockEvent({
      summary: '',
      start: { date: '2026-12-11' },
      transparency: 'transparent',
    });
    expect(eventRows([{ ref, event }])[0]).toMatchObject({
      summary: '(no title)',
      start: 'Fri 11 Dec (all day)',
      state: 'Free',
    });
  });

  it('shows missing and cancelled events as not found', () => {
    const cancelled = createMockEvent({ status: 'cancelled' });
    expect(
      eventRows([
        { ref, event: null },
        { ref, event: cancelled },
      ])
    ).toEqual([
      { found: false, ref },
      { found: false, ref },
    ]);
  });
});
