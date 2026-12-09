import { describe, it, expect, vi } from 'vitest';
import type { EventWithCalendarId } from '../../src/types';
import { getCalendarEvent, patchCalendarEvent } from '../../src/calendar/events';

describe('getCalendarEvent', () => {
  it('returns the event with its calendar id', () => {
    vi.mocked(Calendar.Events!.get).mockReturnValueOnce({ id: 'e1', summary: 'Lunch' });
    expect(getCalendarEvent('cal', 'e1')).toMatchObject({ id: 'e1', calendarId: 'cal' });
  });

  it('returns null when Calendar cannot find the event', () => {
    // The advanced service throws on a 404.
    vi.mocked(Calendar.Events!.get).mockImplementationOnce(() => {
      throw new Error('API call to calendar.events.get failed with error: Not Found');
    });
    expect(getCalendarEvent('cal', 'gone')).toBeNull();
  });

  it('rethrows any other API error', () => {
    vi.mocked(Calendar.Events!.get).mockImplementationOnce(() => {
      throw new Error('API call to calendar.events.get failed with error: Forbidden');
    });
    expect(() => getCalendarEvent('cal', 'e1')).toThrow(/Forbidden/);
  });
});

/** The body patchCalendarEvent sends to turn `before` into `after`. */
function patchBody(before: object, after: object): unknown {
  const read = { id: 'e1', calendarId: 'cal', ...before } as EventWithCalendarId;
  vi.mocked(Calendar.Events!.patch).mockReturnValueOnce({ id: 'e1' });
  patchCalendarEvent(read, { ...read, ...after } as EventWithCalendarId);
  return vi.mocked(Calendar.Events!.patch).mock.lastCall?.[0];
}

describe('the patch body', () => {
  it('holds only the top-level fields that changed', () => {
    const before = { summary: 'S', transparency: 'opaque', start: { date: '2026-12-10' } };
    const after = { ...before, transparency: 'transparent' };
    expect(patchBody(before, after)).toEqual({ transparency: 'transparent' });
  });

  it('holds only the changed keys of a nested object, which a patch merges', () => {
    const before = {
      extendedProperties: { private: { reclaim: 'r', 'calendarWarden.log': '[1]' } },
    };
    const after = {
      extendedProperties: { private: { reclaim: 'r', 'calendarWarden.log': '[1,2]' } },
    };
    expect(patchBody(before, after)).toEqual({
      extendedProperties: { private: { 'calendarWarden.log': '[1,2]' } },
    });
  });

  it('holds a changed array whole, which a patch replaces', () => {
    const before = {
      reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: 10 }] },
    };
    const after = { reminders: { useDefault: false, overrides: [] } };
    expect(patchBody(before, after)).toEqual({ reminders: { overrides: [] } });
  });

  it('holds a new nested object whole', () => {
    expect(patchBody({}, { extendedProperties: { private: { a: '1' } } })).toEqual({
      extendedProperties: { private: { a: '1' } },
    });
  });

  it('leaves out fields the update leaves undefined, rather than clearing them', () => {
    expect(
      patchBody({ htmlLink: 'h', summary: 'S' }, { htmlLink: undefined, summary: 'T' })
    ).toEqual({ summary: 'T' });
  });
});

describe('patchCalendarEvent', () => {
  it('sends Calendar only what changed, so it cannot write back stale fields', () => {
    const read = {
      id: 'e1',
      calendarId: 'cal',
      start: { dateTime: '2026-12-10T09:00:00+11:00' },
      transparency: 'opaque',
    };
    vi.mocked(Calendar.Events!.patch).mockReturnValueOnce({
      id: 'e1',
      transparency: 'transparent',
    });

    const stored = patchCalendarEvent(read, { ...read, transparency: 'transparent' });

    expect(Calendar.Events!.patch).toHaveBeenCalledWith(
      { transparency: 'transparent' },
      'cal',
      'e1'
    );
    expect(stored).toMatchObject({ id: 'e1', calendarId: 'cal', transparency: 'transparent' });
  });
});
