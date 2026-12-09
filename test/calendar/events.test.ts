import { describe, it, expect, vi } from 'vitest';
import { getCalendarEvent } from '../../src/calendar/events';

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
