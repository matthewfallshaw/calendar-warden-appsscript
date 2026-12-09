import { vi } from 'vitest';
import type { Capabilities } from '../../src/capabilities';
import type { EventWithCalendarId } from '../../src/types';

/**
 * Create a mock Capabilities where every method is a vi.fn().
 * Callers can override individual methods or set up return values as needed.
 */
export function createMockCapabilities(): Capabilities & {
  calendar: { [K in keyof Capabilities['calendar']]: ReturnType<typeof vi.fn> };
  log: ReturnType<typeof vi.fn>;
} {
  return {
    calendar: {
      upcoming: vi.fn((): EventWithCalendarId[] => []),
      patch: vi.fn((_read: EventWithCalendarId, updated: EventWithCalendarId) => updated),
      insert: vi.fn((event: EventWithCalendarId, _calendarId: string) => ({
        ...event,
        id: event.id || 'new-event-id',
      })),
      get: vi.fn((): EventWithCalendarId | null => null),
      nameOf: vi.fn((calendarId: string) => `Calendar ${calendarId}`),
    },
    log: vi.fn(),
  };
}
