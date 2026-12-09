import { TRANSPARENCY } from '../../src/types/rules';
import type { EventWithCalendarId } from '../../src/types';

/**
 * Factory function for creating test events
 */
export function createMockEvent(overrides?: Partial<EventWithCalendarId>): EventWithCalendarId {
  return {
    id: 'test-event-123',
    calendarId: 'test-calendar@example.com',
    summary: 'Test Event',
    description: 'Test description',
    start: { dateTime: '2025-11-05T10:00:00Z' },
    end: { dateTime: '2025-11-05T11:00:00Z' },
    transparency: TRANSPARENCY.opaque,
    ...overrides,
  };
}

/**
 * Factory function for creating synced events with source tracking
 */
export function createSyncedEvent(
  sourceEventId: string,
  sourceCalendarId: string,
  overrides?: Partial<EventWithCalendarId>
): EventWithCalendarId {
  return createMockEvent({
    ...overrides,
    extendedProperties: {
      private: {
        'calendarWarden.sourceEventId': sourceEventId,
        'calendarWarden.sourceCalendarId': sourceCalendarId,
        ...overrides?.extendedProperties?.private,
      },
    },
  });
}

/**
 * Factory function for creating events with logs
 */
export function createEventWithLog(
  logEntries: string[],
  overrides?: Partial<EventWithCalendarId>
): EventWithCalendarId {
  return createMockEvent({
    ...overrides,
    extendedProperties: {
      private: {
        'calendarWarden.log': JSON.stringify(logEntries),
        ...overrides?.extendedProperties?.private,
      },
    },
  });
}
