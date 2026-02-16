import { vi } from 'vitest';
import type { EventWithCalendarId } from '../../src/types';

/**
 * Mock for calendar events module
 */
export function mockCalendarEvents() {
  return {
    patchCalendarEvent: vi.fn((event: EventWithCalendarId) => event),
    upcomingEvents: vi.fn(() => []),
  };
}

/**
 * Mock for template utilities
 */
export function mockTemplates() {
  return {
    getCalendarName: vi.fn((id: string) => `Calendar ${id}`),
    processTemplate: vi.fn((template: string, _context: Record<string, string>) => template),
  };
}

/**
 * Mock for action utilities with realistic addEventLog behavior
 */
export function mockActionUtils() {
  return {
    addEventLog: vi.fn((event: EventWithCalendarId, message: string) => {
      const updatedEvent = { ...event };
      if (!updatedEvent.extendedProperties) {
        updatedEvent.extendedProperties = { private: {} };
      }
      if (!updatedEvent.extendedProperties.private) {
        updatedEvent.extendedProperties.private = {};
      }

      // Add to log array
      const existingLog = updatedEvent.extendedProperties.private['calendarWarden.log'];
      const logArray = existingLog ? JSON.parse(existingLog) : [];
      const timestamp = new Date().toISOString();
      logArray.push(`${timestamp}: ${message}`);
      updatedEvent.extendedProperties.private['calendarWarden.log'] = JSON.stringify(logArray);

      return updatedEvent;
    }),
  };
}

/**
 * Setup all common mocks for sync tests
 */
export function setupSyncMocks() {
  const calendarEvents = mockCalendarEvents();
  const templates = mockTemplates();
  const actionUtils = mockActionUtils();

  vi.doMock('../../src/calendar/events', () => calendarEvents);
  vi.doMock('../../src/utils/templates', () => templates);
  vi.doMock('../../src/actions/utils', () => actionUtils);

  return {
    calendarEvents,
    templates,
    actionUtils,
  };
}
