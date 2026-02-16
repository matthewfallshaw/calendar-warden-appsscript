import { describe, it, expect, vi, beforeEach } from 'vitest';
import { syncSchema } from '../../src/actions/sync';
import { createMockEvent, createSyncedEvent } from '../helpers/factories';
import type { EventWithCalendarId } from '../../src/types';

// Mock the dependencies
vi.mock('../../src/calendar/events', () => ({
  patchCalendarEvent: vi.fn((event: EventWithCalendarId) => event),
  upcomingEvents: vi.fn(() => []),
}));

vi.mock('../../src/utils/templates', () => ({
  getCalendarName: vi.fn((id: string) => `Calendar ${id}`),
  processTemplate: vi.fn((template: string, _context: Record<string, string>) => template),
}));

vi.mock('../../src/actions/utils', () => ({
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
}));

describe('Sync Action', () => {
  let sourceEvent: EventWithCalendarId;
  let targetCalendarId: string;

  beforeEach(() => {
    vi.clearAllMocks();

    sourceEvent = createMockEvent({
      id: 'source-event-123',
      calendarId: 'source-calendar@example.com',
      summary: 'Test Meeting',
      description: 'Important meeting',
    });

    targetCalendarId = 'target-calendar@example.com';
  });

  describe('schema parsing', () => {
    it('should parse valid sync configuration', () => {
      const config = {
        type: 'sync' as const,
        targetCalendarId: 'target@example.com',
      };

      const action = syncSchema.parse(config);

      expect(action).toHaveProperty('type', 'sync');
      expect(action).toHaveProperty('transform');
      expect(action).toHaveProperty('sideEffect');
      expect(action).toHaveProperty('eventLogTemplate');
    });

    it('should require targetCalendarId', () => {
      const invalidConfig = {
        type: 'sync' as const,
        targetCalendarId: '',
      };

      expect(() => syncSchema.parse(invalidConfig)).toThrow();
    });

    it('should accept optional fields', () => {
      const config = {
        type: 'sync' as const,
        targetCalendarId: 'target@example.com',
        excludeFields: ['location', 'attachments'],
        summaryTransform: '{{event.summary}} (copy)',
        descriptionTransform: 'Synced: {{event.description}}',
        eventLogTemplate: 'synced from {{calendar.source.name}}',
      };

      const action = syncSchema.parse(config);
      expect(action.type).toBe('sync');
    });
  });

  describe('P1 Policy: Logging Before IO', () => {
    it('should add logs to event BEFORE calling Calendar.Events.insert', async () => {
      const { upcomingEvents } = await import('../../src/calendar/events');
      const { addEventLog } = await import('../../src/actions/utils');

      // Setup: no existing events in target calendar
      vi.mocked(upcomingEvents).mockReturnValue([]);

      const config = {
        type: 'sync' as const,
        targetCalendarId,
      };

      const action = syncSchema.parse(config);

      // Trigger side effect (creates new event)
      action.sideEffect?.(sourceEvent);

      // Verify: addEventLog called BEFORE Calendar.Events.insert
      const addEventLogCalls = vi.mocked(addEventLog).mock.calls;
      const insertCalls = vi.mocked(Calendar.Events!.insert).mock.invocationCallOrder;

      expect(addEventLogCalls.length).toBeGreaterThan(0);
      expect(insertCalls.length).toBeGreaterThan(0);

      // The critical assertion: addEventLog must be called before insert
      const lastLogCallOrder =
        vi.mocked(addEventLog).mock.invocationCallOrder[addEventLogCalls.length - 1];
      const firstInsertCallOrder = insertCalls[0];

      expect(lastLogCallOrder).toBeLessThan(firstInsertCallOrder);

      // Verify: the event passed to insert should contain the log
      const eventPassedToInsert = vi.mocked(Calendar.Events!.insert).mock.calls[0][0];
      expect(
        eventPassedToInsert.extendedProperties?.private?.['calendarWarden.log']
      ).toBeDefined();
    });

    it('should add logs to event BEFORE calling patchCalendarEvent', async () => {
      const { patchCalendarEvent, upcomingEvents } = await import('../../src/calendar/events');
      const { addEventLog } = await import('../../src/actions/utils');

      // Setup: existing synced event in target calendar
      const existingEvent = createSyncedEvent(sourceEvent.id!, sourceEvent.calendarId, {
        id: 'existing-event-456',
        calendarId: targetCalendarId,
        summary: 'Old Meeting Title',
        description: 'Old description',
      });

      vi.mocked(upcomingEvents).mockReturnValue([existingEvent]);

      const config = {
        type: 'sync' as const,
        targetCalendarId,
      };

      const action = syncSchema.parse(config);

      // Trigger side effect (updates existing event)
      action.sideEffect?.(sourceEvent);

      // Verify: addEventLog called BEFORE patchCalendarEvent
      const addEventLogCalls = vi.mocked(addEventLog).mock.calls;
      const patchCalls = vi.mocked(patchCalendarEvent).mock.invocationCallOrder;

      expect(addEventLogCalls.length).toBeGreaterThan(0);
      expect(patchCalls.length).toBeGreaterThan(0);

      // The critical assertion: addEventLog must be called before patch
      const lastLogCallOrder =
        vi.mocked(addEventLog).mock.invocationCallOrder[addEventLogCalls.length - 1];
      const firstPatchCallOrder = patchCalls[0];

      expect(lastLogCallOrder).toBeLessThan(firstPatchCallOrder);

      // Verify: the event passed to patch should contain the log
      const eventPassedToPatch = vi.mocked(patchCalendarEvent).mock.calls[0][0];
      expect(
        eventPassedToPatch.extendedProperties?.private?.['calendarWarden.log']
      ).toBeDefined();
    });
  });

  describe('loop prevention', () => {
    it('should not sync events that are already synced from elsewhere', () => {
      const alreadySyncedEvent = createSyncedEvent(
        'original-source-event',
        'original-source-calendar',
        sourceEvent
      );

      const config = {
        type: 'sync' as const,
        targetCalendarId,
      };

      const action = syncSchema.parse(config);
      action.sideEffect?.(alreadySyncedEvent);

      // Should not call insert or patch
      expect(Calendar.Events!.insert).not.toHaveBeenCalled();
    });
  });

  describe('sync tracking', () => {
    it('should add source tracking extended properties to synced events', async () => {
      const { upcomingEvents } = await import('../../src/calendar/events');

      // Setup: no existing events in target calendar
      vi.mocked(upcomingEvents).mockReturnValue([]);

      const config = {
        type: 'sync' as const,
        targetCalendarId,
      };

      const action = syncSchema.parse(config);
      action.sideEffect?.(sourceEvent);

      // Verify: created event has source tracking properties
      expect(Calendar.Events!.insert).toHaveBeenCalled();
      const eventPassedToInsert = vi.mocked(Calendar.Events!.insert).mock.calls[0][0];
      expect(
        eventPassedToInsert.extendedProperties?.private?.['calendarWarden.sourceEventId']
      ).toBe(sourceEvent.id);
      expect(
        eventPassedToInsert.extendedProperties?.private?.['calendarWarden.sourceCalendarId']
      ).toBe(sourceEvent.calendarId);
    });
  });
});
