import { describe, it, expect, vi, beforeEach } from 'vitest';
import { syncSchema } from '../../src/actions/sync';
import { createMockEvent, createSyncedEvent } from '../helpers/factories';
import type { EventWithCalendarId } from '../../src/types';
import { createMockCapabilities } from '../helpers/mock-capabilities';

// Still need to mock addEventLog since sync calls it as a pure function (not via caps)
vi.mock('../../src/actions/utils', () => ({
  addEventLog: vi.fn((event: EventWithCalendarId, message: string) => {
    const updatedEvent = { ...event };
    if (!updatedEvent.extendedProperties) {
      updatedEvent.extendedProperties = { private: {} };
    }
    if (!updatedEvent.extendedProperties.private) {
      updatedEvent.extendedProperties.private = {};
    }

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
  let caps: ReturnType<typeof createMockCapabilities>;

  beforeEach(() => {
    vi.clearAllMocks();

    sourceEvent = createMockEvent({
      id: 'source-event-123',
      calendarId: 'source-calendar@example.com',
      summary: 'Test Meeting',
      description: 'Important meeting',
    });

    targetCalendarId = 'target-calendar@example.com';

    caps = createMockCapabilities();
  });

  /** Helper: parse config into action and run the sync job */
  function runSyncJob(event: EventWithCalendarId, config: Record<string, unknown>): void {
    const action = syncSchema.parse(config);
    const result = action(event);
    expect(result.jobs).toHaveLength(1);
    result.jobs[0].run(caps);
  }

  describe('schema parsing', () => {
    it('should parse valid sync configuration into a function', () => {
      const config = {
        kind: 'sync' as const,
        targetCalendarId: 'target@example.com',
      };

      const action = syncSchema.parse(config);

      expect(typeof action).toBe('function');
    });

    it('should require targetCalendarId', () => {
      const invalidConfig = {
        kind: 'sync' as const,
        targetCalendarId: '',
      };

      expect(() => syncSchema.parse(invalidConfig)).toThrow();
    });

    it('should accept optional fields', () => {
      const config = {
        kind: 'sync' as const,
        targetCalendarId: 'target@example.com',
        excludeFields: ['location', 'attachments'],
        summaryTemplate: '{{event.summary}} (copy)',
        descriptionTemplate: 'Synced: {{event.description}}',
        eventLogTemplate: 'synced from {{calendar.source.id}}',
      };

      const action = syncSchema.parse(config);
      expect(typeof action).toBe('function');
    });
  });

  describe('action result shape', () => {
    it('should not modify source event (dirty: false)', () => {
      const config = { kind: 'sync' as const, targetCalendarId };
      const action = syncSchema.parse(config);

      const result = action(sourceEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent).toBe(sourceEvent);
    });

    it('should produce exactly one job', () => {
      const config = { kind: 'sync' as const, targetCalendarId };
      const action = syncSchema.parse(config);

      const result = action(sourceEvent);

      expect(result.jobs).toHaveLength(1);
      expect(result.jobs[0].label).toBe('sync');
    });
  });

  describe('P1 Policy: Logging Before IO', () => {
    it('should add logs to event BEFORE calling caps.calendar.insert', async () => {
      const { addEventLog } = await import('../../src/actions/utils');

      // Setup: no existing events in target calendar
      caps.calendar.upcoming = vi.fn(() => []);

      runSyncJob(sourceEvent, { kind: 'sync', targetCalendarId });

      // Verify: addEventLog called BEFORE caps.calendar.insert
      const addEventLogCalls = vi.mocked(addEventLog).mock.calls;
      const insertCalls = (caps.calendar.insert as ReturnType<typeof vi.fn>).mock
        .invocationCallOrder;

      expect(addEventLogCalls.length).toBeGreaterThan(0);
      expect(insertCalls.length).toBeGreaterThan(0);

      const lastLogCallOrder =
        vi.mocked(addEventLog).mock.invocationCallOrder[addEventLogCalls.length - 1];
      const firstInsertCallOrder = insertCalls[0];

      expect(lastLogCallOrder).toBeLessThan(firstInsertCallOrder);

      // Verify: the event passed to insert should contain the log
      const eventPassedToInsert = (caps.calendar.insert as ReturnType<typeof vi.fn>).mock
        .calls[0][0];
      expect(
        eventPassedToInsert.extendedProperties?.private?.['calendarWarden.log']
      ).toBeDefined();
    });

    it('should add logs to event BEFORE calling caps.calendar.patch', async () => {
      const { addEventLog } = await import('../../src/actions/utils');

      // Setup: existing synced event in target calendar
      const existingEvent = createSyncedEvent(sourceEvent.id!, sourceEvent.calendarId, {
        id: 'existing-event-456',
        calendarId: targetCalendarId,
        summary: 'Old Meeting Title',
        description: 'Old description',
      });

      caps.calendar.upcoming = vi.fn(() => [existingEvent]);

      runSyncJob(sourceEvent, { kind: 'sync', targetCalendarId });

      // Verify: addEventLog called BEFORE caps.calendar.patch
      const addEventLogCalls = vi.mocked(addEventLog).mock.calls;
      const patchCalls = (caps.calendar.patch as ReturnType<typeof vi.fn>).mock
        .invocationCallOrder;

      expect(addEventLogCalls.length).toBeGreaterThan(0);
      expect(patchCalls.length).toBeGreaterThan(0);

      const lastLogCallOrder =
        vi.mocked(addEventLog).mock.invocationCallOrder[addEventLogCalls.length - 1];
      const firstPatchCallOrder = patchCalls[0];

      expect(lastLogCallOrder).toBeLessThan(firstPatchCallOrder);

      // Verify: the event passed to patch should contain the log
      const eventPassedToPatch = (caps.calendar.patch as ReturnType<typeof vi.fn>).mock
        .calls[0][0];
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

      runSyncJob(alreadySyncedEvent, { kind: 'sync', targetCalendarId });

      // Should not call insert or patch
      expect(caps.calendar.insert).not.toHaveBeenCalled();
      expect(caps.calendar.patch).not.toHaveBeenCalled();
    });
  });

  describe('sync tracking', () => {
    it('should add source tracking extended properties to synced events', () => {
      // Setup: no existing events in target calendar
      caps.calendar.upcoming = vi.fn(() => []);

      runSyncJob(sourceEvent, { kind: 'sync', targetCalendarId });

      // Verify: created event has source tracking properties
      expect(caps.calendar.insert).toHaveBeenCalled();
      const eventPassedToInsert = (caps.calendar.insert as ReturnType<typeof vi.fn>).mock
        .calls[0][0];
      expect(
        eventPassedToInsert.extendedProperties?.private?.['calendarWarden.sourceEventId']
      ).toBe(sourceEvent.id);
      expect(
        eventPassedToInsert.extendedProperties?.private?.['calendarWarden.sourceCalendarId']
      ).toBe(sourceEvent.calendarId);
    });
  });
});
