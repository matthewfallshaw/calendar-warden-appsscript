import { describe, it, expect, vi, beforeEach } from 'vitest';
import { applyActions, makeEventBe } from '../../src/rules/actions';
import type { EventWithCalendarId, Actions, Report } from '../../src/types';
import { TransparencyAction } from '../../src/types';
import { ACTION_MAKE_FREE, ACTION_MAKE_BUSY } from '../../src/config/constants';

// Mock the calendar events module
vi.mock('../../src/calendar/events', () => ({
  patchCalendarEvent: vi.fn((event: EventWithCalendarId) => ({ ...event, patched: true })),
}));

describe('actions', () => {
  let mockEvent: EventWithCalendarId;

  beforeEach(() => {
    mockEvent = {
      id: 'test-event-id',
      calendarId: 'test-calendar-id',
      summary: 'Test Event',
      description: 'Test description',
      transparency: 'opaque',
      reminders: { useDefault: true },
    };
    vi.clearAllMocks();
  });

  describe('applyActions', () => {
    it('should remove alerts when removeAlerts is true', () => {
      const actions: Actions = { removeAlerts: true };
      const result = applyActions(mockEvent, actions);

      expect(result.reminders).toBeUndefined();
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id alerts removed by rule');
    });

    it('should make event free when transparency action is MakeFree', () => {
      const actions: Actions = { transparency: TransparencyAction.MakeFree };
      const result = applyActions(mockEvent, actions);

      expect(result.transparency).toBe('transparent');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id rule applying makeFree action');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id made free');
    });

    it('should make event busy when transparency action is MakeBusy', () => {
      mockEvent.transparency = 'transparent'; // Start with transparent to test the busy action
      const actions: Actions = { transparency: TransparencyAction.MakeBusy };
      const result = applyActions(mockEvent, actions);

      expect(result.transparency).toBe('opaque');
      expect(result.description).toBe('Test description\n[busy]');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id rule applying makeBusy action');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id made busy');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id [busy] tag added to description');
    });

    it('should apply multiple actions in sequence', () => {
      const actions: Actions = {
        removeAlerts: true,
        transparency: TransparencyAction.MakeFree,
      };
      const result = applyActions(mockEvent, actions);

      expect(result.reminders).toBeUndefined();
      expect(result.transparency).toBe('transparent');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id alerts removed by rule');
      expect(Logger.log).toHaveBeenCalledWith('event: test-event-id rule applying makeFree action');
    });

    it('should return unchanged event when no actions specified', () => {
      const actions: Actions = {};
      const result = applyActions(mockEvent, actions);

      expect(result).toEqual(mockEvent);
    });
  });

  describe('makeEventBe', () => {
    it('should make event free when action is ACTION_MAKE_FREE', () => {
      const result: Report = makeEventBe(ACTION_MAKE_FREE, mockEvent);

      expect(result.event.transparency).toBe('transparent');
      expect(result.message).toContain('made <em>free</em>');
    });

    it('should make event busy when action is ACTION_MAKE_BUSY', () => {
      mockEvent.transparency = 'transparent'; // Start with transparent to test the busy action
      const result: Report = makeEventBe(ACTION_MAKE_BUSY, mockEvent);

      expect(result.event.transparency).toBe('opaque');
      expect(result.event.description).toBe('Test description\n[busy]');
      expect(result.message).toContain('made <em>busy</em>');
    });

    it('should throw error for unrecognized action', () => {
      expect(() => makeEventBe('invalidAction', mockEvent)).toThrow(
        'Unrecognised action `invalidAction`'
      );
    });
  });

  describe('makeEventBeFree internal logic', () => {
    it('should return "already free" message when event is already transparent', () => {
      mockEvent.transparency = 'transparent';
      const result: Report = makeEventBe(ACTION_MAKE_FREE, mockEvent);

      expect(result.message).toBe('already <em>free</em>');
      expect(result.event.transparency).toBe('transparent');
    });

    it('should make opaque event transparent', () => {
      mockEvent.transparency = 'opaque';
      const result: Report = makeEventBe(ACTION_MAKE_FREE, mockEvent);

      expect(result.event.transparency).toBe('transparent');
      expect(result.message).toBe('made <em>free</em>');
    });

    it('should remove [busy] tag from description', () => {
      mockEvent.description = 'Test description\n[busy]';
      const result: Report = makeEventBe(ACTION_MAKE_FREE, mockEvent);

      expect(result.event.description).toBe('Test description');
      expect(result.message).toContain('(<code>[busy]</code> removed from description)');
    });

    it('should handle [busy] tag without newline', () => {
      mockEvent.description = 'Test description[busy]';
      const result: Report = makeEventBe(ACTION_MAKE_FREE, mockEvent);

      expect(result.event.description).toBe('Test description');
    });

    it('should handle events without description', () => {
      mockEvent.description = undefined;
      const result: Report = makeEventBe(ACTION_MAKE_FREE, mockEvent);

      expect(result.event.transparency).toBe('transparent');
      expect(result.message).toBe('made <em>free</em>');
    });
  });

  describe('makeEventBeBusy internal logic', () => {
    it('should return "already busy" message when event is already opaque', () => {
      mockEvent.transparency = 'opaque';
      mockEvent.description = 'Test description\n[busy]';
      const result: Report = makeEventBe(ACTION_MAKE_BUSY, mockEvent);

      expect(result.message).toContain('already <em>busy</em>');
      expect(result.message).toContain('(<code>[busy]</code> already present in description)');
    });

    it('should make transparent event opaque and add [busy] tag', () => {
      mockEvent.transparency = 'transparent';
      const result: Report = makeEventBe(ACTION_MAKE_BUSY, mockEvent);

      expect(result.event.transparency).toBe('opaque');
      expect(result.event.description).toBe('Test description\n[busy]');
      expect(result.message).toBe('made <em>busy</em>');
    });

    it('should add [busy] tag to event without description', () => {
      mockEvent.description = undefined;
      const result: Report = makeEventBe(ACTION_MAKE_BUSY, mockEvent);

      expect(result.event.description).toBe('[busy]');
    });

    it('should not duplicate [busy] tag if already present', () => {
      mockEvent.description = 'Test description\n[busy]';
      const result: Report = makeEventBe(ACTION_MAKE_BUSY, mockEvent);

      expect(result.event.description).toBe('Test description\n[busy]');
      expect(result.message).toContain('(<code>[busy]</code> already present in description)');
    });
  });

  describe('removeAlerts internal logic', () => {
    it('should remove reminders entirely when they exist', () => {
      mockEvent.reminders = { useDefault: true };
      const actions: Actions = { removeAlerts: true };
      const result = applyActions(mockEvent, actions);

      expect(result.reminders).toBeUndefined();
    });

    it('should create reminders object with useDefault false when none exists', () => {
      mockEvent.reminders = undefined;
      const actions: Actions = { removeAlerts: true };
      const result = applyActions(mockEvent, actions);

      expect(result.reminders?.useDefault).toBe(false);
    });

    it('should handle existing reminders with overrides by removing them entirely', () => {
      mockEvent.reminders = {
        useDefault: true,
        overrides: [{ method: 'email', minutes: 10 }],
      };
      const actions: Actions = { removeAlerts: true };
      const result = applyActions(mockEvent, actions);

      expect(result.reminders).toBeUndefined();
    });
  });
});