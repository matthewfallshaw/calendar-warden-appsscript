import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { Action } from '../../src/actions/Action';
import { applyAction, createSimpleAction } from '../../src/actions/utils';
import type { EventWithCalendarId } from '../../src/types';
import { createMockCapabilities } from '../helpers/mock-capabilities';

vi.mock('../../src/config/properties', () => ({
  getProperty: vi.fn((key) => {
    if (key === 'selfLink') return 'https://script.google.com/test';
    return undefined;
  }),
}));

describe('action utils', () => {
  let mockEvent: EventWithCalendarId;
  let mockAction: Action;
  const caps = createMockCapabilities();

  beforeEach(() => {
    mockEvent = {
      id: 'test-event',
      calendarId: 'test-calendar@example.com',
      summary: 'Test Event',
      description: 'Test description',
      transparency: 'opaque',
    };

    mockAction = {
      kind: 'testAction',
      transform: vi.fn((event) => ({ ...event, transparency: 'transparent' })),
      eventLogTemplate: vi.fn(() => 'test action applied'),
      sideEffect: vi.fn(),
      templateGenerators: vi.fn(() => ({ 'test.key': 'test value' })),
    };

    vi.clearAllMocks();
    // Reset caps.calendar.patch to return the event it receives
    caps.calendar.patch = vi.fn((event: EventWithCalendarId) => event);
  });

  describe('applyAction', () => {
    it('should apply action and return report', () => {
      const result = applyAction(mockAction, mockEvent, caps);

      expect(mockAction.transform).toHaveBeenCalledWith(mockEvent);
      expect(result).toHaveProperty('event');
      expect(result.event.transparency).toBe('transparent');
    });

    it('should patch event when changes are detected', () => {
      applyAction(mockAction, mockEvent, caps);

      expect(caps.calendar.patch).toHaveBeenCalled();
    });

    it('should not patch event when no changes detected', () => {
      mockAction.transform = vi.fn((event) => event); // No changes

      applyAction(mockAction, mockEvent, caps);

      expect(caps.calendar.patch).not.toHaveBeenCalled();
    });

    it('should call side effects if present', () => {
      applyAction(mockAction, mockEvent, caps);

      expect(mockAction.sideEffect).toHaveBeenCalled();
    });

    it('should not call side effects if not defined', () => {
      mockAction.sideEffect = undefined;

      expect(() => applyAction(mockAction, mockEvent, caps)).not.toThrow();
    });

    it('should log action application', () => {
      applyAction(mockAction, mockEvent, caps);

      expect(mockAction.eventLogTemplate).toHaveBeenCalled();
      expect(console.log).toHaveBeenCalledWith(
        expect.stringContaining('Applied testAction to event test-event')
      );
    });

    it('should add event logging when event changes', () => {
      const result = applyAction(mockAction, mockEvent, caps);

      // Should add extended properties with log
      expect(result.event.extendedProperties).toBeDefined();
      expect(result.event.extendedProperties!.private).toBeDefined();
      expect(result.event.extendedProperties!.private!['calendarWarden.log']).toBeDefined();

      // Should add log block to description
      expect(result.event.description).toContain('[[ Calendar Warden actions:');
      expect(result.event.description).toContain('test action applied');
    });

    it('should not modify event logging when no changes detected', () => {
      mockAction.transform = vi.fn((event) => event); // No changes

      const result = applyAction(mockAction, mockEvent, caps);

      expect(result.event.extendedProperties).toBeUndefined();
      expect(result.event.description).not.toContain('[[ Calendar Warden actions:');
    });

    it('should update existing log block if present', () => {
      mockEvent.description =
        'Test description\n\n[[ Calendar Warden actions:\n  - 2023-01-01: previous action\n\n  <link>\n]]';

      const result = applyAction(mockAction, mockEvent, caps);

      expect(result.event.description).toContain('previous action');
      expect(result.event.description).toContain('test action applied');
    });
  });

  describe('createSimpleAction', () => {
    it('should create makeFree action', () => {
      const action = createSimpleAction('makeFree');

      expect(action.kind).toBe('makeFree');
      expect(typeof action.transform).toBe('function');
      expect(typeof action.eventLogTemplate).toBe('function');
    });

    it('should create makeBusy action', () => {
      const action = createSimpleAction('makeBusy');

      expect(action.kind).toBe('makeBusy');
      expect(typeof action.transform).toBe('function');
      expect(typeof action.eventLogTemplate).toBe('function');
    });

    it('should create removeAlerts action', () => {
      const action = createSimpleAction('removeAlerts');

      expect(action.kind).toBe('removeAlerts');
      expect(typeof action.transform).toBe('function');
      expect(typeof action.eventLogTemplate).toBe('function');
    });
  });

  describe('deep equality checking', () => {
    it('should detect no changes when objects are identical', () => {
      mockAction.transform = vi.fn((event) => event);

      applyAction(mockAction, mockEvent, caps);

      expect(caps.calendar.patch).not.toHaveBeenCalled();
    });

    it('should detect changes when objects are different', () => {
      mockAction.transform = vi.fn((event) => ({ ...event, transparency: 'transparent' }));

      applyAction(mockAction, mockEvent, caps);

      expect(caps.calendar.patch).toHaveBeenCalled();
    });

    it('should detect nested changes', () => {
      mockAction.transform = vi.fn((event) => ({
        ...event,
        reminders: { useDefault: false },
      }));

      applyAction(mockAction, mockEvent, caps);

      expect(caps.calendar.patch).toHaveBeenCalled();
    });
  });
});
