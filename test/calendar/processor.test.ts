import { describe, it, expect, vi, beforeEach } from 'vitest';
import { checkAndFixCalendar } from '../../src/calendar/processor';
import type { EventWithCalendarId, Rule } from '../../src/types';

// Mock all dependencies
vi.mock('../../src/config/properties', () => ({
  getProperty: vi.fn(),
}));

vi.mock('../../src/rules/storage', () => ({
  getRulesFromProperties: vi.fn(),
}));

vi.mock('../../src/rules/recursive-matcher', () => ({
  evaluateRecursiveMatcher: vi.fn(),
}));

vi.mock('../../src/actions/registry', () => ({
  applyAction: vi.fn(),
}));

vi.mock('../../src/calendar/events', () => ({
  upcomingEvents: vi.fn(),
}));

// Nag system temporarily disabled during migration

import { getProperty } from '../../src/config/properties';
import { getRulesFromProperties } from '../../src/rules/storage';
import { evaluateRecursiveMatcher } from '../../src/rules/recursive-matcher';
import { applyAction } from '../../src/actions/registry';
import { upcomingEvents } from '../../src/calendar/events';
// Nag imports removed during migration

describe('checkAndFixCalendar', () => {
  const mockCalendarId = 'test-calendar@example.com';
  const mockDefaultCalendar = 'default-calendar@example.com';

  let mockEvent: EventWithCalendarId;
  let mockRule: Rule;
  let mockAction: any;

  beforeEach(() => {
    mockEvent = {
      id: 'test-event-1',
      calendarId: mockCalendarId,
      summary: 'Test Event',
      description: 'Test description',
      transparency: 'opaque',
    };

    mockAction = {
      type: 'makeFree',
      transform: vi.fn((event: EventWithCalendarId) => ({ ...event, transparency: 'transparent' })),
      eventLogTemplate: vi.fn(() => 'made free'),
    };

    mockRule = {
      calendarId: new RegExp(mockCalendarId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')),
      name: 'Test Rule',
      matcher: {},
      actions: [mockAction],
      continue: false,
    };

    // Reset all mocks
    vi.clearAllMocks();

    // Setup default mock implementations
    vi.mocked(getProperty).mockImplementation((key: string) => {
      if (key === 'defaultCalendar') return mockDefaultCalendar;
      return '';
    });

    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: {
        rules: [mockRule],
        notifiables: [],
      },
    });

    vi.mocked(upcomingEvents).mockReturnValue([mockEvent]);
    vi.mocked(evaluateRecursiveMatcher).mockReturnValue(false);
    vi.mocked(applyAction).mockReturnValue({ event: mockEvent });
  });

  describe('basic functionality', () => {
    it('should process calendar events successfully', () => {
      checkAndFixCalendar(mockCalendarId);

      expect(upcomingEvents).toHaveBeenCalledWith(mockCalendarId);
      expect(getRulesFromProperties).toHaveBeenCalled();
      expect(console.log).toHaveBeenCalledWith(
        `checkAndFixCalendar: processing calendar ${mockCalendarId}`
      );
    });

    it('should return empty array when rules parsing fails', () => {
      vi.mocked(getRulesFromProperties).mockReturnValue({
        ok: false,
        error: new Error('Parse error'),
      });

      const result = checkAndFixCalendar(mockCalendarId);

      expect(result).toEqual([]);
      expect(console.error).toHaveBeenCalledWith('Failed to parse rules:', expect.any(Error));
    });

    it('should apply actions to matching events', () => {
      const transformedEvent = { ...mockEvent, transparency: 'transparent' };
      vi.mocked(evaluateRecursiveMatcher).mockReturnValue(true);
      vi.mocked(applyAction).mockReturnValue({ event: transformedEvent });

      checkAndFixCalendar(mockCalendarId);

      expect(evaluateRecursiveMatcher).toHaveBeenCalledWith(mockRule.matcher, mockEvent);
      expect(applyAction).toHaveBeenCalledWith(mockAction, mockEvent);
      expect(console.log).toHaveBeenCalledWith(`event: ${mockEvent.id} matched ${mockRule.name}`);
    });

    it('should not apply actions to non-matching events', () => {
      vi.mocked(evaluateRecursiveMatcher).mockReturnValue(false);

      checkAndFixCalendar(mockCalendarId);

      expect(applyAction).not.toHaveBeenCalled();
    });
  });

});