import { describe, it, expect, vi, beforeEach } from 'vitest';
import { checkAndFixCalendar } from '../../src/calendar/processor';
import type { EventWithCalendarId, Rule } from '../../src/types';
import { createMockCapabilities } from '../helpers/mock-capabilities';

// Mock dependencies (except calendar IO, which is now via caps)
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

import { getProperty } from '../../src/config/properties';
import { getRulesFromProperties } from '../../src/rules/storage';
import { evaluateRecursiveMatcher } from '../../src/rules/recursive-matcher';
import { applyAction } from '../../src/actions/registry';

describe('checkAndFixCalendar', () => {
  const mockCalendarId = 'test-calendar@example.com';
  const mockDefaultCalendar = 'default-calendar@example.com';

  let mockEvent: EventWithCalendarId;
  let mockRule: Rule;
  let mockAction: any;
  let caps: ReturnType<typeof createMockCapabilities>;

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
      transform: vi.fn((event: EventWithCalendarId) => ({
        ...event,
        transparency: 'transparent',
      })),
      eventLogTemplate: vi.fn(() => 'made free'),
    };

    mockRule = {
      calendarId: new RegExp(mockCalendarId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')),
      name: 'Test Rule',
      matcher: {},
      actions: [mockAction],
      continue: false,
    };

    caps = createMockCapabilities();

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

    caps.calendar.upcoming = vi.fn(() => [mockEvent]);
    vi.mocked(evaluateRecursiveMatcher).mockReturnValue(false);
    vi.mocked(applyAction).mockReturnValue({ event: mockEvent });
  });

  describe('basic functionality', () => {
    it('should process calendar events successfully', () => {
      checkAndFixCalendar(mockCalendarId, caps);

      expect(caps.calendar.upcoming).toHaveBeenCalledWith(mockCalendarId);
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

      const result = checkAndFixCalendar(mockCalendarId, caps);

      expect(result).toEqual([]);
      expect(console.error).toHaveBeenCalledWith('Failed to parse rules:', expect.any(Error));
    });

    it('should apply actions to matching events', () => {
      const transformedEvent = { ...mockEvent, transparency: 'transparent' };
      vi.mocked(evaluateRecursiveMatcher).mockReturnValue(true);
      vi.mocked(applyAction).mockReturnValue({ event: transformedEvent });

      checkAndFixCalendar(mockCalendarId, caps);

      expect(evaluateRecursiveMatcher).toHaveBeenCalledWith(mockRule.matcher, mockEvent);
      expect(applyAction).toHaveBeenCalledWith(mockAction, mockEvent, caps);
      expect(console.log).toHaveBeenCalledWith(`event: ${mockEvent.id} matched ${mockRule.name}`);
    });

    it('should not apply actions to non-matching events', () => {
      vi.mocked(evaluateRecursiveMatcher).mockReturnValue(false);

      checkAndFixCalendar(mockCalendarId, caps);

      expect(applyAction).not.toHaveBeenCalled();
    });
  });
});
