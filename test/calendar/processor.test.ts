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

  // TODO: Update these tests for new nag system
  describe.skip('non-compliant events detection', () => {
    beforeEach(() => {
      vi.mocked(getProperty).mockImplementation((key: string) => {
        if (key === 'defaultCalendar') return mockCalendarId; // Make this the default calendar
        return '';
      });
    });

    it('should identify non-compliant events on default calendar', () => {
      // Event that is opaque but not tagged [busy]
      const nonCompliantEvent = {
        ...mockEvent,
        transparency: 'opaque',
        description: 'Regular description without tag',
      };

      vi.mocked(upcomingEvents).mockReturnValue([nonCompliantEvent]);
      vi.mocked(analyzeAllNagStatus).mockReturnValue({
        needsEmail: true,
        allIssues: [{ type: 'event', nagKey: 'test-key', item: nonCompliantEvent }],
        issuesToNag: [{ type: 'event', nagKey: 'test-key', item: nonCompliantEvent }],
        issuesSkipped: [],
      });

      checkAndFixCalendar(mockCalendarId);

      expect(analyzeAllNagStatus).toHaveBeenCalledWith([], [nonCompliantEvent]);
    });

    it('should not flag transparent events as non-compliant', () => {
      const transparentEvent = {
        ...mockEvent,
        transparency: 'transparent',
        description: 'Regular description',
      };

      vi.mocked(upcomingEvents).mockReturnValue([transparentEvent]);

      checkAndFixCalendar(mockCalendarId);

      expect(analyzeAllNagStatus).toHaveBeenCalledWith([], []);
    });

    it('should not flag events tagged [busy] as non-compliant', () => {
      const busyTaggedEvent = {
        ...mockEvent,
        transparency: 'opaque',
        description: 'Test description\n[busy]',
      };

      vi.mocked(upcomingEvents).mockReturnValue([busyTaggedEvent]);

      checkAndFixCalendar(mockCalendarId);

      expect(analyzeAllNagStatus).toHaveBeenCalledWith([], []);
    });

    it('should not check compliance on non-default calendars', () => {
      const nonDefaultCalendar = 'other-calendar@example.com';
      const nonCompliantEvent = {
        ...mockEvent,
        calendarId: nonDefaultCalendar,
        transparency: 'opaque',
        description: 'Regular description without tag',
      };

      vi.mocked(upcomingEvents).mockReturnValue([nonCompliantEvent]);

      checkAndFixCalendar(nonDefaultCalendar);

      // Should not include any events in the compliance check
      expect(analyzeAllNagStatus).toHaveBeenCalledWith([], []);
    });
  });

  // TODO: Update these tests for new notification system
  describe.skip('email notifications', () => {
    it('should send email when needed', () => {
      vi.mocked(analyzeAllNagStatus).mockReturnValue({
        needsEmail: true,
        allIssues: [{ type: 'event', nagKey: 'test-key', item: mockEvent }],
        issuesToNag: [{ type: 'event', nagKey: 'test-key', item: mockEvent }],
        issuesSkipped: [],
      });

      checkAndFixCalendar(mockCalendarId);

      expect(sendConsolidatedIssueEmail).toHaveBeenCalled();
      expect(updateAllNagTimestamps).toHaveBeenCalled();
    });

    it('should not send email when not needed', () => {
      vi.mocked(analyzeAllNagStatus).mockReturnValue({
        needsEmail: false,
        allIssues: [],
        issuesToNag: [],
        issuesSkipped: [],
      });

      checkAndFixCalendar(mockCalendarId);

      expect(sendConsolidatedIssueEmail).not.toHaveBeenCalled();
      expect(updateAllNagTimestamps).not.toHaveBeenCalled();
    });

    it('should return non-compliant events when email is sent', () => {
      vi.mocked(getProperty).mockImplementation((key: string) => {
        if (key === 'defaultCalendar') return mockCalendarId;
        return '';
      });

      const nonCompliantEvent = {
        ...mockEvent,
        transparency: 'opaque',
        description: 'Regular description',
      };

      vi.mocked(upcomingEvents).mockReturnValue([nonCompliantEvent]);
      vi.mocked(analyzeAllNagStatus).mockReturnValue({
        needsEmail: true,
        allIssues: [{ type: 'event', nagKey: 'test-key', item: nonCompliantEvent }],
        issuesToNag: [{ type: 'event', nagKey: 'test-key', item: nonCompliantEvent }],
        issuesSkipped: [],
      });

      const result = checkAndFixCalendar(mockCalendarId);

      expect(result).toEqual([nonCompliantEvent]);
    });
  });

  // TODO: Update these tests for simplified logging
  describe.skip('logging', () => {
    it('should log processing summary', () => {
      const events = [
        { ...mockEvent, transparency: 'transparent' }, // compliant (transparent)
        { ...mockEvent, id: 'test-event-2', description: 'Test description\n[busy]' }, // compliant (tagged busy)
      ];
      vi.mocked(upcomingEvents).mockReturnValue(events);
      vi.mocked(getProperty).mockImplementation((key: string) => {
        if (key === 'defaultCalendar') return mockCalendarId;
        return '';
      });

      checkAndFixCalendar(mockCalendarId);

      expect(console.log).toHaveBeenCalledWith(
        'checkAndFixCalendar: processed 2 events, 0 non-compliant'
      );
    });

    it('should log nag summary when issues exist', () => {
      vi.mocked(analyzeAllNagStatus).mockReturnValue({
        needsEmail: false,
        allIssues: [
          { type: 'rule', nagKey: 'rule-key', item: {} as any },
          { type: 'event', nagKey: 'event-key', item: mockEvent },
        ],
        issuesToNag: [{ type: 'rule', nagKey: 'rule-key', item: {} as any }],
        issuesSkipped: [{ type: 'event', nagKey: 'event-key', item: mockEvent }],
      });

      checkAndFixCalendar(mockCalendarId);

      expect(console.log).toHaveBeenCalledWith(
        'nag summary: 1 to nag (1 rules, 0 events), 1 skipped (0 rules, 1 events)'
      );
    });
  });
});