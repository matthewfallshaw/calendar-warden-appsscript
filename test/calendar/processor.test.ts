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

vi.mock('../../src/rules/matcher', () => ({
  eventMatchesRule: vi.fn(),
}));

vi.mock('../../src/rules/actions', () => ({
  applyActions: vi.fn(),
}));

vi.mock('../../src/calendar/events', () => ({
  upcomingEvents: vi.fn(),
}));

vi.mock('../../src/notifications/nag', () => ({
  analyzeAllNagStatus: vi.fn(),
  sendConsolidatedIssueEmail: vi.fn(),
  updateAllNagTimestamps: vi.fn(),
}));

import { getProperty } from '../../src/config/properties';
import { getRulesFromProperties } from '../../src/rules/storage';
import { eventMatchesRule } from '../../src/rules/matcher';
import { applyActions } from '../../src/rules/actions';
import { upcomingEvents } from '../../src/calendar/events';
import {
  analyzeAllNagStatus,
  sendConsolidatedIssueEmail,
  updateAllNagTimestamps,
} from '../../src/notifications/nag';

describe('checkAndFixCalendar', () => {
  const mockCalendarId = 'test-calendar@example.com';
  const mockDefaultCalendar = 'default-calendar@example.com';

  let mockEvent: EventWithCalendarId;
  let mockRule: Rule;

  beforeEach(() => {
    mockEvent = {
      id: 'test-event-1',
      calendarId: mockCalendarId,
      summary: 'Test Event',
      description: 'Test description',
      transparency: 'opaque',
    };

    mockRule = {
      matcher: {
        calendarId: mockCalendarId,
        summaryRegex: undefined,
        descriptionRegex: undefined,
      },
      actions: {
        transparency: 'makeFree' as any,
      },
    };

    // Reset all mocks
    vi.clearAllMocks();

    // Setup default mock implementations
    vi.mocked(getProperty).mockImplementation((key: string) => {
      if (key === 'defaultCalendar') return mockDefaultCalendar;
      return undefined;
    });

    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: {
        validRules: [mockRule],
        invalidRules: [],
      },
    });

    vi.mocked(upcomingEvents).mockReturnValue([mockEvent]);
    vi.mocked(eventMatchesRule).mockReturnValue(false);
    vi.mocked(applyActions).mockImplementation((event) => event);
    
    vi.mocked(analyzeAllNagStatus).mockReturnValue({
      needsEmail: false,
      allIssues: [],
      issuesToNag: [],
      issuesSkipped: [],
    });
  });

  describe('basic functionality', () => {
    it('should process calendar events successfully', () => {
      const result = checkAndFixCalendar(mockCalendarId);

      expect(upcomingEvents).toHaveBeenCalledWith(mockCalendarId);
      expect(getRulesFromProperties).toHaveBeenCalled();
      expect(Logger.log).toHaveBeenCalledWith(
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
      vi.mocked(eventMatchesRule).mockReturnValue(true);
      vi.mocked(applyActions).mockReturnValue(transformedEvent);

      checkAndFixCalendar(mockCalendarId);

      expect(eventMatchesRule).toHaveBeenCalledWith(mockEvent, mockRule.matcher);
      expect(applyActions).toHaveBeenCalledWith(mockEvent, mockRule.actions);
      expect(Logger.log).toHaveBeenCalledWith(
        `event: ${mockEvent.id} matched rule for calendar ${mockRule.matcher.calendarId}`
      );
    });

    it('should not apply actions to non-matching events', () => {
      vi.mocked(eventMatchesRule).mockReturnValue(false);

      checkAndFixCalendar(mockCalendarId);

      expect(applyActions).not.toHaveBeenCalled();
    });
  });

  describe('non-compliant events detection', () => {
    beforeEach(() => {
      vi.mocked(getProperty).mockImplementation((key: string) => {
        if (key === 'defaultCalendar') return mockCalendarId; // Make this the default calendar
        return undefined;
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

      const result = checkAndFixCalendar(mockCalendarId);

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

  describe('email notifications', () => {
    it('should send email when needed', () => {
      vi.mocked(analyzeAllNagStatus).mockReturnValue({
        needsEmail: true,
        allIssues: [{ type: 'event', nagKey: 'test-key', item: mockEvent }],
        issuesToNag: [{ type: 'event', nagKey: 'test-key', item: mockEvent }],
        issuesSkipped: [],
      });

      const result = checkAndFixCalendar(mockCalendarId);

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
        return undefined;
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

  describe('logging', () => {
    it('should log processing summary', () => {
      const events = [
        { ...mockEvent, transparency: 'transparent' }, // compliant (transparent)
        { ...mockEvent, id: 'test-event-2', description: 'Test description\n[busy]' }, // compliant (tagged busy)
      ];
      vi.mocked(upcomingEvents).mockReturnValue(events);
      vi.mocked(getProperty).mockImplementation((key: string) => {
        if (key === 'defaultCalendar') return mockCalendarId;
        return undefined;
      });

      checkAndFixCalendar(mockCalendarId);

      expect(Logger.log).toHaveBeenCalledWith(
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

      expect(Logger.log).toHaveBeenCalledWith(
        'nag summary: 1 to nag (1 rules, 0 events), 1 skipped (0 rules, 1 events)'
      );
    });
  });
});