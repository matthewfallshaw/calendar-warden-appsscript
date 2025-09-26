import { describe, it, expect, beforeEach } from 'vitest';
import { eventMatchesRule } from '../../src/rules/matcher';
import type { EventWithCalendarId, Matcher } from '../../src/types';

describe('eventMatchesRule', () => {
  let mockEvent: EventWithCalendarId;

  beforeEach(() => {
    mockEvent = {
      id: 'test-event',
      calendarId: 'test-calendar@example.com',
      summary: 'Test Meeting',
      description: 'This is a test meeting description',
    };
  });

  describe('calendar ID matching', () => {
    it('should match when calendarId equals event calendar', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should match wildcard calendar ID', () => {
      const matcher: Matcher = {
        calendarId: '*',
        summaryRegex: undefined,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should not match different calendar ID', () => {
      const matcher: Matcher = {
        calendarId: 'other-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });
  });

  describe('summary regex matching', () => {
    it('should match when summary matches regex', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /Test/,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should not match when summary does not match regex', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /NonExistent/,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });

    it('should match when summaryRegex is undefined', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should not match when event has no summary but matcher has summaryRegex', () => {
      mockEvent.summary = undefined;
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /Test/,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });

    it('should match case-insensitive regex', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /test/i,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });
  });

  describe('description regex matching', () => {
    it('should match when description matches regex', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: /test meeting/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should not match when description does not match regex', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: /nonexistent/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });

    it('should match when descriptionRegex is undefined', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should not match when event has no description but matcher has descriptionRegex', () => {
      mockEvent.description = undefined;
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: /test/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });
  });

  describe('combined matching', () => {
    it('should match when all conditions are met', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /Meeting/,
        descriptionRegex: /description/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });

    it('should not match when calendar ID fails', () => {
      const matcher: Matcher = {
        calendarId: 'wrong-calendar@example.com',
        summaryRegex: /Meeting/,
        descriptionRegex: /description/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });

    it('should not match when summary regex fails', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /NonExistent/,
        descriptionRegex: /description/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });

    it('should not match when description regex fails', () => {
      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /Meeting/,
        descriptionRegex: /nonexistent/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(false);
    });

    it('should handle complex regex patterns', () => {
      mockEvent.summary = '1:1 Meeting with John';
      mockEvent.description = 'Weekly sync [private]';

      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /^\d:\d/,
        descriptionRegex: /\[private\]$/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });
  });

  describe('edge cases', () => {
    it('should handle empty event fields', () => {
      const emptyEvent: EventWithCalendarId = {
        id: 'empty-event',
        calendarId: 'test-calendar@example.com',
        summary: '',
        description: '',
      };

      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /^$/,
        descriptionRegex: /^$/,
      };

      expect(eventMatchesRule(emptyEvent, matcher)).toBe(true);
    });

    it('should handle null-like event fields gracefully', () => {
      const nullEvent: EventWithCalendarId = {
        id: 'null-event',
        calendarId: 'test-calendar@example.com',
        summary: undefined,
        description: undefined,
      };

      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: undefined,
        descriptionRegex: undefined,
      };

      expect(eventMatchesRule(nullEvent, matcher)).toBe(true);
    });

    it('should handle special regex characters in event data', () => {
      mockEvent.summary = 'Meeting (urgent) [Action Required]';
      mockEvent.description = 'Cost: $100.50 + tax';

      const matcher: Matcher = {
        calendarId: 'test-calendar@example.com',
        summaryRegex: /\(urgent\).*\[Action Required\]/,
        descriptionRegex: /\$\d+\.\d+/,
      };

      expect(eventMatchesRule(mockEvent, matcher)).toBe(true);
    });
  });
});