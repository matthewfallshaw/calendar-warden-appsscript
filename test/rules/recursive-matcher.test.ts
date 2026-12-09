import { describe, it, expect } from 'vitest';
import { evaluateRecursiveMatcher } from '../../src/rules/recursive-matcher';
import { TRANSPARENCY } from '../../src/types/rules';
import { createMockEvent } from '../helpers/factories';
import type { RecursiveMatcher } from '../../src/types/rules';

describe('evaluateRecursiveMatcher', () => {
  describe('Primitive matchers', () => {
    it('matches when summaryRegex pattern is present', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /meeting/i,
      };
      const event = createMockEvent({ summary: 'Team Meeting' });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('does not match when summaryRegex pattern is absent', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /meeting/i,
      };
      const event = createMockEvent({ summary: 'Lunch Break' });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('matches when descriptionRegex pattern is present', () => {
      const matcher: RecursiveMatcher = {
        descriptionRegex: /important/i,
      };
      const event = createMockEvent({ description: 'This is important!' });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('does not match when descriptionRegex pattern is absent', () => {
      const matcher: RecursiveMatcher = {
        descriptionRegex: /important/i,
      };
      const event = createMockEvent({ description: 'Casual chat' });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('matches when transparency equals specified value', () => {
      const matcher: RecursiveMatcher = {
        transparency: TRANSPARENCY.transparent,
      };
      const event = createMockEvent({ transparency: TRANSPARENCY.transparent });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('treats an event with no transparency as opaque (Google omits the default)', () => {
      const event = createMockEvent({ transparency: undefined });

      expect(evaluateRecursiveMatcher({ transparency: TRANSPARENCY.opaque }, event)).toBe(true);
      expect(evaluateRecursiveMatcher({ transparency: TRANSPARENCY.transparent }, event)).toBe(
        false
      );
    });

    it('does not match when transparency differs from specified value', () => {
      const matcher: RecursiveMatcher = {
        transparency: TRANSPARENCY.transparent,
      };
      const event = createMockEvent({ transparency: TRANSPARENCY.opaque });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('matches when all primitive conditions are met', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /meeting/i,
        descriptionRegex: /team/i,
        transparency: TRANSPARENCY.opaque,
      };
      const event = createMockEvent({
        summary: 'Team Meeting',
        description: 'Regular team sync',
        transparency: TRANSPARENCY.opaque,
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('does not match when any primitive condition fails', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /meeting/i,
        descriptionRegex: /team/i,
        transparency: TRANSPARENCY.transparent,
      };
      const event = createMockEvent({
        summary: 'Team Meeting',
        description: 'Regular team sync',
        transparency: TRANSPARENCY.opaque, // This fails
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });
  });

  describe('AND logic', () => {
    it('matches when all sub-matchers match', () => {
      const matcher: RecursiveMatcher = {
        and: [{ summaryRegex: /meeting/i }, { transparency: TRANSPARENCY.opaque }],
      };
      const event = createMockEvent({
        summary: 'Team Meeting',
        transparency: TRANSPARENCY.opaque,
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('does not match when one sub-matcher fails', () => {
      const matcher: RecursiveMatcher = {
        and: [{ summaryRegex: /meeting/i }, { transparency: TRANSPARENCY.transparent }],
      };
      const event = createMockEvent({
        summary: 'Team Meeting',
        transparency: TRANSPARENCY.opaque, // This sub-matcher fails
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('does not match when all sub-matchers fail', () => {
      const matcher: RecursiveMatcher = {
        and: [{ summaryRegex: /meeting/i }, { transparency: TRANSPARENCY.transparent }],
      };
      const event = createMockEvent({
        summary: 'Lunch Break', // First fails
        transparency: TRANSPARENCY.opaque, // Second fails
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });
  });

  describe('OR logic', () => {
    it('matches when first sub-matcher matches', () => {
      const matcher: RecursiveMatcher = {
        or: [{ summaryRegex: /meeting/i }, { transparency: TRANSPARENCY.transparent }],
      };
      const event = createMockEvent({
        summary: 'Team Meeting', // First matches
        transparency: TRANSPARENCY.opaque,
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('matches when second sub-matcher matches', () => {
      const matcher: RecursiveMatcher = {
        or: [{ summaryRegex: /meeting/i }, { transparency: TRANSPARENCY.transparent }],
      };
      const event = createMockEvent({
        summary: 'Lunch Break',
        transparency: TRANSPARENCY.transparent, // Second matches
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('matches when all sub-matchers match', () => {
      const matcher: RecursiveMatcher = {
        or: [{ summaryRegex: /meeting/i }, { summaryRegex: /team/i }],
      };
      const event = createMockEvent({
        summary: 'Team Meeting', // Both match
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('does not match when all sub-matchers fail', () => {
      const matcher: RecursiveMatcher = {
        or: [{ summaryRegex: /meeting/i }, { transparency: TRANSPARENCY.transparent }],
      };
      const event = createMockEvent({
        summary: 'Lunch Break', // First fails
        transparency: TRANSPARENCY.opaque, // Second fails
      });

      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });
  });

  describe('NOT logic', () => {
    it('inverts match result when sub-matcher matches', () => {
      const matcher: RecursiveMatcher = {
        not: { summaryRegex: /meeting/i },
      };
      const event = createMockEvent({ summary: 'Team Meeting' });

      // Sub-matcher matches, NOT inverts to false
      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('inverts match result when sub-matcher fails', () => {
      const matcher: RecursiveMatcher = {
        not: { summaryRegex: /meeting/i },
      };
      const event = createMockEvent({ summary: 'Lunch Break' });

      // Sub-matcher fails, NOT inverts to true
      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });
  });

  describe('Complex nesting', () => {
    it('evaluates AND inside OR correctly', () => {
      const matcher: RecursiveMatcher = {
        or: [
          { and: [{ summaryRegex: /team/i }, { transparency: TRANSPARENCY.opaque }] },
          { descriptionRegex: /urgent/i },
        ],
      };

      // First OR branch (AND) matches
      const event1 = createMockEvent({
        summary: 'Team Meeting',
        transparency: TRANSPARENCY.opaque,
      });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      // Second OR branch matches
      const event2 = createMockEvent({
        summary: 'Other Event',
        description: 'This is urgent!',
      });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(true);

      // Neither branch matches
      const event3 = createMockEvent({
        summary: 'Casual chat',
        description: 'Not important',
        transparency: TRANSPARENCY.transparent,
      });
      expect(evaluateRecursiveMatcher(matcher, event3)).toBe(false);
    });

    it('evaluates OR inside AND correctly', () => {
      const matcher: RecursiveMatcher = {
        and: [
          { or: [{ summaryRegex: /team/i }, { summaryRegex: /meeting/i }] },
          { transparency: TRANSPARENCY.opaque },
        ],
      };

      // Both AND conditions met (OR matches, transparency matches)
      const event1 = createMockEvent({
        summary: 'Team Standup',
        transparency: TRANSPARENCY.opaque,
      });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      // OR matches but transparency fails
      const event2 = createMockEvent({
        summary: 'Team Standup',
        transparency: TRANSPARENCY.transparent,
      });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(false);

      // Transparency matches but OR fails
      const event3 = createMockEvent({
        summary: 'Lunch Break',
        transparency: TRANSPARENCY.opaque,
      });
      expect(evaluateRecursiveMatcher(matcher, event3)).toBe(false);
    });

    it('evaluates NOT inside AND correctly', () => {
      const matcher: RecursiveMatcher = {
        and: [{ summaryRegex: /meeting/i }, { not: { transparency: TRANSPARENCY.transparent } }],
      };

      // Summary matches and NOT(transparent) = opaque (matches)
      const event1 = createMockEvent({
        summary: 'Team Meeting',
        transparency: TRANSPARENCY.opaque,
      });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      // Summary matches but NOT fails
      const event2 = createMockEvent({
        summary: 'Team Meeting',
        transparency: TRANSPARENCY.transparent,
      });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(false);
    });

    it('evaluates NOT inside OR correctly', () => {
      const matcher: RecursiveMatcher = {
        or: [{ summaryRegex: /urgent/i }, { not: { transparency: TRANSPARENCY.transparent } }],
      };

      // First OR branch matches
      const event1 = createMockEvent({
        summary: 'Urgent Meeting',
        transparency: TRANSPARENCY.transparent,
      });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      // Second OR branch matches (NOT transparent = opaque)
      const event2 = createMockEvent({
        summary: 'Regular Meeting',
        transparency: TRANSPARENCY.opaque,
      });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(true);

      // Neither branch matches
      const event3 = createMockEvent({
        summary: 'Regular Meeting',
        transparency: TRANSPARENCY.transparent,
      });
      expect(evaluateRecursiveMatcher(matcher, event3)).toBe(false);
    });

    it('evaluates deeply nested structure correctly', () => {
      const matcher: RecursiveMatcher = {
        and: [
          {
            or: [
              { summaryRegex: /team/i },
              {
                and: [
                  { summaryRegex: /1:1/i },
                  { not: { transparency: TRANSPARENCY.transparent } },
                ],
              },
            ],
          },
          { not: { descriptionRegex: /cancelled/i } },
        ],
      };

      // First AND (first OR branch matches), second AND matches
      const event1 = createMockEvent({
        summary: 'Team Meeting',
        description: 'Regular sync',
      });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      // First AND (second OR branch - nested AND matches), second AND matches
      const event2 = createMockEvent({
        summary: '1:1 with Manager',
        description: 'Career chat',
        transparency: TRANSPARENCY.opaque,
      });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(true);

      // First AND matches but second AND fails (cancelled)
      const event3 = createMockEvent({
        summary: 'Team Meeting',
        description: 'Meeting cancelled',
      });
      expect(evaluateRecursiveMatcher(matcher, event3)).toBe(false);

      // First AND (OR) fails
      const event4 = createMockEvent({
        summary: 'Lunch Break',
        description: 'Not cancelled',
      });
      expect(evaluateRecursiveMatcher(matcher, event4)).toBe(false);
    });
  });

  describe('Edge cases', () => {
    it('handles event with empty string summary', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /meeting/i,
      };
      const event = createMockEvent({ summary: '' });

      // Empty string doesn't match pattern
      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('handles event with empty string description', () => {
      const matcher: RecursiveMatcher = {
        descriptionRegex: /important/i,
      };
      const event = createMockEvent({ description: '' });

      // Empty string doesn't match pattern
      expect(evaluateRecursiveMatcher(matcher, event)).toBe(false);
    });

    it('handles case-sensitive regex', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /Meeting/, // No 'i' flag
      };

      const event1 = createMockEvent({ summary: 'Meeting Room' });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      const event2 = createMockEvent({ summary: 'meeting room' });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(false);
    });

    it('handles regex with special characters', () => {
      const matcher: RecursiveMatcher = {
        summaryRegex: /\[URGENT\]/,
      };

      const event = createMockEvent({ summary: '[URGENT] System Down' });
      expect(evaluateRecursiveMatcher(matcher, event)).toBe(true);
    });

    it('handles multiple regex patterns in complex matcher', () => {
      const matcher: RecursiveMatcher = {
        and: [
          { summaryRegex: /^Meeting:/i },
          { summaryRegex: /Team/i },
          { not: { summaryRegex: /cancelled/i } },
        ],
      };

      const event1 = createMockEvent({ summary: 'Meeting: Team Sync' });
      expect(evaluateRecursiveMatcher(matcher, event1)).toBe(true);

      const event2 = createMockEvent({ summary: 'Meeting: Team Sync (cancelled)' });
      expect(evaluateRecursiveMatcher(matcher, event2)).toBe(false);
    });
  });
});
