import { beforeEach, describe, expect, it, vi } from 'vitest';
import { applyRules } from '../../src/calendar/apply-rules';
import { StringToRulesSchema } from '../../src/rules/schema';
import type { EventWithCalendarId, Rule } from '../../src/types';
import { createMockEvent } from '../helpers/factories';
import { createMockCapabilities } from '../helpers/mock-capabilities';
import { addNotification } from '../../src/notifications/service';

vi.mock('../../src/notifications/service', () => ({ addNotification: vi.fn() }));

function rules(json: unknown[]): Rule[] {
  const parsed = StringToRulesSchema.parse(JSON.stringify(json));
  expect(parsed.notifiables).toEqual([]);
  return parsed.rules;
}

describe('applyRules', () => {
  let caps: ReturnType<typeof createMockCapabilities>;
  let event: EventWithCalendarId;

  beforeEach(() => {
    vi.clearAllMocks();
    caps = createMockCapabilities();
    event = createMockEvent({
      calendarId: 'me@example.com',
      summary: 'Reclaim task',
      description: 'This event was created by Reclaim',
      transparency: undefined,
      reminders: { useDefault: true },
    });
  });

  it('patches an event once per matching rule, however many actions change it', () => {
    const result = applyRules(
      event,
      rules([
        {
          name: 'Reclaim',
          calendarId: '.*',
          matcher: { descriptionRegex: 'created by Reclaim' },
          actions: ['removeAlerts', 'makeFree'],
        },
      ]),
      caps
    );

    expect(caps.calendar.patch).toHaveBeenCalledTimes(1);
    expect(caps.calendar.patch.mock.calls[0][1]).toMatchObject({
      transparency: 'transparent',
      reminders: { useDefault: false, overrides: [] },
    });
    expect(result.transparency).toBe('transparent');
  });

  it('matches later rules against the event as earlier rules left it', () => {
    const result = applyRules(
      event,
      rules([
        {
          name: 'Reclaim',
          calendarId: '.*',
          matcher: { descriptionRegex: 'created by Reclaim' },
          actions: ['makeFree'],
          continue: true,
        },
        {
          name: 'Busy events get alerts removed',
          calendarId: '.*',
          matcher: { transparency: 'opaque' },
          actions: ['removeAlerts'],
        },
      ]),
      caps
    );

    expect(caps.calendar.patch).toHaveBeenCalledTimes(1);
    expect(result.reminders).toEqual({ useDefault: true });
  });

  it('stops after the first matching rule unless it says continue', () => {
    const ruleSet = (continueAfterFirst: boolean) =>
      rules([
        {
          name: 'first',
          calendarId: '.*',
          matcher: { summaryRegex: 'Reclaim' },
          actions: ['removeAlerts'],
          continue: continueAfterFirst,
        },
        {
          name: 'second',
          calendarId: '.*',
          matcher: { summaryRegex: 'Reclaim' },
          actions: ['makeFree'],
        },
      ]);

    expect(applyRules(event, ruleSet(false), caps).transparency).toBeUndefined();
    expect(applyRules(event, ruleSet(true), caps).transparency).toBe('transparent');
  });

  it('skips rules for other calendars', () => {
    applyRules(
      event,
      rules([
        {
          name: 'other',
          calendarId: '^other@',
          matcher: { summaryRegex: '.*' },
          actions: ['makeFree'],
        },
      ]),
      caps
    );

    expect(caps.calendar.patch).not.toHaveBeenCalled();
  });

  describe('the nag rule: busy events must be marked [busy]', () => {
    const nag = () =>
      rules([
        {
          name: 'Nag',
          calendarId: '.*',
          matcher: {
            and: [{ transparency: 'opaque' }, { not: { descriptionRegex: '\\[busy\\]' } }],
          },
          actions: [{ kind: 'notify', template: '{{event.link}}' }],
        },
      ]);

    it.each([
      ['omitted (opaque) transparency, no tag', undefined, 'Lunch', 1],
      ['opaque, no description', 'opaque', undefined, 1],
      ['opaque, tagged [busy]', 'opaque', 'Lunch\n[busy]', 0],
      ['transparent', 'transparent', 'Lunch', 0],
    ])('%s → %i notifications', (_case, transparency, description, expected) => {
      const target = createMockEvent({ transparency, description });

      applyRules(target, nag(), caps);

      expect(addNotification).toHaveBeenCalledTimes(expected);
      expect(caps.calendar.patch).not.toHaveBeenCalled();
    });
  });
});

describe('applyRules when something keeps reverting an event', () => {
  const HOUR = 60 * 60 * 1000;
  const makeFreeRule = (): Rule[] =>
    rules([
      { name: 'Free', calendarId: '.*', matcher: { summaryRegex: '.' }, actions: ['makeFree'] },
    ]);
  const loggedAgo = (hoursAgo: number[]) =>
    createMockEvent({
      transparency: 'opaque',
      extendedProperties: {
        private: {
          'calendarWarden.log': JSON.stringify(
            hoursAgo.map((h) => `${new Date(Date.now() - h * HOUR).toISOString()}: made free`)
          ),
        },
      },
    });

  let caps: ReturnType<typeof createMockCapabilities>;
  beforeEach(() => {
    vi.clearAllMocks();
    caps = createMockCapabilities();
  });

  it('does not apply an action logged 3 times in the last 24h; reports the event instead', () => {
    const event = loggedAgo([20, 10, 1]);

    const result = applyRules(event, makeFreeRule(), caps);

    expect(caps.calendar.patch).not.toHaveBeenCalled();
    expect(result).toBe(event);
    expect(addNotification).toHaveBeenCalledOnce();
    expect(vi.mocked(addNotification).mock.calls[0][0].message).toMatch(/keeps reverting/);
  });

  it('escapes the event title in the report, which is HTML', () => {
    const event = { ...loggedAgo([20, 10, 1]), summary: 'Lunch & <b>' };

    applyRules(event, makeFreeRule(), caps);

    expect(vi.mocked(addNotification).mock.calls[0][0].message).toContain('Lunch &amp; &lt;b&gt;');
  });

  it('recognises the repeat when it is logged in the same millisecond as earlier ones', () => {
    vi.useFakeTimers({ now: new Date('2026-12-09T00:00:00Z') });
    try {
      applyRules(loggedAgo([0, 0, 0]), makeFreeRule(), caps);
    } finally {
      vi.useRealTimers();
    }

    expect(caps.calendar.patch).not.toHaveBeenCalled();
  });

  it('still applies it when fewer than 3 of those were in the last 24h', () => {
    applyRules(loggedAgo([30, 10, 1]), makeFreeRule(), caps);

    expect(caps.calendar.patch).toHaveBeenCalledOnce();
    expect(addNotification).not.toHaveBeenCalled();
  });
});
