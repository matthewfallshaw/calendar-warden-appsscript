import { describe, it, expect, vi, beforeEach } from 'vitest';
import { checkAndFixCalendar } from '../../src/calendar/processor';
import { getRulesFromProperties } from '../../src/rules/storage';
import { addNotification, reportError } from '../../src/notifications/service';
import { NOTIFIABLE_KIND } from '../../src/types/rules';
import type { Notifiable } from '../../src/types';
import { createMockCapabilities } from '../helpers/mock-capabilities';
import { createMockEvent } from '../helpers/factories';
import { StringToRulesSchema } from '../../src/rules/schema';

// Mock dependencies (except calendar IO, which is now via caps)
vi.mock('../../src/rules/storage');
vi.mock('../../src/notifications/service');

const mockCalendarId = 'test@example.com';

describe('checkAndFixCalendar notification integration', () => {
  let caps: ReturnType<typeof createMockCapabilities>;

  beforeEach(() => {
    vi.clearAllMocks();
    caps = createMockCapabilities();
    caps.calendar.upcoming = vi.fn(() => []);
  });

  it('should send notifications for rule validation errors', () => {
    const mockNotifiable: Notifiable = {
      kind: NOTIFIABLE_KIND.ruleValidationError,
      id: 'test-error-1',
      message: 'Rule 1 validation failed',
      details: '<p>Test validation error</p>',
      timestamp: new Date(),
    };

    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: {
        rules: [],
        notifiables: [mockNotifiable],
      },
    });

    checkAndFixCalendar(mockCalendarId, caps);

    expect(addNotification).toHaveBeenCalledTimes(1);
    expect(addNotification).toHaveBeenCalledWith(mockNotifiable);
  });

  it('should send multiple notifications for multiple errors', () => {
    const mockNotifiables: Notifiable[] = [
      {
        kind: NOTIFIABLE_KIND.jsonParseError,
        id: 'json-error-1',
        message: 'JSON parse error',
        details: '<p>JSON error</p>',
        timestamp: new Date(),
      },
      {
        kind: NOTIFIABLE_KIND.ruleValidationError,
        id: 'validation-error-1',
        message: 'Rule validation error',
        details: '<p>Validation error</p>',
        timestamp: new Date(),
      },
    ];

    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: {
        rules: [],
        notifiables: mockNotifiables,
      },
    });

    checkAndFixCalendar(mockCalendarId, caps);

    expect(addNotification).toHaveBeenCalledTimes(2);
    expect(addNotification).toHaveBeenNthCalledWith(1, mockNotifiables[0]);
    expect(addNotification).toHaveBeenNthCalledWith(2, mockNotifiables[1]);
  });

  it('should not call addNotification when there are no errors', () => {
    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: {
        rules: [],
        notifiables: [],
      },
    });

    checkAndFixCalendar(mockCalendarId, caps);

    expect(addNotification).not.toHaveBeenCalled();
  });

  it('should handle storage errors gracefully without crashing', () => {
    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: false,
      error: new Error('Storage failed'),
    });

    const result = checkAndFixCalendar(mockCalendarId, caps);

    expect(result).toEqual([]);
    expect(addNotification).not.toHaveBeenCalled();
  });

  it('should add all notifiables when multiple errors exist', () => {
    const mockNotifiables: Notifiable[] = [
      {
        kind: NOTIFIABLE_KIND.ruleValidationError,
        id: 'test-1',
        message: 'Error 1',
        details: '<p>Error 1</p>',
        timestamp: new Date(),
      },
      {
        kind: NOTIFIABLE_KIND.ruleValidationError,
        id: 'test-2',
        message: 'Error 2',
        details: '<p>Error 2</p>',
        timestamp: new Date(),
      },
    ];

    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: {
        rules: [],
        notifiables: mockNotifiables,
      },
    });

    checkAndFixCalendar(mockCalendarId, caps);

    // Verify both notifications were added
    expect(addNotification).toHaveBeenCalledTimes(2);
    expect(addNotification).toHaveBeenNthCalledWith(1, mockNotifiables[0]);
    expect(addNotification).toHaveBeenNthCalledWith(2, mockNotifiables[1]);
  });

  it('reports rules it cannot read (P2), and processes nothing', () => {
    const error = new Error('unreadable');
    vi.mocked(getRulesFromProperties).mockReturnValue({ ok: false, error });

    expect(checkAndFixCalendar(mockCalendarId, caps)).toEqual([]);

    expect(reportError).toHaveBeenCalledWith('rules-unreadable', expect.any(String), error);
    expect(caps.calendar.upcoming).not.toHaveBeenCalled();
  });

  it('reports an event whose rules fail as an error notification, and carries on', () => {
    const { rules } = StringToRulesSchema.parse(
      JSON.stringify([
        { name: 'free', calendarId: '.*', matcher: { summaryRegex: '.*' }, actions: ['makeFree'] },
      ])
    );
    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: { rules, notifiables: [] },
    });
    caps.calendar.upcoming = vi.fn(() => [
      createMockEvent({ id: 'bad' }),
      createMockEvent({ id: 'good' }),
    ]);
    caps.calendar.patch = vi.fn((event) => {
      if (event.id === 'bad') throw new Error('denied');
      return event;
    });

    checkAndFixCalendar(mockCalendarId, caps);

    expect(caps.calendar.patch).toHaveBeenCalledTimes(2);
    expect(addNotification).toHaveBeenCalledTimes(1);
    const notification = vi.mocked(addNotification).mock.calls[0][0];
    expect(notification.kind).toBe(NOTIFIABLE_KIND.runtimeError);
    expect(notification.message).toContain('denied');
  });

  it('escapes the event title and failure in the report, which is HTML', () => {
    const { rules } = StringToRulesSchema.parse(
      JSON.stringify([
        { name: 'free', calendarId: '.*', matcher: { summaryRegex: '.*' }, actions: ['makeFree'] },
      ])
    );
    vi.mocked(getRulesFromProperties).mockReturnValue({
      ok: true,
      value: { rules, notifiables: [] },
    });
    caps.calendar.upcoming = vi.fn(() => [createMockEvent({ id: 'bad', summary: 'A & <b>' })]);
    caps.calendar.patch = vi.fn(() => {
      throw new Error('no <access>');
    });

    checkAndFixCalendar(mockCalendarId, caps);

    const { message } = vi.mocked(addNotification).mock.calls[0][0];
    expect(message).toContain('A &amp; &lt;b&gt;');
    expect(message).toContain('no &lt;access&gt;');
  });
});
