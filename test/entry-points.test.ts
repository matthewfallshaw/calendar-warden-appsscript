import { beforeEach, describe, expect, it, vi } from 'vitest';
import {
  checkCalendarFromChangeEvent,
  checkCalendars,
  checkEmail,
  doGet,
  onCardButton,
  onGmailMessage,
} from '../src/entry-points';
import { checkAndFixCalendar } from '../src/calendar/processor';
import { checkEmailAccount } from '../src/email/processor';
import { doGet as doGetHandler } from '../src/web/handlers';
import { processBatchedNotifications, reportError } from '../src/notifications/service';
import { pressButton, reportAddonError } from '../src/addon/message-card';
import { errorCard, redraw, toastOnly } from '../src/addon/cards';

vi.mock('../src/capabilities', () => ({ createCapabilities: vi.fn(() => ({})) }));
vi.mock('../src/config/properties', () => ({ getProperty: vi.fn(() => 'default-calendar') }));
vi.mock('../src/calendar/processor', () => ({ checkAndFixCalendar: vi.fn(() => []) }));
vi.mock('../src/email/processor', () => ({ checkEmailAccount: vi.fn() }));
vi.mock('../src/web/handlers', () => ({ doGet: vi.fn(() => 'response') }));
vi.mock('../src/notifications/service', () => ({
  processBatchedNotifications: vi.fn(),
  reportError: vi.fn(),
}));
vi.mock('../src/notifications/cleanup', () => ({ clearOldNagTimestamps: vi.fn() }));
vi.mock('../src/addon/message-card', () => ({
  lookUpEvents: vi.fn(() => []),
  pressButton: vi.fn(() => ({ rows: [], toast: 'done' })),
  reportAddonError: vi.fn(() => 'reported'),
}));
vi.mock('../src/addon/cards', () => ({
  errorCard: vi.fn(() => 'error card'),
  eventsCard: vi.fn(() => 'events card'),
  nothingCard: vi.fn(() => 'nothing card'),
  redraw: vi.fn(() => 'redrawn'),
  toastOnly: vi.fn(() => 'toast'),
}));

const changeEvent = { calendarId: 'cal' } as GoogleAppsScript.Events.CalendarEventUpdated;
const getRequest = { parameter: {} } as unknown as GoogleAppsScript.Events.DoGet;
const messageEvent = { gmail: undefined } as unknown as GoogleAppsScript.Addons.EventObject;
const buttonEvent = {
  commonEventObject: { parameters: {} },
} as unknown as GoogleAppsScript.Addons.EventObject;

const entryPoints: [string, () => unknown][] = [
  ['checkCalendars', () => checkCalendars()],
  ['checkCalendarFromChangeEvent', () => checkCalendarFromChangeEvent(changeEvent)],
  ['checkEmail', () => checkEmail()],
  ['doGet', () => doGet(getRequest)],
];

const addonEntryPoints: [string, () => unknown][] = [
  ['onGmailMessage', () => onGmailMessage(messageEvent)],
  ['onCardButton', () => onCardButton(buttonEvent)],
];

const lock = { tryLock: vi.fn(() => true), releaseLock: vi.fn() };
global.LockService = {
  getScriptLock: () => lock,
} as unknown as GoogleAppsScript.Lock.LockService;

describe('entry points', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    lock.tryLock.mockReturnValue(true);
  });

  it.each(entryPoints)('%s sends the notifications its run queued', (_name, run) => {
    run();

    expect(processBatchedNotifications).toHaveBeenCalledOnce();
  });

  it.each(entryPoints)('%s reports a failed run (P2) and sends it', (name, run) => {
    const boom = () => {
      throw new Error('boom');
    };
    vi.mocked(checkAndFixCalendar).mockImplementationOnce(boom);
    vi.mocked(checkEmailAccount).mockImplementationOnce(boom);
    vi.mocked(doGetHandler).mockImplementationOnce(boom);

    expect(run).toThrow('boom');
    expect(processBatchedNotifications).toHaveBeenCalledOnce();
    expect(reportError).toHaveBeenCalledOnce();
    const [id, what, error] = vi.mocked(reportError).mock.calls[0];
    expect(id).toBe(`run-failed-${name}`);
    expect(what).toContain(name);
    expect(error).toEqual(new Error('boom'));
    expect(vi.mocked(reportError).mock.invocationCallOrder[0]).toBeLessThan(
      vi.mocked(processBatchedNotifications).mock.invocationCallOrder[0]
    );

    // Only one of the three failures ran; don't leave the others queued for later tests.
    [checkAndFixCalendar, checkEmailAccount, doGetHandler].forEach((fn) =>
      vi.mocked(fn).mockReset()
    );
  });
});

describe('add-on entry points', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it.each(addonEntryPoints)('%s sends the notifications its run queued', (_name, run) => {
    run();

    expect(processBatchedNotifications).toHaveBeenCalledOnce();
  });

  it('onCardButton redraws the card after applying the pressed action', () => {
    expect(onCardButton(buttonEvent)).toBe('redrawn');
    expect(pressButton).toHaveBeenCalledOnce();
    expect(redraw).toHaveBeenCalledWith([], 'done');
  });

  it('onCardButton reports a failure (P2), toasts it, and sends the notification', () => {
    const error = new Error('boom');
    vi.mocked(pressButton).mockImplementationOnce(() => {
      throw error;
    });

    expect(onCardButton(buttonEvent)).toBe('toast');
    expect(reportAddonError).toHaveBeenCalledWith('onCardButton', error);
    expect(toastOnly).toHaveBeenCalledWith('reported');
    expect(processBatchedNotifications).toHaveBeenCalledOnce();
    expect(vi.mocked(reportAddonError).mock.invocationCallOrder[0]).toBeLessThan(
      vi.mocked(processBatchedNotifications).mock.invocationCallOrder[0]
    );
  });

  it('onGmailMessage reports a failure (P2), shows it, and sends the notification', () => {
    const error = new Error('boom');
    global.GmailApp = {
      setCurrentMessageAccessToken: vi.fn(),
      getMessageById: vi.fn(() => {
        throw error;
      }),
    } as unknown as GoogleAppsScript.Gmail.GmailApp;

    const cards = onGmailMessage({
      gmail: { accessToken: 'token', messageId: 'message' },
    } as unknown as GoogleAppsScript.Addons.EventObject);

    expect(cards).toEqual(['error card']);
    expect(reportAddonError).toHaveBeenCalledWith('onGmailMessage', error);
    expect(errorCard).toHaveBeenCalledWith('reported');
    expect(processBatchedNotifications).toHaveBeenCalledOnce();
  });
});

const calendarEntryPoints = entryPoints.slice(0, 2);

describe('calendar entry points, while another run holds the script lock', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    lock.tryLock.mockReturnValue(false);
  });

  it.each(calendarEntryPoints)('%s processes nothing', (_name, run) => {
    run();

    expect(checkAndFixCalendar).not.toHaveBeenCalled();
  });

  it('checkCalendarFromChangeEvent returns no events', () => {
    expect(checkCalendarFromChangeEvent(changeEvent)).toEqual([]);
  });
});

describe('calendar entry points, holding the script lock', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    lock.tryLock.mockReturnValue(true);
  });

  it.each(calendarEntryPoints)(
    '%s waits up to 30 s for a run in progress, so a change made during it is not dropped',
    (_name, run) => {
      run();

      expect(lock.tryLock).toHaveBeenCalledWith(30_000);
    }
  );

  it.each(calendarEntryPoints)('%s releases it, even when the run fails', (_name, run) => {
    vi.mocked(checkAndFixCalendar).mockImplementationOnce(() => {
      throw new Error('boom');
    });

    expect(run).toThrow('boom');
    expect(lock.releaseLock).toHaveBeenCalledOnce();
  });
});
