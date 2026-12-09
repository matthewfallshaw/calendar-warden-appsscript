import { beforeEach, describe, expect, it, vi } from 'vitest';
import {
  checkCalendarFromChangeEvent,
  checkCalendars,
  checkEmail,
  doGet,
} from '../src/entry-points';
import { checkAndFixCalendar } from '../src/calendar/processor';
import { checkEmailAccount } from '../src/email/processor';
import { doGet as doGetHandler } from '../src/web/handlers';
import { processBatchedNotifications } from '../src/notifications/service';

vi.mock('../src/capabilities', () => ({ createCapabilities: vi.fn(() => ({})) }));
vi.mock('../src/config/properties', () => ({ getProperty: vi.fn(() => 'default-calendar') }));
vi.mock('../src/calendar/processor', () => ({ checkAndFixCalendar: vi.fn(() => []) }));
vi.mock('../src/email/processor', () => ({ checkEmailAccount: vi.fn() }));
vi.mock('../src/web/handlers', () => ({ doGet: vi.fn(() => 'response') }));
vi.mock('../src/notifications/service', () => ({ processBatchedNotifications: vi.fn() }));
vi.mock('../src/notifications/cleanup', () => ({ clearOldNagTimestamps: vi.fn() }));

const changeEvent = { calendarId: 'cal' } as GoogleAppsScript.Events.CalendarEventUpdated;
const getRequest = { parameter: {} } as unknown as GoogleAppsScript.Events.DoGet;

const entryPoints: [string, () => unknown][] = [
  ['checkCalendars', () => checkCalendars()],
  ['checkCalendarFromChangeEvent', () => checkCalendarFromChangeEvent(changeEvent)],
  ['checkEmail', () => checkEmail()],
  ['doGet', () => doGet(getRequest)],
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

  it.each(entryPoints)('%s sends queued notifications even when the run fails', (_name, run) => {
    const boom = () => {
      throw new Error('boom');
    };
    vi.mocked(checkAndFixCalendar).mockImplementationOnce(boom);
    vi.mocked(checkEmailAccount).mockImplementationOnce(boom);
    vi.mocked(doGetHandler).mockImplementationOnce(boom);

    expect(run).toThrow('boom');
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

  it.each(calendarEntryPoints)('%s releases it, even when the run fails', (_name, run) => {
    vi.mocked(checkAndFixCalendar).mockImplementationOnce(() => {
      throw new Error('boom');
    });

    expect(run).toThrow('boom');
    expect(lock.releaseLock).toHaveBeenCalledOnce();
  });
});
