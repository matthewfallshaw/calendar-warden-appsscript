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

describe('entry points', () => {
  beforeEach(() => {
    vi.clearAllMocks();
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
