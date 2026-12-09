import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { Action } from '../../src/actions/Action';
import { applyActions } from '../../src/actions/apply';
import { addNotification } from '../../src/notifications/service';
import { NOTIFIABLE_KIND } from '../../src/types/rules';
import type { EventWithCalendarId } from '../../src/types';
import { createMockEvent } from '../helpers/factories';
import { createMockCapabilities } from '../helpers/mock-capabilities';

vi.mock('../../src/notifications/service', () => ({ addNotification: vi.fn() }));

const setSummary =
  (summary: string): Action =>
  (event) => ({ updatedEvent: { ...event, summary }, dirty: true, jobs: [] });

const setLocation =
  (location: string): Action =>
  (event) => ({ updatedEvent: { ...event, location }, dirty: true, jobs: [] });

const withJob =
  (label: string, run: () => void): Action =>
  (event) => ({ updatedEvent: event, dirty: false, jobs: [{ label, run }] });

describe('applyActions', () => {
  let event: EventWithCalendarId;
  let caps: ReturnType<typeof createMockCapabilities>;

  beforeEach(() => {
    vi.clearAllMocks();
    event = createMockEvent();
    caps = createMockCapabilities();
  });

  it('patches once with every change, each action seeing the previous one’s result', () => {
    const seen: (string | undefined)[] = [];
    const recordSummary: Action = (e) => {
      seen.push(e.summary);
      return { updatedEvent: e, dirty: false, jobs: [] };
    };

    const result = applyActions([setSummary('A'), recordSummary, setLocation('L')], event, caps);

    expect(seen).toEqual(['A']);
    expect(caps.calendar.patch).toHaveBeenCalledTimes(1);
    expect(caps.calendar.patch.mock.calls[0][1]).toMatchObject({ summary: 'A', location: 'L' });
    expect(result).toMatchObject({ summary: 'A', location: 'L' });
  });

  it('patches from the event as read, so only the actions’ changes are sent', () => {
    applyActions([setSummary('A'), setLocation('L')], event, caps);

    expect(caps.calendar.patch.mock.calls[0][0]).toBe(event);
  });

  it('returns the event as the calendar stored it', () => {
    caps.calendar.patch = vi.fn((_read: EventWithCalendarId, e: EventWithCalendarId) => ({
      ...e,
      etag: 'stored',
    }));

    expect(applyActions([setSummary('A')], event, caps).etag).toBe('stored');
  });

  it('does not patch when nothing changed', () => {
    const result = applyActions([withJob('j', () => {})], event, caps);

    expect(caps.calendar.patch).not.toHaveBeenCalled();
    expect(result).toBe(event);
  });

  it('runs jobs after the patch', () => {
    const order: string[] = [];
    caps.calendar.patch = vi.fn((e: EventWithCalendarId) => {
      order.push('patch');
      return e;
    });

    applyActions([withJob('j', () => order.push('job')), setSummary('A')], event, caps);

    expect(order).toEqual(['patch', 'job']);
  });

  it('reports a failed job as an error notification and still runs the others', () => {
    const ran: string[] = [];
    const failing = withJob('sync → x', () => {
      throw new Error('boom');
    });

    applyActions([failing, withJob('next', () => ran.push('next'))], event, caps);

    expect(ran).toEqual(['next']);
    expect(addNotification).toHaveBeenCalledTimes(1);
    const notification = vi.mocked(addNotification).mock.calls[0][0];
    expect(notification.kind).toBe(NOTIFIABLE_KIND.runtimeError);
    expect(notification.message).toContain('sync → x');
    expect(notification.message).toContain('boom');
  });

  it('lets a failed patch throw, and runs no jobs', () => {
    const ran: string[] = [];
    caps.calendar.patch = vi.fn(() => {
      throw new Error('denied');
    });

    expect(() =>
      applyActions([setSummary('A'), withJob('j', () => ran.push('j'))], event, caps)
    ).toThrow('denied');
    expect(ran).toEqual([]);
  });
});
