import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { NOTIFIABLE_KIND } from '../../src/types/rules';
import type { Notifiable } from '../../src/types';
import { NAG_PROPERTY_PREFIX, UNSENT_NOTIFICATIONS_PROPERTY } from '../../src/config/constants';

// Mock IO boundaries
vi.mock('../../src/email/sender', () => ({
  sendEmail: vi.fn(),
}));

function createNotifiable(overrides: Partial<Notifiable> = {}): Notifiable {
  return {
    kind: NOTIFIABLE_KIND.eventNotification,
    id: `notif-${Math.random().toString(36).slice(2)}`,
    message: 'Test notification',
    timestamp: new Date(),
    ...overrides,
  };
}

/**
 * Create a mock PropertiesService backed by an in-memory store.
 * All calls to getScriptProperties() return the SAME object so
 * reads and writes within a single processBatchedNotifications()
 * call share state.
 */
function installMockProperties(initial: Record<string, string> = {}) {
  const store: Record<string, string> = { ...initial };
  const props = {
    getProperty: vi.fn((key: string) => store[key] ?? null),
    setProperty: vi.fn((key: string, value: string) => {
      store[key] = value;
    }),
    getProperties: vi.fn(() => ({ ...store })),
    deleteProperty: vi.fn((key: string) => {
      delete store[key];
    }),
    setProperties: vi.fn(),
  } as unknown as GoogleAppsScript.Properties.Properties;

  global.PropertiesService = {
    getScriptProperties: vi.fn(() => props),
  } as unknown as GoogleAppsScript.Properties.PropertiesService;

  return props;
}

describe('notification service', () => {
  // Use resetModules + dynamic imports so each test gets a fresh
  // pendingNotifications queue (module-level state).
  beforeEach(() => {
    vi.resetModules();
    vi.clearAllMocks();
    installMockProperties();
  });

  async function loadService() {
    const service = await import('../../src/notifications/service');
    const sender = await import('../../src/email/sender');
    return {
      addNotification: service.addNotification,
      processBatchedNotifications: service.processBatchedNotifications,
      reportError: service.reportError,
      sendEmail: vi.mocked(sender.sendEmail),
    };
  }

  describe('batching basics', () => {
    it('sends nothing when there are no pending notifications', async () => {
      const { processBatchedNotifications, sendEmail } = await loadService();

      processBatchedNotifications();

      expect(sendEmail).not.toHaveBeenCalled();
    });

    it('sends a single notification', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();
      const notif = createNotifiable({ message: 'something happened' });

      addNotification(notif);
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();
      const body = sendEmail.mock.calls[0][0];
      expect(body).toContain('something happened');
    });

    it('groups multiple notifications into a single email', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      addNotification(createNotifiable({ message: 'first issue' }));
      addNotification(createNotifiable({ message: 'second issue' }));
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();
      const body = sendEmail.mock.calls[0][0];
      expect(body).toContain('first issue');
      expect(body).toContain('second issue');
    });
  });

  describe('nag interval suppression', () => {
    it('skips sending when all notifications were recently nagged', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();
      const notif = createNotifiable({ id: 'recent-one' });

      // Mark as recently nagged (just now)
      installMockProperties({ [`${NAG_PROPERTY_PREFIX}recent-one`]: Date.now().toString() });

      addNotification(notif);
      processBatchedNotifications();

      expect(sendEmail).not.toHaveBeenCalled();
    });

    it('sends when notification is past the nag interval', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();
      const notif = createNotifiable({ id: 'old-one' });

      // Mark as nagged >24h ago
      const over24hAgo = Date.now() - 25 * 60 * 60 * 1000;
      installMockProperties({ [`${NAG_PROPERTY_PREFIX}old-one`]: over24hAgo.toString() });

      addNotification(notif);
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();
    });
  });

  describe('statement view (Phase 1.2 bug fix)', () => {
    it('includes ALL notifications when ANY needs sending', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      const recentlyNagged = createNotifiable({ id: 'recent', message: 'recent issue' });
      const brandNew = createNotifiable({ id: 'new', message: 'new issue' });

      // 'recent' was nagged just now, 'new' has never been nagged
      installMockProperties({ [`${NAG_PROPERTY_PREFIX}recent`]: Date.now().toString() });

      addNotification(recentlyNagged);
      addNotification(brandNew);
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();
      const body = sendEmail.mock.calls[0][0];
      // The bug: current code only includes 'new issue', not 'recent issue'
      expect(body).toContain('new issue');
      expect(body).toContain('recent issue');
    });

    it('updates nag timestamps for ALL notifications, not just triggered ones', async () => {
      const { addNotification, processBatchedNotifications } = await loadService();

      const recentlyNagged = createNotifiable({ id: 'recent', message: 'recent issue' });
      const brandNew = createNotifiable({ id: 'new', message: 'new issue' });

      const props = installMockProperties({
        [`${NAG_PROPERTY_PREFIX}recent`]: Date.now().toString(),
      });

      addNotification(recentlyNagged);
      addNotification(brandNew);
      processBatchedNotifications();

      // Both should have their timestamps updated
      expect(props.setProperty).toHaveBeenCalledWith(
        `${NAG_PROPERTY_PREFIX}recent`,
        expect.any(String)
      );
      expect(props.setProperty).toHaveBeenCalledWith(
        `${NAG_PROPERTY_PREFIX}new`,
        expect.any(String)
      );
    });
  });

  describe('email formatting', () => {
    it('groups notifications by type with section headers', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      addNotification(
        createNotifiable({ kind: NOTIFIABLE_KIND.jsonParseError, message: 'bad json' })
      );
      addNotification(
        createNotifiable({
          kind: NOTIFIABLE_KIND.eventNotification,
          message: 'event needs attention',
        })
      );
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();
      const body = sendEmail.mock.calls[0][0];
      expect(body).toContain('Configuration Errors');
      expect(body).toContain('Event Notifications');
    });

    it('uses details field when available, falling back to message', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      addNotification(
        createNotifiable({
          message: 'summary only',
        })
      );
      addNotification(
        createNotifiable({
          message: 'has details too',
          details: '<p>Rich HTML content</p>',
        })
      );
      processBatchedNotifications();

      const body = sendEmail.mock.calls[0][0];
      expect(body).toContain('summary only');
      expect(body).toContain('<p>Rich HTML content</p>');
      // When details is provided, message is NOT used for the body
      expect(body).not.toContain('has details too');
    });

    it('uses singular subject for one notification', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      addNotification(createNotifiable());
      processBatchedNotifications();

      const headers = sendEmail.mock.calls[0][1];
      expect(headers.Subject).toBe('CalendarWarden Notification');
    });

    it('uses plural subject with count for multiple notifications', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      addNotification(createNotifiable());
      addNotification(createNotifiable());
      addNotification(createNotifiable());
      processBatchedNotifications();

      const headers = sendEmail.mock.calls[0][1];
      expect(headers.Subject).toBe('CalendarWarden: 3 notifications');
    });
  });

  describe('queue management', () => {
    it('clears the queue after processing', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      addNotification(createNotifiable());
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();

      // Second call should have nothing to send
      processBatchedNotifications();
      expect(sendEmail).toHaveBeenCalledOnce(); // still just the one call
    });

    it('clears the queue even when all notifications are suppressed', async () => {
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();

      const notif = createNotifiable({ id: 'suppressed' });
      installMockProperties({ [`${NAG_PROPERTY_PREFIX}suppressed`]: Date.now().toString() });

      addNotification(notif);
      processBatchedNotifications();

      expect(sendEmail).not.toHaveBeenCalled();

      // Queue should be clear — adding a new one and processing should only send the new one
      const fresh = createNotifiable({ id: 'fresh', message: 'fresh notification' });
      addNotification(fresh);
      processBatchedNotifications();

      expect(sendEmail).toHaveBeenCalledOnce();
      const body = sendEmail.mock.calls[0][0];
      expect(body).toContain('fresh notification');
    });
  });

  describe('reportError', () => {
    it('sends an error naming what failed, with the error message escaped', async () => {
      const { reportError, processBatchedNotifications, sendEmail } = await loadService();

      reportError('run-failed-checkEmail', '<strong>checkEmail</strong>', new Error('bad <tag>'));
      processBatchedNotifications();

      const body = sendEmail.mock.calls[0][0];
      expect(body).toContain('<h3>Errors</h3>');
      expect(body).toContain('<strong>checkEmail</strong> failed: bad &lt;tag&gt;');
    });
  });

  describe('failed send', () => {
    it('surfaces the failure and records no nag, so the next run tries again', async () => {
      const props = installMockProperties();
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();
      sendEmail.mockImplementationOnce(() => {
        throw new Error('send failed');
      });

      addNotification(createNotifiable());

      expect(() => processBatchedNotifications()).toThrow('send failed');
      expect(Object.keys(props.getProperties())).not.toContainEqual(
        expect.stringMatching(new RegExp(`^${NAG_PROPERTY_PREFIX}`))
      );
    });

    it('keeps errors it could not send for the next run, which sends them once', async () => {
      installMockProperties();
      const first = await loadService();
      first.sendEmail.mockImplementationOnce(() => {
        throw new Error('send failed');
      });
      first.addNotification(
        createNotifiable({
          kind: NOTIFIABLE_KIND.runtimeError,
          id: 'one-off',
          message: 'job failed once',
        })
      );
      expect(() => first.processBatchedNotifications()).toThrow('send failed');
      first.sendEmail.mockClear();

      // The next run is a new execution: nothing in memory survives.
      vi.resetModules();
      const next = await loadService();
      next.processBatchedNotifications();
      next.processBatchedNotifications();

      expect(next.sendEmail).toHaveBeenCalledOnce();
      expect(next.sendEmail.mock.calls[0][0]).toContain('job failed once');
    });

    it('keeps the newest that fit in a Script Property (9 KB), dropping the oldest', async () => {
      const props = installMockProperties();
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();
      sendEmail.mockImplementationOnce(() => {
        throw new Error('send failed');
      });
      // 3 bytes a character in UTF-8: two of these are over 9 KB, one is not.
      addNotification(
        createNotifiable({
          kind: NOTIFIABLE_KIND.runtimeError,
          id: 'old',
          message: '’'.repeat(2000),
        })
      );
      addNotification(
        createNotifiable({
          kind: NOTIFIABLE_KIND.runtimeError,
          id: 'new',
          message: '’'.repeat(2000),
        })
      );
      expect(() => processBatchedNotifications()).toThrow('send failed');

      const kept = JSON.parse(
        props.getProperty(UNSENT_NOTIFICATIONS_PROPERTY) ?? '[]'
      ) as Notifiable[];
      expect(kept.map((n) => n.id)).toEqual(['new']);
    });

    it('sends a kept notification once, even if the next run raises it again', async () => {
      installMockProperties();
      const first = await loadService();
      first.sendEmail.mockImplementationOnce(() => {
        throw new Error('send failed');
      });
      first.addNotification(
        createNotifiable({ kind: NOTIFIABLE_KIND.runtimeError, id: 'same', message: 'old text' })
      );
      expect(() => first.processBatchedNotifications()).toThrow('send failed');
      first.sendEmail.mockClear();

      vi.resetModules();
      const next = await loadService();
      next.addNotification(
        createNotifiable({ kind: NOTIFIABLE_KIND.runtimeError, id: 'same', message: 'new text' })
      );
      next.processBatchedNotifications();

      const body = next.sendEmail.mock.calls[0][0];
      expect(body).toContain('new text');
      expect(body).not.toContain('old text');
    });

    it('keeps only errors: the next run raises event notifications again itself', async () => {
      const props = installMockProperties();
      const { addNotification, processBatchedNotifications, sendEmail } = await loadService();
      sendEmail.mockImplementationOnce(() => {
        throw new Error('send failed');
      });
      addNotification(createNotifiable({ id: 'event', kind: NOTIFIABLE_KIND.eventNotification }));
      addNotification(createNotifiable({ id: 'error', kind: NOTIFIABLE_KIND.runtimeError }));
      expect(() => processBatchedNotifications()).toThrow('send failed');

      const kept = JSON.parse(
        props.getProperty(UNSENT_NOTIFICATIONS_PROPERTY) ?? '[]'
      ) as Notifiable[];
      expect(kept.map((n) => n.id)).toEqual(['error']);
    });

    it('does not fail a run that raised nothing itself when resending fails', async () => {
      const props = installMockProperties();
      const first = await loadService();
      first.sendEmail.mockImplementation(() => {
        throw new Error('send failed');
      });
      first.addNotification(createNotifiable({ id: 'kept', kind: NOTIFIABLE_KIND.runtimeError }));
      expect(() => first.processBatchedNotifications()).toThrow('send failed');

      vi.resetModules();
      const next = await loadService();
      expect(() => next.processBatchedNotifications()).not.toThrow();

      const kept = JSON.parse(
        props.getProperty(UNSENT_NOTIFICATIONS_PROPERTY) ?? '[]'
      ) as Notifiable[];
      expect(kept.map((n) => n.id)).toEqual(['kept']);
      next.sendEmail.mockReset();
    });
  });

  describe('nag timestamps and cleanup', () => {
    afterEach(() => vi.useRealTimers());

    it('clearOldNagTimestamps removes the timestamps sending wrote, once they are stale', async () => {
      const props = installMockProperties();
      const { addNotification, processBatchedNotifications } = await loadService();
      const { clearOldNagTimestamps } = await import('../../src/notifications/cleanup');
      vi.useFakeTimers({ now: new Date('2026-12-01T00:00:00Z') });

      addNotification(createNotifiable({ id: 'event-cal-evt' }));
      processBatchedNotifications();
      expect(Object.keys(props.getProperties())).toHaveLength(1);

      vi.setSystemTime(new Date('2026-12-03T01:00:00Z'));
      clearOldNagTimestamps();

      expect(props.getProperties()).toEqual({});
    });
  });
});
