import { beforeEach, describe, expect, it, vi } from 'vitest';
import { eventLink } from '../../src/actions/links';
import { GmailTags } from '../../src/config/constants';
import { checkEmailAccount } from '../../src/email/processor';
import { reportError } from '../../src/notifications/service';
import type { EventWithCalendarId } from '../../src/types';
import { createMockEvent } from '../helpers/factories';
import { createMockCapabilities } from '../helpers/mock-capabilities';

vi.mock('../../src/notifications/service', () => ({ reportError: vi.fn() }));

/** Gmail with one thread, labelled `tag`, whose one message links to `events`. */
function gmailWithThread(tag: string, events: EventWithCalendarId[]) {
  const thread = { labels: new Set([tag]) };
  const label = (name: string) => ({
    getThreads: () => (thread.labels.has(name) ? [messageThread] : []),
    addToThread: () => thread.labels.add(name),
    removeFromThread: () => thread.labels.delete(name),
  });
  const message = { getBody: () => events.map(eventLink).join('\n'), getSubject: () => 'S' };
  const messageThread = { getMessages: () => [message] };
  global.GmailApp = {
    getUserLabelByName: vi.fn(label),
    createLabel: vi.fn(label),
  } as unknown as GoogleAppsScript.Gmail.GmailApp;
  return thread;
}

describe('checkEmailAccount', () => {
  let caps: ReturnType<typeof createMockCapabilities>;
  const broken = createMockEvent({ id: 'broken', transparency: 'opaque' });
  const fine = createMockEvent({ id: 'fine', transparency: 'opaque' });

  beforeEach(() => {
    vi.clearAllMocks();
    caps = createMockCapabilities();
    caps.calendar.get.mockImplementation((_cal: string, id: string) =>
      [broken, fine].find((e) => e.id === id)
    );
  });

  it('reports an event it cannot change (P2), still changes the rest, and moves the label on', () => {
    const thread = gmailWithThread(GmailTags.MakeFree, [broken, fine]);
    caps.calendar.patch.mockImplementation(
      (read: EventWithCalendarId, updated: EventWithCalendarId) => {
        if (read.id === 'broken') throw new Error('Forbidden');
        return updated;
      }
    );

    checkEmailAccount(caps);

    expect(reportError).toHaveBeenCalledOnce();
    expect(vi.mocked(reportError).mock.calls[0][0]).toBe(
      `email-${GmailTags.MakeFree}-${broken.calendarId}-broken`
    );
    expect(caps.calendar.patch).toHaveBeenCalledTimes(2);
    expect([...thread.labels]).toEqual([GmailTags.MadeFree]);
  });
});
