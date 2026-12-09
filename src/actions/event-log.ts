import { scriptProjectUrl } from '../email/signature';
import type { EventWithCalendarId } from '../types';

// Constants for event logging
const CALENDAR_WARDEN_LOG_PROPERTY = 'calendarWarden.log';
/**
 * Most characters the stored log may take. Google silently truncates extended property values
 * over 1024 characters
 * (https://developers.google.com/workspace/calendar/api/guides/extended-properties),
 * which would leave unparseable JSON; this leaves headroom.
 */
const MAX_LOG_CHARS = 800;
// The description block, in any form: lines may be newlines or the Calendar UI's `<br>`.
const LOG_BLOCK_PATTERN = /\[\[ Calendar Warden actions:[\s\S]*?\]\]/;

/**
 * Add log entry to event's Extended Properties (canonical) and description log block
 * (user visibility)
 */
export function addEventLog(event: EventWithCalendarId, logEntry: string): EventWithCalendarId {
  const timestamp = new Date().toISOString();
  const log = [...readEventLog(event), `${timestamp}: ${logEntry}`];
  while (log.length > 1 && JSON.stringify(log).length > MAX_LOG_CHARS) log.shift();

  return {
    ...event,
    extendedProperties: {
      ...event.extendedProperties,
      private: {
        ...event.extendedProperties?.private,
        [CALENDAR_WARDEN_LOG_PROPERTY]: JSON.stringify(log),
      },
    },
    description: withLogBlock(event.description || '', log),
  };
}

/** How often an action may be logged on one event within REPEAT_WINDOW_MS before it is refused. */
export const REPEAT_LIMIT = 3;
const REPEAT_WINDOW_MS = 24 * 60 * 60 * 1000;
const ENTRY_PATTERN = /^(\S+): ([\s\S]*)$/;

/**
 * The entry `after` adds to `before`'s log, if `before` already logged it REPEAT_LIMIT times
 * within REPEAT_WINDOW_MS of `now`: a sign something keeps reverting the event.
 */
export function repeatedLogEntry(
  before: EventWithCalendarId,
  after: EventWithCalendarId,
  now: Date
): string | null {
  const earlier = readEventLog(before);
  const later = readEventLog(after);
  // addEventLog appends, so a changed log ends with the added entry.
  if (JSON.stringify(later) === JSON.stringify(earlier)) return null;
  const message = ENTRY_PATTERN.exec(later[later.length - 1] ?? '')?.[2];
  if (message === undefined) return null;

  const recent = earlier.filter((entry) => {
    const [, timestamp, logged] = ENTRY_PATTERN.exec(entry) ?? [];
    return logged === message && now.getTime() - Date.parse(timestamp) < REPEAT_WINDOW_MS;
  });
  return recent.length >= REPEAT_LIMIT ? message : null;
}

/** The event's canonical log; empty if absent or unreadable. */
function readEventLog(event: EventWithCalendarId): string[] {
  const json = event.extendedProperties?.private?.[CALENDAR_WARDEN_LOG_PROPERTY];
  if (!json) return [];
  try {
    const parsed: unknown = JSON.parse(json);
    return Array.isArray(parsed) ? parsed.filter((entry) => typeof entry === 'string') : [];
  } catch {
    return [];
  }
}

/**
 * The description with its log block showing `log`. Plain text only: Calendar may strip
 * anything that looks like an HTML tag.
 */
function withLogBlock(description: string, log: string[]): string {
  const lines = log.map((entry) => `  - ${entry}`);
  const block = [
    '[[ Calendar Warden actions:',
    ...lines,
    '',
    `  Calendar Warden: ${scriptProjectUrl()}`,
    ']]',
  ].join('\n');

  if (LOG_BLOCK_PATTERN.test(description)) {
    return description.replace(LOG_BLOCK_PATTERN, () => block);
  }
  return `${description}\n\n${block}`;
}
