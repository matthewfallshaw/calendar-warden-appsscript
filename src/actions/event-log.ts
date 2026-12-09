import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';

// Constants for event logging
const CALENDAR_WARDEN_LOG_PROPERTY = 'calendarWarden.log';
// The block spans lines; group 1 is its entries (the script link line follows them).
const LOG_BLOCK_PATTERN =
  /\[\[ Calendar Warden actions:\n([\s\S]*?)\n\n {2}<link to GAS script:[^\n]*\n\]\]/;

/**
 * Add log entry to event's Extended Properties (canonical) and description log block
 * (user visibility)
 */
export function addEventLog(event: EventWithCalendarId, logEntry: string): EventWithCalendarId {
  const timestamp = new Date().toISOString();
  const logLine = `- ${timestamp}: ${logEntry}`;
  const log = [...readEventLog(event), `${timestamp}: ${logEntry}`];

  return {
    ...event,
    extendedProperties: {
      ...event.extendedProperties,
      private: {
        ...event.extendedProperties?.private,
        [CALENDAR_WARDEN_LOG_PROPERTY]: JSON.stringify(log),
      },
    },
    description: updateDescriptionLogBlock(event.description || '', logLine),
  };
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
 * Update or create log block in event description
 */
function updateDescriptionLogBlock(description: string, logLine: string): string {
  const link = `<link to GAS script: ${getProperty('selfLink')}>`;
  const block = (entries: string) => `[[ Calendar Warden actions:\n${entries}\n\n  ${link}\n]]`;

  if (LOG_BLOCK_PATTERN.test(description)) {
    return description.replace(LOG_BLOCK_PATTERN, (_match, entries) =>
      block(`${entries}\n  ${logLine}`)
    );
  }
  return `${description}\n\n${block(`  ${logLine}`)}`;
}
