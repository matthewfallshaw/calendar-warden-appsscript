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

  // Add to Extended Properties for canonical logging using structured JSON
  const updatedEvent = { ...event };
  if (!updatedEvent.extendedProperties) {
    updatedEvent.extendedProperties = { private: {} };
  }

  // Use JSON structure for machine-readable logging
  const existingLogJson = updatedEvent.extendedProperties.private?.[CALENDAR_WARDEN_LOG_PROPERTY];
  const existingLog: string[] = existingLogJson ? JSON.parse(existingLogJson) : [];
  const updatedLog = [...existingLog, `${timestamp}: ${logEntry}`];
  updatedEvent.extendedProperties.private![CALENDAR_WARDEN_LOG_PROPERTY] =
    JSON.stringify(updatedLog);

  // Also add to description log block for user visibility
  updatedEvent.description = updateDescriptionLogBlock(updatedEvent.description || '', logLine);

  return updatedEvent;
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
