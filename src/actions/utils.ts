import { patchCalendarEvent } from '../calendar/events';
import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import type { Action, Report } from './Action';
import { ACTION_REGISTRY, type ActionType } from './registry';

// Constants for event logging
const CALENDAR_WARDEN_LOG_PROPERTY = 'calendarWarden.log';
const LOG_BLOCK_PATTERN = /\[\[ Calendar Warden actions:(.*?)\]\]/s;

/**
 * Apply an action to an event with automatic logging and persistence
 * Action objects contain all user configuration baked into their functions
 */
export function applyAction(action: Action, event: EventWithCalendarId): Report {
  // 1. Transform the event (pure function with user config baked in)
  const transformedEvent = action.transform(event);

  // 2. Add automatic event logging if anything changed (use deep equality check)
  const eventChanged = !deepEqual(transformedEvent, event);
  const loggedEvent = eventChanged
    ? addEventLog(transformedEvent, action.eventLogTemplate(transformedEvent))
    : transformedEvent;

  // 3. Persist changes if needed
  const persistedEvent = eventChanged ? patchCalendarEvent(loggedEvent) : loggedEvent;

  // 4. Run side effects (notification sending, sync operations, etc.)
  action.sideEffect?.(persistedEvent);

  // 5. Log the action for debugging/monitoring
  console.log(
    `Applied ${action.type} to event ${event.id}: ${action.eventLogTemplate(persistedEvent)}`
  );

  return { event: persistedEvent };
}

/**
 * Factory function for web handlers that only have actionType string
 * Used when doGet() receives simple action requests via URL parameters
 */
// TODO: `actionType` type is too wide.
//   Sync or Notify actions (ACTION_TYPE.sync or ACTION_TYPE.notify) will be invalid here.
export function createSimpleAction(actionType: ActionType): Action {
  return ACTION_REGISTRY[actionType].parse(actionType);
}

/**
 * Add log entry to event's Extended Properties (canonical) and description log block
 * (user visibility)
 */
function addEventLog(event: EventWithCalendarId, logEntry: string): EventWithCalendarId {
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
  const gasScriptLink = `<link to GAS script: ${getProperty('selfLink')}>`;

  if (LOG_BLOCK_PATTERN.test(description)) {
    // Update existing log block
    return description.replace(LOG_BLOCK_PATTERN, (_match, existing) => {
      return `[[ Calendar Warden actions:${existing}\n  ${logLine}\n\n  ${gasScriptLink}\n]]`;
    });
  } else {
    // Add new log block
    const logBlock = `\n\n[[ Calendar Warden actions:\n  ${logLine}\n\n  ${gasScriptLink}\n]]`;
    return description + logBlock;
  }
}

/**
 * Helper function for proper object equality checking
 * Note: This is a simple implementation. A more sophisticated deep equality check
 * could be implemented using a library like Lodash if needed.
 */
// TODO: Use Lodash. Appreciate the hustle, but this is garage league.
function deepEqual(obj1: unknown, obj2: unknown): boolean {
  if (obj1 === obj2) return true;

  if (obj1 == null || obj2 == null) return obj1 === obj2;

  if (typeof obj1 !== 'object' || typeof obj2 !== 'object') return obj1 === obj2;

  const record1 = obj1 as Record<string, unknown>;
  const record2 = obj2 as Record<string, unknown>;

  const keys1 = Object.keys(record1);
  const keys2 = Object.keys(record2);

  if (keys1.length !== keys2.length) return false;

  for (const key of keys1) {
    if (!keys2.includes(key)) return false;
    if (!deepEqual(record1[key], record2[key])) return false;
  }

  return true;
}

export function getCalendarWardenSignature(): string {
  const selfLink = getProperty('selfLink');
  const message = 'This message was sent by CalendarWarden';
  const linkText = 'View CalendarWarden Script';
  return `\n\n<hr><p><em>${message}</em></p><p><a href="${selfLink}">${linkText}</a></p>`;
}
