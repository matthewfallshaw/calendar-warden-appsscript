import type { Capabilities } from '../capabilities';
import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import type { Action, Report } from './Action';
import { ACTION_REGISTRY } from './registry';
import isEqual from 'fast-deep-equal';

// Constants for event logging
const CALENDAR_WARDEN_LOG_PROPERTY = 'calendarWarden.log';
const LOG_BLOCK_PATTERN = /\[\[ Calendar Warden actions:(.*?)\]\]/;

/**
 * Apply an action to an event with automatic logging and persistence
 * Action objects contain all user configuration baked into their functions
 */
export function applyAction(
  action: Action,
  event: EventWithCalendarId,
  caps: Capabilities
): Report {
  // 1. Transform the event (pure function with user config baked in)
  const transformedEvent = action.transform(event);

  // 2. Add automatic event logging if anything changed (use deep equality check)
  const eventChanged = !deepEqual(transformedEvent, event);
  const loggedEvent = eventChanged
    ? addEventLog(transformedEvent, action.eventLogTemplate(transformedEvent))
    : transformedEvent;

  // 3. Persist changes if needed
  const persistedEvent = eventChanged ? caps.calendar.patch(loggedEvent) : loggedEvent;

  // 4. Run side effects (notification sending, sync operations, etc.)
  action.sideEffect?.(persistedEvent, caps);

  // 5. Log the action for debugging/monitoring
  console.log(
    `Applied ${action.kind} to event ${event.id}: ${action.eventLogTemplate(persistedEvent)}`
  );

  return { event: persistedEvent };
}

/**
 * Simple action types that can be triggered via URL (no configuration required)
 * These are actions that accept string literals as input (vs objects)
 *
 * NOTE: This should include all actions from ACTION_REGISTRY that use z.literal()
 * and exclude actions that use z.object() (like notify, sync)
 */
type SimpleActionType = 'makeFree' | 'makeBusy' | 'removeAlerts';

// Simple actions are: 'makeFree' | 'makeBusy' | 'removeAlerts'

/**
 * Factory function for web handlers that only have actionType string
 * Used when doGet() receives simple action requests via URL parameters
 * Only supports simple actions that don't require configuration
 */
export function createSimpleAction(actionType: string): Action {
  const simpleActionType = actionType as SimpleActionType;

  if (!['makeFree', 'makeBusy', 'removeAlerts'].includes(simpleActionType)) {
    const supportedActions = 'makeFree, makeBusy, and removeAlerts';
    const message =
      `Unsupported simple action: ${actionType}. ` +
      `Only ${supportedActions} are supported via URL.`;
    throw new Error(message);
  }

  return ACTION_REGISTRY[simpleActionType].parse(simpleActionType);
}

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
 * Helper function for proper object equality checking using Lodash
 */
function deepEqual(obj1: unknown, obj2: unknown): boolean {
  return isEqual(obj1, obj2);
}

export function getCalendarWardenSignature(): string {
  const selfLink = getProperty('selfLink');
  const message = 'This message was sent by CalendarWarden';
  const linkText = 'View CalendarWarden Script';
  return `\n\n<hr><p><em>${message}</em></p><p><a href="${selfLink}">${linkText}</a></p>`;
}
