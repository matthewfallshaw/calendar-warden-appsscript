import type { Capabilities } from '../capabilities';
import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import type { Action, ActionResult } from './Action';
import { ACTION_REGISTRY } from './registry';

/**
 * Apply an action to an event: call the action, persist if dirty, run jobs.
 */
export function applyAction(
  action: Action,
  event: EventWithCalendarId,
  caps: Capabilities
): ActionResult {
  const result = action(event);
  if (result.dirty) caps.calendar.patch(result.updatedEvent);
  for (const job of result.jobs) {
    try {
      job.run(caps);
    } catch (e) {
      console.error(`Job ${job.label} failed:`, e);
    }
  }
  return result;
}

/**
 * Simple action types that can be triggered via URL (no configuration required)
 * These are actions that accept string literals as input (vs objects)
 *
 * NOTE: This should include all actions from ACTION_REGISTRY that use z.literal()
 * and exclude actions that use z.object() (like notify, sync)
 */
type SimpleActionType = 'makeFree' | 'makeBusy' | 'removeAlerts';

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

export function getCalendarWardenSignature(): string {
  const selfLink = getProperty('selfLink');
  const message = 'This message was sent by CalendarWarden';
  const linkText = 'View CalendarWarden Script';
  return `\n\n<hr><p><em>${message}</em></p><p><a href="${selfLink}">${linkText}</a></p>`;
}
