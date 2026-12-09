import type { Capabilities } from '../capabilities';
import { getProperty } from '../config/properties';
import type { EventWithCalendarId } from '../types';
import type { Action, ActionResult } from './Action';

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

export function getCalendarWardenSignature(): string {
  const selfLink = getProperty('selfLink');
  const message = 'This message was sent by CalendarWarden';
  const linkText = 'View CalendarWarden Script';
  return `\n\n<hr><p><em>${message}</em></p><p><a href="${selfLink}">${linkText}</a></p>`;
}
