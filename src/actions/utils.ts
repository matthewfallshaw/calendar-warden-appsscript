import type { Capabilities } from '../capabilities';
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
