import type { Action } from '../actions/Action';
import { applyActions } from '../actions/apply';
import { escapeHtml } from '../actions/links';
import { REPEAT_LIMIT, repeatedLogEntry } from '../actions/event-log';
import { addNotification } from '../notifications/service';
import type { Capabilities } from '../capabilities';
import { evaluateRecursiveMatcher } from '../rules/recursive-matcher';
import type { EventWithCalendarId, Rule } from '../types';
import { NOTIFIABLE_KIND } from '../types/rules';

/**
 * Apply each rule that matches the event, in order, matching each against the event as earlier
 * rules left it. A matching rule stops further rules unless it has `continue: true`.
 * Each matching rule patches the event at most once.
 */
export function applyRules(
  event: EventWithCalendarId,
  rules: Rule[],
  caps: Capabilities
): EventWithCalendarId {
  let current = event;
  for (const rule of rules) {
    if (!rule.calendarId.test(current.calendarId)) continue;
    if (!evaluateRecursiveMatcher(rule.matcher, current)) continue;

    console.log(`event: ${current.id} matched ${rule.name}`);
    current = applyActions(rule.actions.map(refusingReverted), current, caps);
    if (!rule.continue) break;
  }
  return current;
}

/**
 * The action, refusing to apply itself again to an event it has already changed REPEAT_LIMIT
 * times in a day: something keeps changing the event back, and each patch would trigger
 * another run. Reports the event instead.
 */
function refusingReverted(action: Action): Action {
  return (event) => {
    const result = action(event);
    if (!result.dirty) return result;

    const repeated = repeatedLogEntry(event, result.updatedEvent, new Date());
    if (repeated === null) return result;

    reportReverting(event, repeated);
    return { updatedEvent: event, dirty: false, jobs: [] };
  };
}

function reportReverting(event: EventWithCalendarId, logged: string): void {
  const title = escapeHtml(event.summary ?? 'no title');
  addNotification({
    kind: NOTIFIABLE_KIND.runtimeError,
    id: `event-reverting-${event.calendarId}-${event.id}-${logged}`,
    message:
      `<p>Event ${event.id} (${title}) keeps reverting: Calendar Warden has logged ` +
      `"${escapeHtml(logged)}" on it ${REPEAT_LIMIT} times in the last day, so it has stopped. ` +
      'Something else may be changing the event back.</p>',
    timestamp: new Date(),
  });
}
