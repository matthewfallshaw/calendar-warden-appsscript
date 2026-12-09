import { applyActions } from '../actions/apply';
import type { Capabilities } from '../capabilities';
import { evaluateRecursiveMatcher } from '../rules/recursive-matcher';
import type { EventWithCalendarId, Rule } from '../types';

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
    current = applyActions(rule.actions, current, caps);
    if (!rule.continue) break;
  }
  return current;
}
