import { transparencyOf } from '../calendar/transparency';
import type { EventWithCalendarId } from '../types';
import type { RecursiveMatcher, PrimitiveMatcher } from '../types/rules';

/**
 * Evaluate a recursive matcher against an event
 */
export function evaluateRecursiveMatcher(
  matcher: RecursiveMatcher,
  event: EventWithCalendarId
): boolean {
  // Handle composite matchers
  if ('and' in matcher) {
    return matcher.and.every((subMatcher) => evaluateRecursiveMatcher(subMatcher, event));
  }

  if ('or' in matcher) {
    return matcher.or.some((subMatcher) => evaluateRecursiveMatcher(subMatcher, event));
  }

  if ('not' in matcher) {
    return !evaluateRecursiveMatcher(matcher.not, event);
  }

  // Handle primitive matcher (TypeScript knows this is PrimitiveMatcher after the above checks)
  const primitive = matcher as PrimitiveMatcher;

  // Check summary regex - treat undefined/null as empty string
  if (primitive.summaryRegex) {
    const summary = event.summary ?? '';
    if (!primitive.summaryRegex.test(summary)) {
      return false;
    }
  }

  // Check description regex - treat undefined/null as empty string
  if (primitive.descriptionRegex) {
    const description = event.description ?? '';
    if (!primitive.descriptionRegex.test(description)) {
      return false;
    }
  }

  // Check transparency
  if (primitive.transparency) {
    if (transparencyOf(event) !== primitive.transparency) {
      return false;
    }
  }

  // If we get here, all specified conditions matched
  return true;
}
