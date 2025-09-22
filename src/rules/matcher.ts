import type { EventWithCalendarId, Matcher } from '../types';

export function eventMatchesRule(event: EventWithCalendarId, matcher: Matcher): boolean {
  const calendarWildcardOrMatches =
    matcher.calendarId === '*' || event.calendarId === matcher.calendarId;
  const summaryUndefOrMatches =
    matcher.summaryRegex === undefined ||
    (event.summary !== undefined && matcher.summaryRegex.test(event.summary));
  const descriptionUndefOrMatches =
    matcher.descriptionRegex === undefined ||
    (event.description !== undefined && matcher.descriptionRegex.test(event.description));

  return calendarWildcardOrMatches && summaryUndefOrMatches && descriptionUndefOrMatches;
}
