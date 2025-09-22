import type { EventWithCalendarId } from '../types';
import { getProperty } from '../config/properties';
import { getRulesFromProperties } from '../rules/storage';
import { eventMatchesRule } from '../rules/matcher';
import { applyActions } from '../rules/actions';
import { upcomingEvents } from './events';
import {
  analyzeAllNagStatus,
  sendConsolidatedIssueEmail,
  updateAllNagTimestamps,
} from '../notifications/nag';

/**
 * checkAndFixCalendar
 */
export function checkAndFixCalendar(calendarId: string): EventWithCalendarId[] {
  Logger.log(`checkAndFixCalendar: processing calendar ${calendarId}`);
  const rulesResult = getRulesFromProperties();
  if (!rulesResult.ok) {
    console.error('Failed to parse rules:', rulesResult.error);
    return [];
  }

  const { validRules, invalidRules } = rulesResult.value;

  // Process events with valid rules
  const events = upcomingEvents(calendarId);
  const processedEvents = events.map((event) =>
    validRules.reduce((acc, rule) => {
      if (eventMatchesRule(acc, rule.matcher)) {
        Logger.log(`event: ${acc.id} matched rule for calendar ${rule.matcher.calendarId}`);
        return applyActions(acc, rule.actions);
      }
      return acc;
    }, event)
  );

  // Check for issues that need nagging (both rule errors and non-compliant events)
  let nonCompliantEvents: EventWithCalendarId[] = [];
  if (calendarId === getProperty('defaultCalendar')) {
    nonCompliantEvents = processedEvents.filter((event) => {
      const markedFree: boolean = event.transparency === 'transparent';
      const taggedBusy = !(!event.description || !event.description.match(/\[busy\]/));
      return !markedFree && !taggedBusy;
    });
  }

  // Use unified nag processing for both rule errors and event issues
  const allIssuesAnalysis = analyzeAllNagStatus(invalidRules, nonCompliantEvents);

  // Log detailed summary
  const ruleIssuesCount = allIssuesAnalysis.issuesToNag.filter(
    (issue) => issue.type === 'rule'
  ).length;
  const eventIssuesCount = allIssuesAnalysis.issuesToNag.filter(
    (issue) => issue.type === 'event'
  ).length;
  const ruleSkippedCount = allIssuesAnalysis.issuesSkipped.filter(
    (issue) => issue.type === 'rule'
  ).length;
  const eventSkippedCount = allIssuesAnalysis.issuesSkipped.filter(
    (issue) => issue.type === 'event'
  ).length;

  Logger.log(
    `checkAndFixCalendar: processed ${processedEvents.length} events, ` +
      `${nonCompliantEvents.length} non-compliant`
  );

  if (allIssuesAnalysis.allIssues.length > 0) {
    Logger.log(
      `nag summary: ${allIssuesAnalysis.issuesToNag.length} to nag ` +
        `(${ruleIssuesCount} rules, ${eventIssuesCount} events), ` +
        `${allIssuesAnalysis.issuesSkipped.length} skipped ` +
        `(${ruleSkippedCount} rules, ${eventSkippedCount} events)`
    );
  }

  if (allIssuesAnalysis.needsEmail) {
    sendConsolidatedIssueEmail(allIssuesAnalysis);
    updateAllNagTimestamps(allIssuesAnalysis.allIssues);
    return nonCompliantEvents;
  }

  return [];
}
