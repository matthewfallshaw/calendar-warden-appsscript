import type { EventWithCalendarId, NagIssue, AllIssuesAnalysis, RawRule } from '../types';
import { NAG_INTERVAL_MS, RULE_NAG_PREFIX, EVENT_NAG_PREFIX } from '../config/constants';
import { generateRuleUid } from '../rules/parser';
import { sendIssueEmail } from '../email/templates';

function eventNagPropertyKey(event: EventWithCalendarId): string {
  return `${EVENT_NAG_PREFIX}${event.id.toString()}`;
}

function shouldNagAbout(nagKey: string): boolean {
  const scriptProperties = PropertiesService.getScriptProperties();
  const lastNagTime = scriptProperties.getProperty(nagKey);
  const now = new Date().getTime();

  return !lastNagTime || now - Number(lastNagTime) > NAG_INTERVAL_MS;
}

export function analyzeAllNagStatus(
  ruleErrors: { rule: RawRule; error: Error }[],
  events: EventWithCalendarId[]
): AllIssuesAnalysis {
  const allIssues: NagIssue[] = [];
  const issuesToNag: NagIssue[] = [];
  const issuesSkipped: NagIssue[] = [];
  let needsEmail = false;

  // Analyze rule errors
  ruleErrors.forEach(({ rule, error }) => {
    const nagKey = `${RULE_NAG_PREFIX}${generateRuleUid(rule)}`;
    const issue: NagIssue = {
      type: 'rule',
      nagKey,
      item: { rule, error },
    };
    allIssues.push(issue);

    if (shouldNagAbout(nagKey)) {
      needsEmail = true;
      issuesToNag.push(issue);
    } else {
      issuesSkipped.push(issue);
    }
  });

  // Analyze event issues
  events.forEach((event) => {
    const nagKey = eventNagPropertyKey(event);
    const issue: NagIssue = {
      type: 'event',
      nagKey,
      item: event,
    };
    allIssues.push(issue);

    if (shouldNagAbout(nagKey)) {
      needsEmail = true;
      issuesToNag.push(issue);
    } else {
      issuesSkipped.push(issue);
    }
  });

  return { needsEmail, allIssues, issuesToNag, issuesSkipped };
}

export function sendConsolidatedIssueEmail(analysis: AllIssuesAnalysis): void {
  sendIssueEmail(analysis);
}

export function updateAllNagTimestamps(issues: NagIssue[]): void {
  const scriptProperties = PropertiesService.getScriptProperties();
  const now = new Date().getTime();

  issues.forEach((issue) => {
    scriptProperties.setProperty(issue.nagKey, now.toString());
  });
}
