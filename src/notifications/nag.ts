import { EVENT_NAG_PREFIX, NAG_INTERVAL_MS, RULE_NAG_PREFIX } from '../config/constants';
import { sendIssueEmail } from '../email/templates';
import type { AllIssuesAnalysis, EventWithCalendarId, NagIssue } from '../types';
import stringify from 'json-stable-stringify';

/**
 * Generate a deterministic UID for a rule using SHA-256 hash
 * This ensures consistent nag tracking for the same rule content
 */
function generateRuleUid(rule: unknown): string {
  // Create a deterministic string representation using json-stable-stringify
  const ruleString = stringify(rule);

  // Generate SHA-256 hash using Google Apps Script Utilities
  const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, ruleString);

  // Convert to hex string and take first 12 characters for reasonable length
  const hexHash = hash.map((byte) => (byte & 0xff).toString(16).padStart(2, '0')).join('');
  return `rule-${hexHash.substring(0, 12)}`;
}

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
  ruleErrors: { rule: unknown; error: Error }[],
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
