import type { AllIssuesAnalysis, EventWithCalendarId, RawRule } from '../types';
import { eventSummary } from '../utils/formatting';
import { sendEmail } from './sender';
import { getCalendarWardenSignature } from '../actions/utils';

function eventsEmailBody(introText: string, events: EventWithCalendarId[]): string {
  return (
    introText +
    '\n\n<ul>\n' +
    events.reduce((acc, event) => {
      return acc + '  <li>' + eventSummary(event) + '</li>\n';
    }, '') +
    '</ul>'
  );
}

/**
 * Email a list of events, unless that list is empty.
 */
function issueEmailSubject(analysis: AllIssuesAnalysis): string {
  const ruleIssues = analysis.allIssues.filter((issue) => issue.type === 'rule');
  const eventIssues = analysis.allIssues.filter((issue) => issue.type === 'event');

  const subjectParts: string[] = [];
  if (ruleIssues.length > 0) {
    subjectParts.push('Rule Configuration Errors');
  }
  if (eventIssues.length > 0) {
    subjectParts.push('Non-Compliant Events');
  }

  return 'Calendar Warden: ' + subjectParts.join(' & ');
}

function issueEmailBody(analysis: AllIssuesAnalysis): string {
  const ruleIssues = analysis.allIssues.filter((issue) => issue.type === 'rule');
  const eventIssues = analysis.allIssues.filter((issue) => issue.type === 'event');

  let emailBody = '';

  // Add rule errors to email
  if (ruleIssues.length > 0) {
    emailBody += '<h2>Rule Configuration Errors</h2>\n';
    ruleIssues.forEach((issue) => {
      const ruleError = issue.item as { rule: RawRule; error: Error };
      emailBody += `<p><strong>Error:</strong> ${ruleError.error.message}</p>\n`;
      const ruleJson = JSON.stringify(ruleError.rule);
      emailBody += `<p><strong>Rule:</strong> <code>${ruleJson}</code></p>\n\n`;
    });
  }

  // Add event issues to email
  if (eventIssues.length > 0) {
    const events = eventIssues.map((issue) => issue.item as EventWithCalendarId);
    const introText =
      eventIssues.length > 1
        ? `<p>There are ${eventIssues.length} events that are not marked as <em>Free</em> ` +
          `and do not have <code>[busy]</code> in their descriptions.</p>`
        : '<p>There is 1 event that is not marked as <em>Free</em> and does not have ' +
          '<code>[busy]</code> in its description.</p>';
    emailBody +=
      '<h2>Non-Compliant Events</h2>\n' +
      introText +
      '<p>Please make these events <em>Free</em> or add <code>[busy]</code> ' +
      'to their descriptions.</p>\n';
    const eventEmailContent = eventsEmailBody('', events);
    emailBody += eventEmailContent.replace(/^.*<body[^>]*>/i, '').replace(/<\/body>.*$/i, '');
  }

  return emailBody + getCalendarWardenSignature();
}

export function sendIssueEmail(analysis: AllIssuesAnalysis): void {
  if (!analysis.needsEmail || analysis.allIssues.length === 0) return;

  const subject = issueEmailSubject(analysis);
  const body = issueEmailBody(analysis);

  sendEmail(body, {
    'Content-Type': 'text/html; charset=UTF-8',
    Subject: subject,
    To: Session.getActiveUser().getEmail(),
  });
}
