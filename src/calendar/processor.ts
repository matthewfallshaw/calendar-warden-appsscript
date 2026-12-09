import { escapeHtml } from '../actions/links';
import type { Capabilities } from '../capabilities';
import { addNotification, reportError } from '../notifications/service';
import { getRulesFromProperties } from '../rules/storage';
import type { EventWithCalendarId } from '../types';
import { NOTIFIABLE_KIND } from '../types/rules';
import { applyRules } from './apply-rules';

/**
 * checkAndFixCalendar
 */
export function checkAndFixCalendar(calendarId: string, caps: Capabilities): EventWithCalendarId[] {
  console.log(`checkAndFixCalendar: processing calendar ${calendarId}`);
  const rulesResult = getRulesFromProperties();
  if (!rulesResult.ok) {
    reportError('rules-unreadable', 'Reading the calendar rules', rulesResult.error);
    return [];
  }

  const { rules, notifiables } = rulesResult.value;

  // Send any rule validation notifications
  notifiables.forEach((notifiable) => addNotification(notifiable));

  const events = caps.calendar.upcoming(calendarId);
  const processedEvents = events.map((event) => {
    try {
      return applyRules(event, rules, caps);
    } catch (error) {
      reportEventFailure(event, error);
      return event;
    }
  });

  console.log(`checkAndFixCalendar: processed ${processedEvents.length} events`);

  // Return all processed events - notification handling is now done through rule actions
  return processedEvents;
}

function reportEventFailure(event: EventWithCalendarId, error: unknown): void {
  const reason = escapeHtml(error instanceof Error ? error.message : String(error));
  const title = escapeHtml(event.summary ?? 'no title');
  addNotification({
    kind: NOTIFIABLE_KIND.runtimeError,
    id: `event-failed-${event.calendarId}-${event.id}`,
    message: `<p>Applying rules to event ${event.id} (${title}) failed: ${reason}</p>`,
    timestamp: new Date(),
  });
}
