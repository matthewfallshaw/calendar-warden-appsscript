import { applyAction } from '../actions/registry';
import type { Capabilities } from '../capabilities';
import { addNotification, processBatchedNotifications } from '../notifications/service';
import { evaluateRecursiveMatcher } from '../rules/recursive-matcher';
import { getRulesFromProperties } from '../rules/storage';
import type { EventWithCalendarId } from '../types';

/**
 * checkAndFixCalendar
 */
export function checkAndFixCalendar(calendarId: string, caps: Capabilities): EventWithCalendarId[] {
  console.log(`checkAndFixCalendar: processing calendar ${calendarId}`);
  const rulesResult = getRulesFromProperties();
  if (!rulesResult.ok) {
    console.error('Failed to parse rules:', (rulesResult as { ok: false; error: Error }).error);
    return [];
  }

  const { rules, notifiables } = rulesResult.value;

  // Send any rule validation notifications
  notifiables.forEach((notifiable) => addNotification(notifiable));

  // Process events with valid rules
  const events = caps.calendar.upcoming(calendarId);
  const processedEvents = events.map((event) => {
    let currentEvent = event;

    for (const rule of rules) {
      // Check calendar ID match first
      if (!rule.calendarId.test(event.calendarId)) {
        continue;
      }

      // Then check if event matches rule conditions
      if (evaluateRecursiveMatcher(rule.matcher, currentEvent)) {
        console.log(`event: ${currentEvent.id} matched ${rule.name}`);

        // Apply each action in sequence
        for (const action of rule.actions) {
          const result = applyAction(action, currentEvent, caps);
          currentEvent = result.updatedEvent;
        }

        // If continue is false or not set, stop processing additional rules
        if (!rule.continue) {
          break;
        }
      }
    }

    return currentEvent;
  });

  // Rule validation errors are now handled above through the notification system

  console.log(`checkAndFixCalendar: processed ${processedEvents.length} events`);

  // Process any batched notifications at the end of the run
  processBatchedNotifications();

  // Return all processed events - notification handling is now done through rule actions
  return processedEvents;
}
