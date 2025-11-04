import { applyAction } from '../actions/registry';
import { addNotification, processBatchedNotifications } from '../notifications/service';
import { evaluateRecursiveMatcher } from '../rules/recursive-matcher';
import { getRulesFromProperties } from '../rules/storage';
import type { EventWithCalendarId } from '../types';
import { upcomingEvents } from './events';

/**
 * checkAndFixCalendar
 */
export function checkAndFixCalendar(calendarId: string): EventWithCalendarId[] {
  console.log(`checkAndFixCalendar: processing calendar ${calendarId}`);
  const rulesResult = getRulesFromProperties();
  if (!rulesResult.ok) {
    console.error('Failed to parse rules:', (rulesResult as { ok: false; error: Error }).error);
    return [];
  }

  const { rules, notifiables } = rulesResult.value;

  // Process events with valid rules
  const events = upcomingEvents(calendarId);
  // TODO: I think this isn't a map — many events won't match any rules, some will match multiple times. I think we want to collect some counts for logging, but mostly we want to collect Notifiables.
  const processedEvents = events.map((event) => {
    // TODO: Why are you renaming this `processedEvent` when it hasn't been processed yet?
    let processedEvent = event;

    for (const rule of rules) {
      // Check calendar ID match first
      if (!rule.calendarId.test(event.calendarId)) {
        continue;
      }

      // Then check if event matches rule conditions
      if (evaluateRecursiveMatcher(rule.matcher, processedEvent)) {
        console.log(`event: ${processedEvent.id} matched ${rule.name}`);

        // Apply each action in sequence
        for (const action of rule.actions) {
          const result = applyAction(action, processedEvent);
          // TODO: Consider what output we want here — we may have triggered some number of side effects (creating new sync'd events, updating changed previously sync'd events (though those *should have* been caught by `checkCalendarFromChangeEvent()`), )
          processedEvent = result.event;
        }

        // If continue is false or not set, stop processing additional rules
        if (!rule.continue) {
          break;
        }
      }
    }

    return processedEvent;
  });

  // Rule validation errors are now handled above through the notification system

  console.log(`checkAndFixCalendar: processed ${processedEvents.length} events`);

  // Process any batched notifications at the end of the run
  processBatchedNotifications();

  // Return all processed events - notification handling is now done through rule actions
  return processedEvents;
}
