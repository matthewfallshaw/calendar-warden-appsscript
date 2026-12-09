import type { EventWithCalendarId, Request } from './types';
import { createCapabilities } from './capabilities';
import { checkAndFixCalendar } from './calendar/processor';
import { checkEmailAccount } from './email/processor';
import { clearOldNagTimestamps } from './notifications/cleanup';
import { processBatchedNotifications, reportError } from './notifications/service';
import { getProperty } from './config/properties';
import { doGet as doGetHandler } from './web/handlers';
import { eventRefsIn } from './actions/links';
import { lookUpEvents, pressButton, reportAddonError } from './addon/message-card';
import { errorCard, eventsCard, nothingCard, redraw, toastOnly } from './addon/cards';

/**
 * How long a calendar run waits for one already in progress before giving up. Long enough for
 * the holder to finish, so a change trigger fired mid-run still gets a run that sees the change;
 * well inside the 6-minute execution limit.
 */
const SCRIPT_LOCK_WAIT_MS = 30_000;

/**
 * checkCalendars
 */
export function checkCalendars(): void {
  sendingNotifications('checkCalendars', () => {
    holdingScriptLock(() =>
      checkAndFixCalendar(getProperty('defaultCalendar'), createCapabilities())
    );
  });
}

/**
 * Check calendar, triggered from Calendar change event.
 */
export function checkCalendarFromChangeEvent(
  data: GoogleAppsScript.Events.CalendarEventUpdated
): EventWithCalendarId[] {
  return sendingNotifications(
    'checkCalendarFromChangeEvent',
    () => holdingScriptLock(() => checkAndFixCalendar(data.calendarId, createCapabilities())) ?? []
  );
}

/**
 * checkEmail
 */
export function checkEmail(): void {
  sendingNotifications('checkEmail', () => checkEmailAccount(createCapabilities()));
}

/**
 * Web App server. Handle GET requests (from links in generated emails).
 */
export function doGet(request: GoogleAppsScript.Events.DoGet): GoogleAppsScript.HTML.HtmlOutput {
  return sendingNotifications('doGet', () =>
    doGetHandler(request as unknown as Request, createCapabilities())
  );
}

/**
 * Run while no other run holds the script lock, so overlapping triggers don't both patch the
 * same events. Skips the run (returning undefined) if the lock stays held.
 */
function holdingScriptLock<T>(run: () => T): T | undefined {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(SCRIPT_LOCK_WAIT_MS)) {
    console.log('Another run holds the script lock; skipping this one.');
    return undefined;
  }
  try {
    return run();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Run, then send the notifications it queued. If it throws, report that too (P2) before
 * rethrowing, so the execution still shows as failed.
 */
function sendingNotifications<T>(entryPoint: string, run: () => T): T {
  try {
    return run();
  } catch (error: unknown) {
    reportError(`run-failed-${entryPoint}`, `<strong>${entryPoint}</strong>`, error);
    throw error;
  } finally {
    processBatchedNotifications();
  }
}

/**
 * Gmail add-on contextual trigger: fires on every opened message, so a message that links to no
 * events costs one getBody and one regex.
 */
export function onGmailMessage(
  e: GoogleAppsScript.Addons.EventObject
): GoogleAppsScript.Card_Service.Card[] {
  return sendingNotifications('onGmailMessage', () => {
    try {
      if (!e.gmail) {
        return [nothingCard()];
      }
      GmailApp.setCurrentMessageAccessToken(e.gmail.accessToken);
      const refs = eventRefsIn(GmailApp.getMessageById(e.gmail.messageId).getBody());
      if (refs.length === 0) {
        return [nothingCard()];
      }
      return [eventsCard(lookUpEvents(refs, createCapabilities()))];
    } catch (error: unknown) {
      return [errorCard(reportAddonError('onGmailMessage', error))];
    }
  });
}

/** Gmail add-on button callback (see BUTTON_CALLBACK). */
export function onCardButton(
  e: GoogleAppsScript.Addons.EventObject
): GoogleAppsScript.Card_Service.ActionResponse {
  return sendingNotifications('onCardButton', () => {
    try {
      const { rows, toast } = pressButton(e.commonEventObject.parameters, createCapabilities());
      return redraw(rows, toast);
    } catch (error: unknown) {
      return toastOnly(reportAddonError('onCardButton', error));
    }
  });
}

// Export the cleanup function directly
export { clearOldNagTimestamps };
