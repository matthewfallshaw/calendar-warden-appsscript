import type { Capabilities } from '../capabilities';
import { reportError } from '../notifications/service';
import type { EventWithCalendarId } from '../types';
import type { Action, Job, UrlAction } from './Action';
import { escapeHtml } from './links';
import { findUrlAction, URL_ACTIONS } from './registry';

/**
 * Apply actions to an event in order, each seeing the previous one's result; patch the event
 * once if any changed it; then run their jobs. A failed patch throws (and no jobs run); a failed
 * job is reported as an error notification and the rest still run.
 *
 * Returns the event as the calendar stored it.
 */
export function applyActions(
  actions: Action[],
  event: EventWithCalendarId,
  caps: Capabilities
): EventWithCalendarId {
  let current = event;
  let dirty = false;
  const jobs: Job[] = [];
  for (const action of actions) {
    const result = action(current);
    current = result.updatedEvent;
    dirty = dirty || result.dirty;
    jobs.push(...result.jobs);
  }

  const stored = dirty ? caps.calendar.patch(event, current) : current;

  for (const job of jobs) {
    try {
      job.run(caps);
    } catch (error) {
      reportJobFailure(job, stored, error);
    }
  }
  return stored;
}

function reportJobFailure(job: Job, event: EventWithCalendarId, error: unknown): void {
  reportError(
    `job-failed-${job.label}-${event.calendarId}-${event.id}`,
    `<strong>${escapeHtml(job.label)}</strong> for event ${escapeHtml(event.id)}`,
    error
  );
}

export const URL_ACTION_OUTCOME = {
  applied: 'applied',
  notFound: 'notFound',
  failed: 'failed',
} as const;

export type UrlActionOutcome =
  | { kind: typeof URL_ACTION_OUTCOME.applied; event: EventWithCalendarId; action: UrlAction }
  | { kind: typeof URL_ACTION_OUTCOME.notFound }
  | { kind: typeof URL_ACTION_OUTCOME.failed; event: EventWithCalendarId; error: unknown };

/**
 * Apply the URL action named `actionKind` to one event, as an email link or add-on button asks.
 * An unknown action or a failed patch comes back as `failed`, and is reported (P2).
 */
export function applyUrlAction(
  actionKind: string,
  calendarId: string,
  eventId: string,
  caps: Capabilities
): UrlActionOutcome {
  const event = caps.calendar.get(calendarId, eventId);
  if (!event) {
    return { kind: URL_ACTION_OUTCOME.notFound };
  }
  try {
    console.log(`applying ${actionKind} to event ${eventId}`);
    const action = findUrlAction(actionKind);
    if (!action) {
      const known = URL_ACTIONS.map((urlAction) => urlAction.kind).join(', ');
      throw new Error(`Unknown action: ${actionKind}. Links can apply: ${known}.`);
    }
    return {
      kind: URL_ACTION_OUTCOME.applied,
      event: applyActions([action.action], event, caps),
      action,
    };
  } catch (error: unknown) {
    reportError(
      `url-action-${actionKind}-${calendarId}-${eventId}`,
      `Applying <strong>${escapeHtml(actionKind)}</strong> to event ${escapeHtml(eventId)}`,
      error
    );
    return { kind: URL_ACTION_OUTCOME.failed, event, error };
  }
}
