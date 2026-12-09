import { z } from 'zod';
import { applyUrlAction, URL_ACTION_OUTCOME, type UrlActionOutcome } from '../actions/apply';
import type { EventRef } from '../actions/links';
import { findUrlAction } from '../actions/registry';
import type { Capabilities } from '../capabilities';
import { addNotification } from '../notifications/service';
import { NOTIFIABLE_KIND } from '../types/rules';
import { eventRows, plainText, summaryOf, type EventRow } from './card-model';

/** Keys of the string parameters an add-on button carries to its callback. */
const BUTTON_PARAM = {
  action: 'action',
  calendarId: 'calendarId',
  eventId: 'eventId',
  /** Every event in the message, as JSON, so the callback can redraw the card. */
  refs: 'refs',
} as const;

const NOT_FOUND = 'Event not found';

const ButtonParametersSchema = z.object({
  [BUTTON_PARAM.action]: z.string(),
  [BUTTON_PARAM.calendarId]: z.string(),
  [BUTTON_PARAM.eventId]: z.string(),
  [BUTTON_PARAM.refs]: z.string(),
});

const RefsSchema = z.array(z.object({ calendarId: z.string(), eventId: z.string() }));

function parseOrThrow<T>(schema: z.ZodType<T>, value: unknown): T {
  const result = schema.safeParse(value);
  if (!result.success) {
    throw new Error(`bad button parameters: ${z.prettifyError(result.error)}`);
  }
  return result.data;
}

export function lookUpEvents(refs: EventRef[], caps: Capabilities): EventRow[] {
  return eventRows(
    refs.map((ref) => ({ ref, event: caps.calendar.get(ref.calendarId, ref.eventId) }))
  );
}

/** Parameters for `button` on the row for `ref`, in a message linking to `refs`. */
export function buttonParameters(
  button: { actionKind: string },
  ref: EventRef,
  refs: EventRef[]
): Record<string, string> {
  return {
    [BUTTON_PARAM.action]: button.actionKind,
    [BUTTON_PARAM.calendarId]: ref.calendarId,
    [BUTTON_PARAM.eventId]: ref.eventId,
    [BUTTON_PARAM.refs]: JSON.stringify(refs),
  };
}

/**
 * Apply a pressed button's action (the same path as an email link, so P1 logging applies), then
 * look every event in the message up again. Returns the redrawn rows and a one-line toast.
 */
export function pressButton(
  parameters: Record<string, string>,
  caps: Capabilities
): { rows: EventRow[]; toast: string } {
  const params = parseOrThrow(ButtonParametersSchema, parameters);
  const refs = parseOrThrow(RefsSchema, JSON.parse(params[BUTTON_PARAM.refs]));
  const outcome = applyUrlAction(
    params[BUTTON_PARAM.action],
    params[BUTTON_PARAM.calendarId],
    params[BUTTON_PARAM.eventId],
    caps
  );
  return { rows: lookUpEvents(refs, caps), toast: toastFor(outcome, params[BUTTON_PARAM.action]) };
}

function toastFor(outcome: UrlActionOutcome, actionKind: string): string {
  switch (outcome.kind) {
    case URL_ACTION_OUTCOME.notFound:
      return NOT_FOUND;
    case URL_ACTION_OUTCOME.applied:
      return `${summaryOf(outcome.event)} ${plainText(outcome.action.doneMessage)}`;
    case URL_ACTION_OUTCOME.failed: {
      const reason = outcome.error instanceof Error ? outcome.error.message : String(outcome.error);
      const action = findUrlAction(actionKind);
      const doing = action ? plainText(action.linkText) : actionKind;
      const event = outcome.event;
      addNotification({
        kind: NOTIFIABLE_KIND.runtimeError,
        id: `addon-${actionKind}-${event.calendarId}-${event.id}`,
        message: `<p>Gmail add-on: couldn’t ${doing} event ${event.id}: ${reason}</p>`,
        timestamp: new Date(),
      });
      return `Couldn’t ${doing} “${summaryOf(event)}”: ${reason}`;
    }
  }
}

/** Queue an error Notifiable (P2) for an add-on failure; returns a line for the user. */
export function reportAddonError(where: string, error: unknown): string {
  const reason = error instanceof Error ? error.message : String(error);
  addNotification({
    kind: NOTIFIABLE_KIND.runtimeError,
    id: `addon-${where}`,
    message: `<p>Gmail add-on: <strong>${where}</strong> failed: ${reason}</p>`,
    timestamp: new Date(),
  });
  return `Calendar Warden failed: ${reason}`;
}
