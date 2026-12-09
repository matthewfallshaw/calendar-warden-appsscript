import { z } from 'zod';
import { makeFree } from './make-free';
import { makeBusy } from './make-busy';
import { removeAlerts } from './remove-alerts';
import { notifySchemaFor } from './notify';
import { syncSchema } from './sync';
import type { ActionSchemaType, UrlAction } from './Action';

/** Actions an email link can apply (see UrlAction). */
export const URL_ACTIONS = [
  makeFree,
  makeBusy,
  removeAlerts,
] as const satisfies readonly UrlAction[];

/** URL actions the Gmail add-on offers as buttons on each event. */
export const CARD_ACTIONS = [makeFree, makeBusy] as const satisfies readonly UrlAction[];

const ACTION_REGISTRY = {
  [makeFree.kind]: makeFree.schema,
  [makeBusy.kind]: makeBusy.schema,
  [removeAlerts.kind]: removeAlerts.schema,
  notify: notifySchemaFor(URL_ACTIONS),
  sync: syncSchema,
} as const satisfies Record<string, ActionSchemaType>;

// ActionSchema union auto-generated from registry - no manual maintenance needed
export const ActionSchema = z.union(
  Object.values(ACTION_REGISTRY) as [ActionSchemaType, ...ActionSchemaType[]]
);

/** The URL action named `kind`, ignoring case: emails in the wild link with `action=makefree`. */
export function findUrlAction(kind: string): UrlAction | undefined {
  return URL_ACTIONS.find((action) => action.kind.toLowerCase() === kind.toLowerCase());
}
