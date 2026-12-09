import { z } from 'zod';
import { makeFree } from './make-free';
import { makeBusy } from './make-busy';
import { removeAlerts } from './remove-alerts';
import { notifySchemaFor } from './notify';
import { syncSchema } from './sync';
import type { ActionSchemaType, UrlAction } from './Action';

/** Actions an email link can apply (see UrlAction). */
const URL_ACTIONS = [makeFree, makeBusy, removeAlerts] as const satisfies readonly UrlAction[];

export const ACTION_REGISTRY = {
  [makeFree.kind]: makeFree.schema,
  [makeBusy.kind]: makeBusy.schema,
  [removeAlerts.kind]: removeAlerts.schema,
  notify: notifySchemaFor(URL_ACTIONS),
  sync: syncSchema,
} as const satisfies Record<string, ActionSchemaType>;

// Type-safe action types derived from registry
export type ActionKind = keyof typeof ACTION_REGISTRY;

// Action type constants for type safety - auto-generated from registry
export const ACTION_KIND = Object.fromEntries(
  (Object.keys(ACTION_REGISTRY) as ActionKind[]).map((key) => [key, key])
) as { [K in ActionKind]: K };

// ActionSchema union auto-generated from registry - no manual maintenance needed
export const ActionSchema = z.union(
  Object.values(ACTION_REGISTRY) as [ActionSchemaType, ...ActionSchemaType[]]
);

// Re-export functions from utils for convenience
export { applyAction } from './utils';
