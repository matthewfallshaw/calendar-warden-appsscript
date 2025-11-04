import { z } from 'zod';
import { makeFreeSchema } from './make-free';
import { makeBusySchema } from './make-busy';
import { removeAlertsSchema } from './remove-alerts';
import { notifySchema } from './notify';
import { syncSchema } from './sync';
import type { ActionSchemaType } from './Action';

export const ACTION_REGISTRY = {
  makeFree: makeFreeSchema,
  makeBusy: makeBusySchema,
  removeAlerts: removeAlertsSchema,
  notify: notifySchema,
  sync: syncSchema,
} as const satisfies Record<string, ActionSchemaType>;

// Type-safe action types derived from registry
export type ActionType = keyof typeof ACTION_REGISTRY;

// Action type constants for type safety - auto-generated from registry
export const ACTION_TYPE = Object.fromEntries(
  (Object.keys(ACTION_REGISTRY) as ActionType[]).map((key) => [key, key])
) as { [K in ActionType]: K };

// ActionSchema union auto-generated from registry - no manual maintenance needed
export const ActionSchema = z.union(
  Object.values(ACTION_REGISTRY) as [ActionSchemaType, ...ActionSchemaType[]]
);

// Re-export functions from utils for convenience
export { applyAction, createSimpleAction } from './utils';
