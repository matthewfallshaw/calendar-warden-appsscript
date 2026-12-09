import { z } from 'zod';
import type { Action, UrlAction } from './Action';

/**
 * Define an action that needs no configuration. Rules may write it as its bare kind,
 * `"makeFree"`, or like a configured action, `{"kind": "makeFree"}`.
 */
export function urlAction<K extends string>(
  kind: K,
  action: Action,
  text: { linkText: string; doneMessage: string }
): UrlAction<K> {
  return {
    kind,
    action,
    schema: z
      .union([z.literal(kind), z.strictObject({ kind: z.literal(kind) })])
      .transform((): Action => action),
    ...text,
  };
}
