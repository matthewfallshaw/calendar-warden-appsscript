import { z } from 'zod';
import type { Action, UrlAction } from './Action';

/**
 * Define an action that needs no configuration. In rules it is written as its bare kind,
 * e.g. "makeFree".
 */
export function urlAction<K extends string>(
  kind: K,
  action: Action,
  text: { linkText: string; doneMessage: string }
): UrlAction<K> {
  return {
    kind,
    schema: z.literal(kind).transform((): Action => action),
    ...text,
  };
}
