import type { z } from 'zod';
import type { Capabilities } from '../capabilities';
import type { EventWithCalendarId } from '../types';

export type Job = {
  label: string;
  run: (caps: Capabilities) => void;
};

export type ActionResult = {
  updatedEvent: EventWithCalendarId;
  dirty: boolean;
  jobs: Job[];
};

/**
 * Action — a fully configured function that transforms an event and returns
 * the updated event, a dirty flag, and deferred IO jobs.
 */
export type Action = (event: EventWithCalendarId) => ActionResult;

/**
 * ActionSchemaType — type constraint ensuring all registry entries
 * parse their input into an Action function.
 */
export type ActionSchemaType = z.ZodType<Action>;

/**
 * UrlAction — an action that needs no configuration, so a link in an email can
 * apply it to one event (see `doGet`). Defined once, in its own module; listed
 * in the registry's URL_ACTIONS.
 */
export type UrlAction<K extends string = string> = {
  kind: K;
  action: Action;
  schema: ActionSchemaType;
  /** HTML anchor text for a link that applies the action, e.g. "make <em>Free</em>" */
  linkText: string;
  /** HTML fragment completing "Event …" once applied, e.g. "made <em>Free</em>" */
  doneMessage: string;
};
