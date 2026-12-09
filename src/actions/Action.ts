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
