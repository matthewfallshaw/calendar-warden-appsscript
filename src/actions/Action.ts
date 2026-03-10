import type { z } from 'zod';
import type { Capabilities } from '../capabilities';
import type { EventWithCalendarId } from '../types';

/**
 * Action - fully configured, ready-to-use result with user config baked into functions
 * This represents an action that can be applied to an event.
 */
export interface Action {
  kind: string;
  transform: (event: EventWithCalendarId) => EventWithCalendarId;
  sideEffect?: (event: EventWithCalendarId, caps: Capabilities) => void;

  // Representations of the Action on an Event, used by e.g. notifications
  templateGenerators?: (event: EventWithCalendarId) => Record<string, string>;

  // All changed or generated Events must output user visible logs.
  // This template generates those logs.
  eventLogTemplate: (event: EventWithCalendarId) => string;
}

/**
 * ActionSchemaType - Type constraint ensuring all registry entries output Action objects
 * All schemas in the registry must transform their input to produce Action objects.
 */
export type ActionSchemaType = z.ZodType<Action>;

/**
 * Report - simplified result type for action applications
 * The new system will handle logging automatically, so we only need the event.
 */
export interface Report {
  event: EventWithCalendarId;
}
