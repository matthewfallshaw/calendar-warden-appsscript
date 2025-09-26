import { z } from 'zod';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';

const ACTION_TYPE = 'removeAlerts' as const;

export const removeAlertsSchema: ActionSchemaType = z.literal(ACTION_TYPE).transform(
  (): Action => ({
    type: ACTION_TYPE,
    transform: (event: EventWithCalendarId) => {
      // Set reminders to disabled
      return {
        ...event,
        reminders: { useDefault: false },
      };
    },
    eventLogTemplate: () => 'alerts removed',
  })
);
