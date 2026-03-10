import { z } from 'zod';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';

const ACTION_KIND = 'removeAlerts' as const;

export const removeAlertsSchema: ActionSchemaType = z.literal(ACTION_KIND).transform(
  (): Action => ({
    kind: ACTION_KIND,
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
