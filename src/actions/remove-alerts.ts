import { z } from 'zod';
import isEqual from 'fast-deep-equal';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';
import { addEventLog } from './utils';

const ACTION_KIND = 'removeAlerts' as const;

export const removeAlertsSchema: ActionSchemaType = z.literal(ACTION_KIND).transform(
  (): Action => (event: EventWithCalendarId) => {
    const desiredReminders = { useDefault: false };
    if (isEqual(event.reminders, desiredReminders)) {
      return { updatedEvent: event, dirty: false, jobs: [] };
    }

    const transformed = { ...event, reminders: desiredReminders };
    const logged = addEventLog(transformed, 'alerts removed');
    return { updatedEvent: logged, dirty: true, jobs: [] };
  }
);
