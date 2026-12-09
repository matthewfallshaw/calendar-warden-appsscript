import { z } from 'zod';
import { addNotification } from '../notifications/service';
import { NOTIFIABLE_KIND } from '../types/rules';
import type { EventWithCalendarId, Notifiable } from '../types';
import { getCalendarName, processTemplate } from '../utils/templates';
import type { Action, ActionSchemaType } from './Action';

const ACTION_KIND = 'notify' as const;

export const notifySchema: ActionSchemaType = z
  .object({
    kind: z.literal(ACTION_KIND),
    template: z.string().min(1, 'Template cannot be empty'),
    subject: z.string().optional(),
  })
  .transform(
    (invocation): Action =>
      (event: EventWithCalendarId) => ({
        updatedEvent: event,
        dirty: false,
        jobs: [
          {
            label: ACTION_KIND,
            run: () => {
              const context: Record<string, string> = {
                'event.summary': event.summary || '',
                'event.description': event.description || '',
                'event.location': event.location || '',
                'event.status': event.status || '',
                'event.transparency': event.transparency || '',
                'calendar.name': getCalendarName(event.calendarId),
              };

              const emailBody = processTemplate(invocation.template, context);
              const subject = invocation.subject
                ? processTemplate(invocation.subject, context)
                : `Calendar Warden: ${event.summary}`;

              const notification: Notifiable = {
                kind: NOTIFIABLE_KIND.eventNotification,
                id: `event-${event.calendarId}-${event.id}`,
                message: `<p><strong>${subject}</strong></p>${emailBody}`,
                timestamp: new Date(),
              };

              addNotification(notification);
            },
          },
        ],
      })
  );
