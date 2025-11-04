import { z } from 'zod';
import { addNotification } from '../notifications/service';
import type { EventWithCalendarId, Notifiable } from '../types';
import { getCalendarName, processTemplate } from '../utils/templates';
import type { Action, ActionSchemaType } from './Action';

const ACTION_TYPE = 'notify' as const;

export const notifySchema: ActionSchemaType = z
  .object({
    type: z.literal(ACTION_TYPE),
    template: z.string().min(1, 'Template cannot be empty'),
    subject: z.string().optional(),
  })
  .transform(
    (invocation): Action => ({
      type: ACTION_TYPE,
      transform: (event: EventWithCalendarId) => event, // Notify doesn't modify event
      // TODO: We're currently considering Notifiables as side effects, which is in some sense clean (since it keeps notifications out of the shape of other Actions), but… side effects! Sync actions seem like we're nearly *forced* to consider their purpose to be a side effect, but just as we've already mixed Notifiables into Rule processing, perhaps we promote it up to the shape of Actions, so that they *return* Notifiables, instead of side effecting them?
      sideEffect: (event: EventWithCalendarId) => {
        // Build a minimal context for template processing
        // Note: Full rule context not available here, only event and invocation data
        const context: Record<string, string> = {
          'event.summary': event.summary || '',
          'event.description': event.description || '',
          'event.location': event.location || '',
          'event.status': event.status || '',
          'event.transparency': event.transparency || '',
          'calendar.name': getCalendarName(event.calendarId),
          // Add other basic event properties as needed
        };

        // Process templates
        const emailBody = processTemplate(invocation.template, context);
        const subject = invocation.subject
          ? processTemplate(invocation.subject, context)
          : `Calendar Warden: ${event.summary}`;

        // Create notification
        const notification: Notifiable = {
          type: 'eventNotification',
          id: `event-${event.calendarId}-${event.id}`,
          message: `<p><strong>${subject}</strong></p>${emailBody}`,
          timestamp: new Date(),
        };

        // Send notification
        addNotification(notification);
      },
      eventLogTemplate: () => {
        const subject = invocation.subject || 'Calendar Warden notification';
        return `notification sent: ${subject}`;
      },
    })
  );
