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
    (invocation): Action => ({
      kind: ACTION_KIND,
      transform: (event: EventWithCalendarId) => event, // Notify doesn't modify event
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
          kind: NOTIFIABLE_KIND.eventNotification,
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
