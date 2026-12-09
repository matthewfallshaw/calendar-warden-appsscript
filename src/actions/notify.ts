import { z } from 'zod';
import { addNotification } from '../notifications/service';
import { NOTIFIABLE_KIND } from '../types/rules';
import type { EventWithCalendarId, Notifiable } from '../types';
import { getCalendarName, processTemplate } from '../utils/templates';
import type { Action, ActionSchemaType, UrlAction } from './Action';
import { actionLink, actionUrl, eventLink, eventStart } from './links';

const ACTION_KIND = 'notify' as const;

function templateContext(
  event: EventWithCalendarId,
  urlActions: readonly UrlAction[]
): Record<string, string> {
  const actionEntries = urlActions.flatMap((action) => [
    [`action.${action.kind}.url`, actionUrl(action, event)],
    [`action.${action.kind}.link`, actionLink(action, event)],
  ]);
  return {
    'event.summary': event.summary || '',
    'event.description': event.description || '',
    'event.location': event.location || '',
    'event.status': event.status || '',
    'event.transparency': event.transparency || '',
    'event.start': eventStart(event),
    'event.link': eventLink(event),
    'calendar.name': getCalendarName(event.calendarId),
    ...Object.fromEntries(actionEntries),
  };
}

/** Templates get `{{action.<kind>.url}}` and `{{action.<kind>.link}}` for each of `urlActions`. */
export function notifySchemaFor(urlActions: readonly UrlAction[]): ActionSchemaType {
  return z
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
                const context = templateContext(event, urlActions);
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
}
