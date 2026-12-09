import { urlAction } from './url-action';
import type { EventWithCalendarId } from '../types';
import { addEventLog } from './event-log';

function hasNoReminders(event: EventWithCalendarId): boolean {
  return event.reminders?.useDefault === false && !event.reminders.overrides?.length;
}

export const removeAlerts = urlAction(
  'removeAlerts',
  (event: EventWithCalendarId) => {
    if (hasNoReminders(event)) {
      return { updatedEvent: event, dirty: false, jobs: [] };
    }

    // `overrides: []` because a patch merges objects but replaces arrays: omitting it keeps them.
    const transformed = { ...event, reminders: { useDefault: false, overrides: [] } };
    const logged = addEventLog(transformed, 'alerts removed');
    return { updatedEvent: logged, dirty: true, jobs: [] };
  },
  { linkText: 'remove alerts', doneMessage: 'alerts removed' }
);
