import { urlAction } from './url-action';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';
import { addEventLog } from './event-log';
import { transparencyOf } from '../calendar/transparency';

export const makeBusy = urlAction(
  'makeBusy',
  (event: EventWithCalendarId) => {
    if (transparencyOf(event) === TRANSPARENCY.opaque && event.description?.includes('[busy]')) {
      return { updatedEvent: event, dirty: false, jobs: [] };
    }

    let transformed: EventWithCalendarId = { ...event, transparency: TRANSPARENCY.opaque };

    if (!transformed.description?.includes('[busy]')) {
      transformed = {
        ...transformed,
        description: transformed.description ? transformed.description + '\n[busy]' : '[busy]',
      };
    }

    const logged = addEventLog(transformed, 'made busy');
    return { updatedEvent: logged, dirty: true, jobs: [] };
  },
  { linkText: 'make <em>Busy</em>', doneMessage: 'made <em>Busy</em>' }
);
