import { urlAction } from './url-action';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';
import { addEventLog } from './event-log';

export const makeFree = urlAction(
  'makeFree',
  (event: EventWithCalendarId) => {
    const isAlreadyFree =
      event.transparency === TRANSPARENCY.transparent && !event.description?.includes('[busy]');
    if (isAlreadyFree) {
      return { updatedEvent: event, dirty: false, jobs: [] };
    }

    let transformed: EventWithCalendarId = { ...event, transparency: TRANSPARENCY.transparent };
    if (transformed.description?.includes('[busy]')) {
      transformed = {
        ...transformed,
        description: transformed.description.replace(/\n?\[busy\]/, ''),
      };
    }
    const logged = addEventLog(transformed, 'made free');
    return { updatedEvent: logged, dirty: true, jobs: [] };
  },
  { linkText: 'make <em>Free</em>', doneMessage: 'made <em>Free</em>' }
);
