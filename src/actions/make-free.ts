import { z } from 'zod';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';
import { addEventLog } from './utils';

const ACTION_KIND = 'makeFree' as const;

export const makeFreeSchema: ActionSchemaType = z.literal(ACTION_KIND).transform(
  (): Action => (event: EventWithCalendarId) => {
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
  }
);
