import { z } from 'zod';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';
import { addEventLog } from './utils';

const ACTION_KIND = 'makeBusy' as const;

export const makeBusySchema: ActionSchemaType = z.literal(ACTION_KIND).transform(
  (): Action => (event: EventWithCalendarId) => {
    if (event.transparency === TRANSPARENCY.opaque && event.description?.includes('[busy]')) {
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
  }
);
