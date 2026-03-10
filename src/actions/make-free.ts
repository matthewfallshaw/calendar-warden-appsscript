import { z } from 'zod';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';
import { eventActionLink, eventActionURL } from '../utils/formatting';

const ACTION_KIND = 'makeFree' as const;

export const makeFreeSchema: ActionSchemaType = z.literal(ACTION_KIND).transform(
  (): Action => ({
    kind: ACTION_KIND,
    transform: (event: EventWithCalendarId) => {
      const isAlreadyFree =
        event.transparency === TRANSPARENCY.transparent && !event.description?.includes('[busy]');
      if (isAlreadyFree) {
        return event; // No change needed
      }

      let transformed = { ...event, transparency: TRANSPARENCY.transparent };
      if (transformed.description?.includes('[busy]')) {
        transformed.description = transformed.description.replace(/\n?\[busy\]/, '');
      }
      return transformed;
    },
    eventLogTemplate: () => 'made free',
    templateGenerators: (event: EventWithCalendarId) => ({
      [`action.${ACTION_KIND}.link`]: eventActionLink(ACTION_KIND, event),
      [`action.${ACTION_KIND}.url`]: eventActionURL(ACTION_KIND, event),
    }),
  })
);
