import { z } from 'zod';
import type { Action, ActionSchemaType } from './Action';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';
import { eventActionLink, eventActionURL } from '../utils/formatting';

const ACTION_KIND = 'makeBusy' as const;

export const makeBusySchema: ActionSchemaType = z.literal(ACTION_KIND).transform(
  (): Action => ({
    kind: ACTION_KIND,
    transform: (event: EventWithCalendarId) => {
      if (event.transparency === TRANSPARENCY.opaque && event.description?.includes('[busy]')) {
        return event; // Already busy and tagged
      }

      let transformed = { ...event, transparency: TRANSPARENCY.opaque };

      // Add [busy] tag if not present
      if (transformed.description && transformed.description.includes('[busy]')) {
        // Tag already present, no need to add it
      } else {
        transformed.description = transformed.description
          ? transformed.description + '\n[busy]'
          : '[busy]';
      }

      return transformed;
    },
    eventLogTemplate: () => 'made busy',
    templateGenerators: (event: EventWithCalendarId) => ({
      [`action.${ACTION_KIND}.link`]: eventActionLink(ACTION_KIND, event),
      [`action.${ACTION_KIND}.url`]: eventActionURL(ACTION_KIND, event),
    }),
  })
);
