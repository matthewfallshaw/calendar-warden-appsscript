import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY, type TransparencyValue } from '../types/rules';

/**
 * Google omits `transparency` when it is the default, `opaque`.
 * https://developers.google.com/workspace/calendar/api/v3/reference/events
 */
export function transparencyOf(event: EventWithCalendarId): TransparencyValue {
  return event.transparency === TRANSPARENCY.transparent
    ? TRANSPARENCY.transparent
    : TRANSPARENCY.opaque;
}
