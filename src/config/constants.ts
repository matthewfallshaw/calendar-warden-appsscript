export const MAX_EVENTS_TO_FETCH = 50;
export const NAG_INTERVAL_MS = 24 * 60 * 60 * 1000; // 24 hours in milliseconds
export const NAG_CLEANUP_INTERVAL_MS = 2 * NAG_INTERVAL_MS; // 48 hours in milliseconds

import { TransparencyAction } from '../types/rules';

export const ACTION_MAKE_FREE: import('../types').Action = TransparencyAction.MakeFree;
export const ACTION_MAKE_BUSY: import('../types').Action = TransparencyAction.MakeBusy;

export const CALENDAR_RULES_PROPERTY = 'rules'; // Script Property
export const NAG_PROPERTY_PREFIX = 'NAG_:';
export const RULE_NAG_PREFIX = NAG_PROPERTY_PREFIX + 'RULE_';
export const EVENT_NAG_PREFIX = NAG_PROPERTY_PREFIX + 'EVENT_';

export enum GmailTags {
  MakeFree = 'free-calendar-event',
  MakeBusy = 'busy-calendar-event',
  MadeFree = 'calendar-event-made-free',
  MadeBusy = 'calendar-event-made-busy',
}
