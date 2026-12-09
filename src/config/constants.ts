export const MAX_EVENTS_TO_FETCH = 50;
export const NAG_INTERVAL_MS = 24 * 60 * 60 * 1000; // 24 hours in milliseconds
export const NAG_CLEANUP_INTERVAL_MS = 2 * NAG_INTERVAL_MS; // 48 hours in milliseconds

export const CALENDAR_RULES_PROPERTY = 'rules'; // Script Property
export const NAG_PROPERTY_PREFIX = 'NAG_:';
/** Script Property holding notifications a run failed to send, for the next run to send. */
export const UNSENT_NOTIFICATIONS_PROPERTY = 'unsentNotifications';

export enum GmailTags {
  MakeFree = 'free-calendar-event',
  MakeBusy = 'busy-calendar-event',
  MadeFree = 'calendar-event-made-free',
  MadeBusy = 'calendar-event-made-busy',
}
