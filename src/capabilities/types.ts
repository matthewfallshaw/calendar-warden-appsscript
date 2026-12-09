import type { EventWithCalendarId } from '../types';

/**
 * Log level constants (P5 compliance - no magic strings)
 */
export const LOG_LEVEL = {
  info: 'info',
  warn: 'warn',
  error: 'error',
} as const;

export type LogLevel = (typeof LOG_LEVEL)[keyof typeof LOG_LEVEL];

export interface LogEntry {
  level: LogLevel;
  code: string;
  human: string;
  meta?: Record<string, unknown>;
}

/**
 * Capabilities interface — the IO operations that Actions/Jobs can perform.
 *
 * This is the user-facing DSL, not a dump of all GAS APIs. Infrastructure IO
 * (PropertiesService for nag timestamps, Session for user identity, script
 * properties for config storage) is handled separately.
 */
export interface Capabilities {
  calendar: {
    upcoming(calendarId: string): EventWithCalendarId[];
    /** Patch `read` (the event as last read) into `updated`; returns the event as stored. */
    patch(read: EventWithCalendarId, updated: EventWithCalendarId): EventWithCalendarId;
    insert(event: EventWithCalendarId, calendarId: string): EventWithCalendarId;
    get(calendarId: string, eventId: string): EventWithCalendarId | null;
    nameOf(calendarId: string): string;
  };
  log(entry: LogEntry): void;
}
