import { z } from 'zod';
import isEqual from 'fast-deep-equal';
import type { Capabilities } from '../capabilities';
import { LOG_LEVEL } from '../capabilities/types';
import type { EventWithCalendarId } from '../types';
import { processTemplate } from '../utils/templates';
import type { Action, ActionSchemaType } from './Action';
import { addEventLog } from './event-log';
import { TRANSPARENCY } from '../types/rules';

const ACTION_KIND = 'sync' as const;

const SyncInvocationSchema = z.object({
  kind: z.literal(ACTION_KIND),
  targetCalendars: z
    .array(z.string().min(1, 'Target calendar ID cannot be empty'))
    .min(1, 'At least one target calendar is required'),
  excludeFields: z.array(z.string()).optional(),
  summaryTemplate: z.string().optional(),
  descriptionTemplate: z.string().optional(),
  /** Transparency of the copies; defaults to the source event's. */
  transparency: z.enum([TRANSPARENCY.transparent, TRANSPARENCY.opaque]).optional(),
});

type SyncInvocation = z.infer<typeof SyncInvocationSchema>;

/** One sync invocation, resolved to a single target calendar. */
type SyncConfig = Omit<SyncInvocation, 'targetCalendars'> & { targetCalendarId: string };

// Constants for sync tracking
const SYNC_SOURCE_EVENT_ID_PROPERTY = 'calendarWarden.sourceEventId';
const SYNC_SOURCE_CALENDAR_ID_PROPERTY = 'calendarWarden.sourceCalendarId';

export const syncSchema: ActionSchemaType = SyncInvocationSchema.transform(
  ({ targetCalendars, ...invocation }): Action =>
    (sourceEvent: EventWithCalendarId) => ({
      updatedEvent: sourceEvent,
      dirty: false,
      jobs: targetCalendars.map((targetCalendarId) => ({
        label: `${ACTION_KIND} → ${targetCalendarId}`,
        run: (caps: Capabilities) => {
          syncEventToCalendar(caps, sourceEvent, { ...invocation, targetCalendarId });
        },
      })),
    })
);

/**
 * Build context for sync template processing
 */
function buildSyncContext(event: EventWithCalendarId, config: SyncConfig): Record<string, string> {
  return {
    'event.summary': event.summary || '',
    'event.description': event.description || '',
    'event.location': event.location || '',
    'event.status': event.status || '',
    'event.transparency': event.transparency || '',
    'calendar.source.id': event.calendarId,
    'calendar.target.id': config.targetCalendarId,
  };
}

/**
 * Sync an event to a target calendar with loop prevention
 */
function syncEventToCalendar(
  caps: Capabilities,
  sourceEvent: EventWithCalendarId,
  config: SyncConfig
): void {
  // Skip source events that are already sync'd from elsewhere (loop prevention)
  if (sourceEvent.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID_PROPERTY]) {
    caps.log({
      level: LOG_LEVEL.info,
      code: 'sync_skip_loop',
      human: `Skip sync for ${sourceEvent.id}; already a sync child.`,
    });
    return;
  }

  try {
    // Search for existing sync'd event in target calendar
    const existingEvent = findExistingSyncedEvent(caps, sourceEvent, config.targetCalendarId);

    if (existingEvent) {
      // Update existing sync'd event
      updateSyncedEvent(caps, sourceEvent, existingEvent, config);
    } else {
      // Create new sync'd event
      createSyncedEvent(caps, sourceEvent, config);
    }
  } catch (error) {
    caps.log({
      level: LOG_LEVEL.error,
      code: 'sync_failed',
      human: `Failed to sync ${sourceEvent.id} → ${config.targetCalendarId}`,
      meta: { err: String(error) },
    });
  }
}

/**
 * Find existing sync'd event in target calendar
 */
function findExistingSyncedEvent(
  caps: Capabilities,
  sourceEvent: EventWithCalendarId,
  targetCalendarId: string
): EventWithCalendarId | null {
  try {
    const targetEvents = caps.calendar.upcoming(targetCalendarId);

    const existingEvent = targetEvents.find(
      (event) =>
        event.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID_PROPERTY] === sourceEvent.id
    );

    return existingEvent || null;
  } catch (error) {
    caps.log({
      level: LOG_LEVEL.warn,
      code: 'sync_lookup_failed',
      human: `Lookup failed in ${targetCalendarId}`,
      meta: { err: String(error) },
    });
    return null;
  }
}

/**
 * Update an existing sync'd event to match the source
 */
function updateSyncedEvent(
  caps: Capabilities,
  sourceEvent: EventWithCalendarId,
  existingEvent: EventWithCalendarId,
  config: SyncConfig
): void {
  const updatedEvent = buildSyncedEventFromSource(sourceEvent, config);

  // Preserve target event's ID and calendar
  updatedEvent.id = existingEvent.id;
  updatedEvent.calendarId = existingEvent.calendarId;

  if (!hasEventChanges(existingEvent, updatedEvent)) {
    caps.log({
      level: LOG_LEVEL.info,
      code: 'sync_noop',
      human: `No changes for ${existingEvent.id} in ${config.targetCalendarId}`,
    });
    return;
  }

  // P1: Add log BEFORE IO operation
  const logMessage = `synced from ${caps.calendar.nameOf(sourceEvent.calendarId)}`;
  const eventWithLog = addEventLog(updatedEvent, logMessage);

  caps.calendar.patch(eventWithLog);

  caps.log({
    level: LOG_LEVEL.info,
    code: 'sync_updated',
    human: `Updated ${existingEvent.id} in ${config.targetCalendarId}`,
  });
}

/**
 * Create a new sync'd event in the target calendar
 */
function createSyncedEvent(
  caps: Capabilities,
  sourceEvent: EventWithCalendarId,
  config: SyncConfig
): void {
  const newEvent = buildSyncedEventFromSource(sourceEvent, config);

  // P1: Add log BEFORE IO operation
  const logMessage = `synced from ${caps.calendar.nameOf(sourceEvent.calendarId)}`;
  const eventWithLog = addEventLog(newEvent, logMessage);

  caps.calendar.insert(eventWithLog, config.targetCalendarId);

  caps.log({
    level: LOG_LEVEL.info,
    code: 'sync_created',
    human: `Created event in ${config.targetCalendarId}`,
  });
}

/**
 * Build a sync'd event from source event with transformations
 */
function buildSyncedEventFromSource(
  sourceEvent: EventWithCalendarId,
  config: SyncConfig
): EventWithCalendarId {
  // Start with source event and remove source-specific fields
  const syncedEvent = {
    ...sourceEvent,
    id: undefined,
    calendarId: undefined,
    htmlLink: undefined,
    iCalUID: undefined,
  };

  // Apply field exclusions
  if (config.excludeFields) {
    config.excludeFields.forEach((field: string) => {
      (syncedEvent as Record<string, unknown>)[field] = undefined;
    });
  }

  // Apply summary transformation
  if (config.summaryTemplate && syncedEvent.summary) {
    const context = buildSyncContext(sourceEvent, config);
    syncedEvent.summary = processTemplate(config.summaryTemplate, context);
  }

  if (config.transparency) {
    syncedEvent.transparency = config.transparency;
  }

  // Apply description transformation
  if (config.descriptionTemplate) {
    const context = buildSyncContext(sourceEvent, config);
    syncedEvent.description = processTemplate(config.descriptionTemplate, context);
  }

  // Set up extended properties for sync tracking
  if (!syncedEvent.extendedProperties) {
    syncedEvent.extendedProperties = { private: {} };
  }
  if (!syncedEvent.extendedProperties.private) {
    syncedEvent.extendedProperties.private = {};
  }

  // Track source event and calendar for sync management
  syncedEvent.extendedProperties.private[SYNC_SOURCE_EVENT_ID_PROPERTY] = sourceEvent.id;
  syncedEvent.extendedProperties.private[SYNC_SOURCE_CALENDAR_ID_PROPERTY] = sourceEvent.calendarId;

  // Cast to partial first, then to EventWithCalendarId since we're creating a new event
  return syncedEvent as unknown as EventWithCalendarId;
}

/**
 * Check if an event has meaningful changes (excluding extended properties and log blocks)
 * Uses deep equality comparison to detect actual changes in field values.
 */
function hasEventChanges(oldEvent: EventWithCalendarId, newEvent: EventWithCalendarId): boolean {
  const fieldsToCompare = [
    'summary',
    'description',
    'location',
    'start',
    'end',
    'transparency',
    'status',
    'reminders',
  ];

  for (const field of fieldsToCompare) {
    const oldValue = (oldEvent as unknown as Record<string, unknown>)[field];
    const newValue = (newEvent as unknown as Record<string, unknown>)[field];

    if (!isEqual(oldValue, newValue)) {
      return true;
    }
  }

  return false;
}
