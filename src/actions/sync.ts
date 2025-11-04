import { z } from 'zod';
import { patchCalendarEvent, upcomingEvents } from '../calendar/events';
import type { EventWithCalendarId } from '../types';
import { getCalendarName, processTemplate } from '../utils/templates';
import type { Action, ActionSchemaType } from './Action';
import { addEventLog } from './utils';

const ACTION_TYPE = 'sync' as const;

// Type for sync configuration after Zod parsing
type SyncConfig = {
  type: 'sync';
  targetCalendarId: string;
  excludeFields?: string[];
  summaryTransform?: string;
  descriptionTransform?: string;
  eventLogTemplate?: string;
};

// Constants for sync tracking
const SYNC_SOURCE_EVENT_ID_PROPERTY = 'calendarWarden.sourceEventId';
const SYNC_SOURCE_CALENDAR_ID_PROPERTY = 'calendarWarden.sourceCalendarId';

export const syncSchema: ActionSchemaType = z
  .object({
    type: z.literal(ACTION_TYPE),
    targetCalendarId: z.string().min(1, 'Target calendar ID is required'),
    excludeFields: z.array(z.string()).optional(),
    summaryTransform: z.string().optional(),
    descriptionTransform: z.string().optional(),
    eventLogTemplate: z.string().optional(),
  })
  .transform(
    (invocation): Action => ({
      type: ACTION_TYPE,
      transform: (event: EventWithCalendarId) => event, // Sync doesn't modify source event
      sideEffect: (event: EventWithCalendarId) => {
        /* TODO: Consider events with guests (or events for which I am a guest). Guests should not
           be sync'd, but the guest list should be added to the sync'd event description as an
           extension of the log block.
        */
        syncEventToCalendar(event, invocation);
      },
      eventLogTemplate: (event: EventWithCalendarId) => {
        if (invocation.eventLogTemplate) {
          const context = buildSyncContext(event, invocation);
          return processTemplate(invocation.eventLogTemplate, context);
        }
        return `synced to ${getCalendarName(invocation.targetCalendarId)}`;
      },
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
    'calendar.source.name': getCalendarName(event.calendarId),
    'calendar.target.name': getCalendarName(config.targetCalendarId),
    'calendar.target.id': config.targetCalendarId,
  };
}

/**
 * Sync an event to a target calendar with loop prevention
 */
function syncEventToCalendar(sourceEvent: EventWithCalendarId, config: SyncConfig): void {
  // Skip source events that are already sync'd from elsewhere (loop prevention)
  if (sourceEvent.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID_PROPERTY]) {
    console.log(`Skipping sync of event ${sourceEvent.id} - already synced from another calendar`);
    return;
  }

  try {
    // Search for existing sync'd event in target calendar
    const existingEvent = findExistingSyncedEvent(sourceEvent, config.targetCalendarId);

    if (existingEvent) {
      // Update existing sync'd event
      updateSyncedEvent(sourceEvent, existingEvent, config);
    } else {
      // Create new sync'd event
      createSyncedEvent(sourceEvent, config);
    }
  } catch (error) {
    console.error(`Failed to sync event ${sourceEvent.id} to ${config.targetCalendarId}:`, error);
    // Don't throw here to prevent breaking the entire rule processing
  }
}

/**
 * Find existing sync'd event in target calendar
 */
function findExistingSyncedEvent(
  sourceEvent: EventWithCalendarId,
  targetCalendarId: string
): EventWithCalendarId | null {
  try {
    // Get all events from target calendar
    const targetEvents = upcomingEvents(targetCalendarId);

    // Find event with matching source event ID
    const existingEvent = targetEvents.find(
      (event) =>
        event.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID_PROPERTY] === sourceEvent.id
    );

    return existingEvent || null;
  } catch (error) {
    console.warn(`Could not search for existing sync'd event in ${targetCalendarId}:`, error);
    return null;
  }
}

/**
 * Update an existing sync'd event to match the source
 */
function updateSyncedEvent(
  sourceEvent: EventWithCalendarId,
  existingEvent: EventWithCalendarId,
  config: SyncConfig
): void {
  // Build updated event from source
  const updatedEvent = buildSyncedEventFromSource(sourceEvent, config);

  // Preserve target event's ID and calendar
  updatedEvent.id = existingEvent.id;
  updatedEvent.calendarId = existingEvent.calendarId;

  // Update the event if there are changes
  const hasChanges = hasEventChanges(existingEvent, updatedEvent);
  if (hasChanges) {
    const patchedEvent = patchCalendarEvent(updatedEvent);

    // Add sync log to the patched event
    const logMessage = `synced from ${getCalendarName(sourceEvent.calendarId)}`;
    addEventLog(patchedEvent, logMessage);

    console.log(`Updated sync'd event ${existingEvent.id} in ${config.targetCalendarId}`);
  }
}

/**
 * Create a new sync'd event in the target calendar
 */
function createSyncedEvent(sourceEvent: EventWithCalendarId, config: SyncConfig): void {
  // Build new event from source
  const newEvent = buildSyncedEventFromSource(sourceEvent, config);

  try {
    // Create the event in target calendar
    const createdEvent = Calendar.Events?.insert(newEvent, config.targetCalendarId);
    if (createdEvent && createdEvent.id) {
      const eventWithCalendarId: EventWithCalendarId = {
        ...createdEvent,
        calendarId: config.targetCalendarId,
        id: createdEvent.id,
      };

      // Add sync log to the created event
      const logMessage = `synced from ${getCalendarName(sourceEvent.calendarId)}`;
      addEventLog(eventWithCalendarId, logMessage);

      console.log(`Created sync'd event ${createdEvent.id} in ${config.targetCalendarId}`);
    }
  } catch (error) {
    console.error(`Failed to create sync'd event in ${config.targetCalendarId}:`, error);
  }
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
  if (config.summaryTransform && syncedEvent.summary) {
    const context = buildSyncContext(sourceEvent, config);
    syncedEvent.summary = processTemplate(config.summaryTransform, context);
  }

  // Apply description transformation
  if (config.descriptionTransform) {
    const context = buildSyncContext(sourceEvent, config);
    syncedEvent.description = processTemplate(config.descriptionTransform, context);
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
 */
function hasEventChanges(oldEvent: EventWithCalendarId, newEvent: EventWithCalendarId): boolean {
  // Compare key event fields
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

    /* TODO:
    Search the codebase for all instances of JSON.stringify. Really seems to me that we want a
    deterministicStringify() function that we can use instead, that properly deep-sorts the object
    before stringifying it.
    (Not all instances of JSON.stringify are bad; In this particular instance I think you want
    Lodash isEqual. (I humbly recommend wrapping both whatever implementation of
    deterministicStringify you choose, and Lodash isEqual in helper functions).)
    */
    if (JSON.stringify(oldValue) !== JSON.stringify(newValue)) {
      return true;
    }
  }

  return false;
}
