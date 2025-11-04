import type { EventWithCalendarId } from '../types';
import type { Rule } from '../types/rules';

/**
 * Template context for processing template strings.
 */
export interface TemplateContext {
  rule: Rule;
  event: EventWithCalendarId;
}

/**
 * Creates a context object for template processing.
 */
export function buildTemplateContext(
  rule: Rule,
  event: EventWithCalendarId
): Record<string, string> {
  const context: Record<string, string> = {};

  // 1. Add event properties to the context dynamically
  const eventProps = ['summary', 'description', 'location', 'status', 'transparency'];
  for (const prop of eventProps) {
    if (prop in event) {
      const value = event[prop as keyof EventWithCalendarId] || '';
      context[`event.${prop}`] = String(value);
    }
  }

  // Add formatted time properties
  context['event.startTime'] = formatEventTime(event.start);
  context['event.endTime'] = formatEventTime(event.end);
  context['event.duration'] = calculateDuration(event);

  // 2. Add rule/calendar context
  context['rule.name'] = rule.name;
  context['calendar.name'] = getCalendarName(event.calendarId);

  // 3. Add template context from actions that provide generators
  for (const action of rule.actions) {
    if (action.templateGenerators) {
      const generators = action.templateGenerators(event);
      Object.assign(context, generators);
    }
  }

  return context;
}

/**
 * Replaces placeholders in a string with values from the context.
 */
export function processTemplate(template: string, context: Record<string, string>): string {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;
  const invalidPlaceholders: string[] = [];

  const result = template.replace(regex, (match, key) => {
    if (context.hasOwnProperty(key)) {
      return context[key];
    } else {
      invalidPlaceholders.push(key);
      return match; // Keep original placeholder for error visibility
    }
  });

  // Validate that all placeholders were resolved
  if (invalidPlaceholders.length > 0) {
    throw new Error(
      `Template contains invalid placeholders: ${invalidPlaceholders.join(', ')}. ` +
        `Available placeholders: ${Object.keys(context).join(', ')}`
    );
  }

  return result.replace(/\\n/g, '\n'); // Convert escaped newlines to actual newlines
}

/**
 * Get calendar name from calendar ID.
 * Uses a simple mapping approach for common calendar types.
 */
export function getCalendarName(calendarId: string): string {
  try {
    const calendar = Calendar.CalendarList?.get?.(calendarId);
    return calendar?.summary || calendarId;
  } catch (error) {
    // Fallback to calendar ID if we can't get the name
    console.warn(`Could not get calendar name for ${calendarId}:`, error);
    return calendarId;
  }
}

/**
 * Format event time for display.
 */
export function formatEventTime(
  dateTime: GoogleAppsScript.Calendar.Schema.EventDateTime | undefined
): string {
  if (!dateTime) return '';

  if (dateTime.date) {
    // All-day event
    return new Date(dateTime.date).toLocaleDateString();
  } else if (dateTime.dateTime) {
    // Timed event
    return new Date(dateTime.dateTime).toLocaleString();
  }

  return '';
}

/**
 * Calculate duration between start and end times.
 */
export function calculateDuration(event: EventWithCalendarId): string {
  if (!event.start || !event.end) return '';

  const startTime = event.start.dateTime || event.start.date;
  const endTime = event.end.dateTime || event.end.date;

  if (!startTime || !endTime) return '';

  const start = new Date(startTime);
  const end = new Date(endTime);
  const durationMs = end.getTime() - start.getTime();

  if (event.start.date && event.end.date) {
    // All-day event duration in days
    const days = Math.ceil(durationMs / (1000 * 60 * 60 * 24));
    return `${days} day${days !== 1 ? 's' : ''}`;
  } else {
    // Timed event duration in hours/minutes
    const hours = Math.floor(durationMs / (1000 * 60 * 60));
    const minutes = Math.floor((durationMs % (1000 * 60 * 60)) / (1000 * 60));

    if (hours > 0) {
      return `${hours}h ${minutes}m`;
    } else {
      return `${minutes}m`;
    }
  }
}

// Template key definitions with their implementations
const TEMPLATE_KEY_IMPLEMENTATIONS = {
  // Event properties
  'event.summary': (context: TemplateContext) => context.event.summary || '',
  'event.description': (context: TemplateContext) => context.event.description || '',
  'event.location': (context: TemplateContext) => context.event.location || '',
  'event.status': (context: TemplateContext) => context.event.status || '',
  'event.transparency': (context: TemplateContext) => context.event.transparency || '',
  'event.startTime': (context: TemplateContext) => formatEventTime(context.event.start),
  'event.endTime': (context: TemplateContext) => formatEventTime(context.event.end),
  'event.duration': (context: TemplateContext) => calculateDuration(context.event),

  // Rule and calendar context
  'rule.name': (context: TemplateContext) => context.rule.name,
  'calendar.name': (context: TemplateContext) => getCalendarName(context.event.calendarId),

  // Action-specific keys (generated dynamically)
  // These will be added by actions that provide templateGenerators
} as const;

/**
 * Gets available template keys for a specific rule context.
 */
export function getAvailableTemplateKeys(rule: Rule): string[] {
  const baseKeys = Object.keys(TEMPLATE_KEY_IMPLEMENTATIONS);

  // Add template keys from actions that provide generators
  const actionTemplateKeys: string[] = [];
  for (const action of rule.actions) {
    if (action.templateGenerators) {
      // Use a minimal event object just to get the template keys structure
      const dummyEvent = {
        id: '',
        calendarId: '',
        summary: '',
      } as EventWithCalendarId;
      const generators = action.templateGenerators(dummyEvent);
      actionTemplateKeys.push(...Object.keys(generators));
    }
  }

  return [...baseKeys, ...actionTemplateKeys];
}
