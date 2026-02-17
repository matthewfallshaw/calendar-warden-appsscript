/**
 * Minimal template processing for notify actions
 */
export function processTemplate(template: string, context: Record<string, string>): string {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;

  const result = template.replace(regex, (match, key) => {
    return context.hasOwnProperty(key) ? context[key] : match;
  });

  // Convert escaped newlines to actual newlines
  return result.replace(/\\n/g, '\n');
}

/**
 * Get calendar name from calendar ID
 */
export function getCalendarName(calendarId: string): string {
  // For now, just return the calendar ID
  // In the future, this could lookup actual calendar names
  return calendarId;
}
