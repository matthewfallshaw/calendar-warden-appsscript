export interface Request {
  queryString: string;
  // parameter: {[key: string]: string; },
  parameter: RequestParameters;
  contextPath: string;
  contentLength: number;
}

export interface RequestParameters {
  calendarId: string;
  eventId: string;
  action: string;
}

export interface ResponseTemplate extends GoogleAppsScript.HTML.HtmlTemplate {
  status: string;
  message: string;
  detail: string;
}

// Forward declare EventWithCalendarId to avoid circular dependency
interface EventWithCalendarId extends GoogleAppsScript.Calendar.Schema.Event {
  calendarId: string;
  id: string;
}

export interface Report {
  event: EventWithCalendarId;
  message: string;
}

// TODO: This avoids implicit any warnings when working with PropertiesService, but ugly much?
export interface Properties {
  [key: string]: string;
}
