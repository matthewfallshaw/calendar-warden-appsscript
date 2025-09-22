export interface EventWithCalendarId extends GoogleAppsScript.Calendar.Schema.Event {
  calendarId: string;
  id: string; // @types say this is optional; nuh-ah!
  // TODO: why are the following properties not auto pulled from GAS.C.S.Event?
  description?: string;
  htmlLink?: string;
  reminders?: GoogleAppsScript.Calendar.Schema.EventReminders;
  start?: GoogleAppsScript.Calendar.Schema.EventDateTime;
  summary?: string;
  transparency?: string;
}

import { TransparencyAction } from './rules';

export type Action = TransparencyAction;
