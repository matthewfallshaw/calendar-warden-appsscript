export interface EventWithCalendarId extends GoogleAppsScript.Calendar.Schema.Event {
  calendarId: string;
  id: string; // @types say this is optional; nuh-ah!
  /* NOTE:
     Why are the following properties not auto pulled from GAS.C.S.Event?
  */
  // description?: string;
  // htmlLink?: string;
  // reminders?: GoogleAppsScript.Calendar.Schema.EventReminders;
  // start?: GoogleAppsScript.Calendar.Schema.EventDateTime;
  // summary?: string;
  // transparency?: string;
  /* other properties, for reference:
     anyoneCanAddSelf?: boolean | undefined;
     attachments?: Calendar.Schema.EventAttachment[] | undefined;
     attendees?: Calendar.Schema.EventAttendee[] | undefined;
     attendeesOmitted?: boolean | undefined;
     colorId?: string | undefined;
     conferenceData?: Calendar.Schema.ConferenceData | undefined;
     created?: string | undefined;
     creator?: Calendar.Schema.EventCreator | undefined;
     end?: Calendar.Schema.EventDateTime | undefined;
     endTimeUnspecified?: boolean | undefined;
     etag?: string | undefined;
     eventType?: "default" | "outOfOffice" | "focusTime" | "workingLocation";
     extendedProperties?: Calendar.Schema.EventExtendedProperties | undefined;
     gadget?: Calendar.Schema.EventGadget | undefined;
     guestsCanInviteOthers?: boolean | undefined;
     guestsCanModify?: boolean | undefined;
     guestsCanSeeOtherGuests?: boolean | undefined;
     hangoutLink?: string | undefined;
     iCalUID?: string | undefined;
     kind?: string | undefined;
     location?: string | undefined;
     locked?: boolean | undefined;
     organizer?: Calendar.Schema.EventOrganizer | undefined;
     originalStartTime?: Calendar.Schema.EventDateTime | undefined;
     privateCopy?: boolean | undefined;
     recurrence?: string[] | undefined;
     recurringEventId?: string | undefined;
     sequence?: number | undefined;
     source?: Calendar.Schema.EventSource | undefined;
     status?: string | undefined;
     updated?: string | undefined;
     visibility?: string | undefined;
     workingLocationProperties?: Calendar.Schema.EventWorkingLocationProperties | undefined;
  */
}
