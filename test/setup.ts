// Mock Google Apps Script globals for testing
// @types/google-apps-script provides the type definitions
import { vi } from 'vitest';

// Declare globals that exist in Google Apps Script runtime
/* TODO: Isn't **all of this** already done by the @types/google-apps-script package? Why are we
doing this work?
*/
declare global {
  var Logger: GoogleAppsScript.Base.Logger;
  var PropertiesService: GoogleAppsScript.Properties.PropertiesService;
  var CalendarApp: GoogleAppsScript.Calendar.CalendarApp;
  var Calendar: GoogleAppsScript.Calendar.Calendar;
  var GmailApp: GoogleAppsScript.Gmail.GmailApp;
  var UrlFetchApp: GoogleAppsScript.URL_Fetch.UrlFetchApp;
  var HtmlService: GoogleAppsScript.HTML.HtmlService;
  var Utilities: GoogleAppsScript.Utilities.Utilities;
  var Session: GoogleAppsScript.Base.Session;
  var ScriptApp: GoogleAppsScript.Script.ScriptApp;
  var Gmail: GoogleAppsScript.Gmail;
}

// Mock implementations for testing
global.Logger = {
  log: vi.fn(),
} as GoogleAppsScript.Base.Logger;

global.console = {
  ...console,
  error: vi.fn(),
  log: vi.fn(),
  warn: vi.fn(),
};

global.PropertiesService = {
  getScriptProperties: () =>
    ({
      getProperty: vi.fn(),
      getProperties: vi.fn(),
      setProperty: vi.fn(),
      setProperties: vi.fn(),
      deleteProperty: vi.fn(),
    }) as GoogleAppsScript.Properties.Properties,
} as GoogleAppsScript.Properties.PropertiesService;

// Mock Calendar API (Advanced Calendar Service)
global.Calendar = {
  Events: {
    get: vi.fn(),
    list: vi.fn(),
    patch: vi.fn(),
    insert: vi.fn(),
  } as GoogleAppsScript.Calendar.Collection.EventsCollection,
  CalendarList: {
    get: vi.fn(),
  } as GoogleAppsScript.Calendar.Collection.CalendarListCollection,
} as GoogleAppsScript.Calendar.Calendar;

global.Session = {
  getActiveUser: () =>
    ({
      getEmail: vi.fn().mockReturnValue('test@example.com'),
    }) as GoogleAppsScript.Base.User,
} as GoogleAppsScript.Base.Session;

global.ScriptApp = {
  getScriptId: () => 'SCRIPT_ID',
} as unknown as GoogleAppsScript.Script.ScriptApp;
