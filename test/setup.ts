// Mock Google Apps Script globals
import { vi } from 'vitest';

// Mock the Logger
global.Logger = {
  log: vi.fn(),
};

// Mock console methods
global.console = {
  ...console,
  error: vi.fn(),
  log: vi.fn(),
  warn: vi.fn(),
};

// Mock PropertiesService
global.PropertiesService = {
  getScriptProperties: () => ({
    getProperty: vi.fn(),
    getProperties: vi.fn(),
    setProperty: vi.fn(),
    setProperties: vi.fn(),
    deleteProperty: vi.fn(),
  }),
};

// Mock CalendarApp
global.CalendarApp = {
  getCalendarById: vi.fn(),
  getDefaultCalendar: vi.fn(),
};

// Mock GmailApp
global.GmailApp = {
  search: vi.fn(),
  getInboxThreads: vi.fn(),
  sendEmail: vi.fn(),
};

// Mock UrlFetchApp
global.UrlFetchApp = {
  fetch: vi.fn(),
};

// Mock HtmlService
global.HtmlService = {
  createTemplateFromFile: vi.fn(),
  createHtmlOutput: vi.fn(),
  XFrameOptionsMode: {
    ALLOWALL: 'ALLOWALL',
    SAMEORIGIN: 'SAMEORIGIN',
  },
};

// Mock Utilities
global.Utilities = {
  newBlob: vi.fn(),
  base64Encode: vi.fn(),
  base64Decode: vi.fn(),
  computeDigest: vi.fn(),
  formatDate: vi.fn(),
  formatString: vi.fn(),
  getUuid: vi.fn(),
  jsonParse: vi.fn(),
  jsonStringify: vi.fn(),
  sleep: vi.fn(),
};

// Add any other commonly used GAS services as needed