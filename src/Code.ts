const MAX_EVENTS_TO_FETCH = 50;
const NAG_INTERVAL_MS = 24 * 60 * 60 * 1000; // 24 hours in milliseconds
const NAG_CLEANUP_INTERVAL_MS = 2 * NAG_INTERVAL_MS; // 48 hours in milliseconds
const ACTION_MAKE_FREE: Action = 'makefree';
const ACTION_MAKE_BUSY: Action = 'makebusy';
const CALENDAR_RULES_PROPERTY = 'rules'; // Script Property
const NAG_PROPERTY_PREFIX = 'NAG_:';
const RULE_NAG_PREFIX = NAG_PROPERTY_PREFIX + 'RULE_';
const EVENT_NAG_PREFIX = NAG_PROPERTY_PREFIX + 'EVENT_';
const TAG_MAKE_FREE = 'free-calendar-event';
const TAG_MAKE_BUSY = 'busy-calendar-event';
const TAG_MADE_FREE = 'calendar-event-made-free';
const TAG_MADE_BUSY = 'calendar-event-made-busy';

function handleError<T extends Error>(
  e: unknown,
  errorType: new (...args: readonly unknown[]) => T,
  handler: (error: T) => void
): void {
  if (e instanceof errorType) {
    handler(e);
  } else if (e instanceof Error) {
    console.error('An error occurred, but not of the expected type:', e.message);
  } else {
    console.error('An unknown error occurred:', e);
  }
}

type Result<T, E> = { ok: true; value: T } | { ok: false; error: E };

interface Request {
  queryString: string;
  // parameter: {[key: string]: string; },
  parameter: RequestParameters;
  contextPath: string;
  contentLength: number;
}
interface RequestParameters {
  calendarId: string;
  eventId: string;
  action: string;
}
interface ResponseTemplate extends GoogleAppsScript.HTML.HtmlTemplate {
  status: string;
  message: string;
  detail: string;
}

interface Report {
  event: EventWithCalendarId;
  message: string;
}

// TODO: This avoids implicit any warnings when working with PropertiesService, but ugly much?
interface Properties {
  [key: string]: string;
}

interface EventWithCalendarId extends GoogleAppsScript.Calendar.Schema.Event {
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

interface RawMatcher {
  calendarId: string;
  summaryRegex: string;
  descriptionRegex: string;
}

interface Matcher {
  calendarId: string;
  summaryRegex: RegExp | undefined;
  descriptionRegex: RegExp | undefined;
}

function parseMatcher(raw: RawMatcher): Result<Matcher, Error> {
  try {
    return {
      ok: true,
      value: {
        calendarId: raw.calendarId,
        summaryRegex: new RegExp(raw.summaryRegex),
        descriptionRegex: new RegExp(raw.descriptionRegex),
      },
    };
  } catch (e) {
    return {
      ok: false,
      error: new Error(`Invalid regex in matcher: ${e instanceof Error ? e.message : String(e)}`),
    };
  }
}

interface Actions {
  removeAlerts?: boolean;
  transparency?: 'makeFree' | 'makeBusy';
}

function parseActions(actions: any): Result<Actions, Error> {
  if (typeof actions !== 'object' || actions === null) {
    return { ok: false, error: new Error('Actions must be an object') };
  }

  if ('removeAlerts' in actions && typeof actions.removeAlerts !== 'boolean') {
    return { ok: false, error: new Error('removeAlerts must be a boolean') };
  }

  if ('transparency' in actions && !['makeFree', 'makeBusy'].includes(actions.transparency)) {
    return { ok: false, error: new Error('transparency must be either "makeFree" or "makeBusy"') };
  }

  return { ok: true, value: actions as Actions };
}

interface RawRule {
  matcher: RawMatcher;
  actions: Actions;
}

type ParsedRules = {
  validRules: Rule[];
  invalidRules: { rule: RawRule; error: Error }[];
};

interface Rule {
  matcher: Matcher;
  actions: Actions;
}

function parseRule(raw: RawRule): Result<Rule, Error> {
  const matcherResult = parseMatcher(raw.matcher);
  if (!matcherResult.ok) {
    return matcherResult;
  }

  const actionsResult = parseActions(raw.actions);
  if (!actionsResult.ok) {
    return actionsResult;
  }

  return { ok: true, value: { matcher: matcherResult.value, actions: actionsResult.value } };
}

function generateRuleUid(rule: RawRule): string {
  const str = JSON.stringify({
    c: rule.matcher.calendarId,
    s: rule.matcher.summaryRegex,
    d: rule.matcher.descriptionRegex,
    r: rule.actions.removeAlerts,
    t: rule.actions.transparency,
  });
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5,
    str,
    Utilities.Charset.UTF_8
  );
  return bytes.map((b) => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

const workaroundAssign = (function (has) {
  function copy(target: any, source: any): any {
    for (const key in source) {
      if (has.call(source, key)) {
        target[key] = source[key];
      }
    }
  }
  function assign(target: any, ...source: any): any {
    for (const argument of source) {
      copy(target, argument);
    }
    return target;
  }
  return assign;
})({}.hasOwnProperty);

class EventWithCalendarId implements EventWithCalendarId {
  // TODO: is there an elegant way to avoid the duplication with the interface?
  public calendarId: string;
  public id: string;
  public description?: string;
  public htmlLink?: string;
  public reminders?: GoogleAppsScript.Calendar.Schema.EventReminders;
  public start?: GoogleAppsScript.Calendar.Schema.EventDateTime;
  public summary?: string;
  public transparency?: string;

  public constructor(calendarId: string, event: GoogleAppsScript.Calendar.Schema.Event) {
    workaroundAssign(this, event); // typescript happily emits Object.assign, which fails on GAS
    this.calendarId = calendarId;
    // TODO: make an `assert_type` wrapper for this pattern
    if (typeof event.id === 'string') {
      // TODO: already assigned by workaroundAssign, but this to cause typescript
      // to see an assignment
      this.id = event.id;
    } else {
      throw new Error('Error: Event has no id. ' + JSON.stringify(event));
    }
  }
}

type Action = 'makefree' | 'makebusy';

function validParams(params: RequestParameters): boolean {
  return (params.calendarId && params.eventId && params.action && true) || false;
}

function getRulesFromProperties(): Result<ParsedRules, Error> {
  const rulesJson = PropertiesService.getScriptProperties().getProperty(CALENDAR_RULES_PROPERTY);
  if (!rulesJson) return { ok: true, value: { validRules: [], invalidRules: [] } };

  try {
    const rawRules: RawRule[] = JSON.parse(rulesJson);
    if (!Array.isArray(rawRules)) {
      return { ok: false, error: new Error('Rules must be an array') };
    }

    const parsedRules = rawRules.reduce(
      (acc: ParsedRules, rawRule) => {
        const result = parseRule(rawRule);
        if (result.ok) {
          acc.validRules.push(result.value);
        } else {
          acc.invalidRules.push({ rule: rawRule, error: result.error });
        }
        return acc;
      },
      { validRules: [], invalidRules: [] }
    );

    return { ok: true, value: parsedRules };
  } catch (e) {
    return { ok: false, error: e instanceof Error ? e : new Error(String(e)) };
  }
}

function eventMatchesRule(event: EventWithCalendarId, matcher: Matcher): boolean {
  const calendarWildcardOrMatches =
    matcher.calendarId === '*' || event.calendarId === matcher.calendarId;
  const summaryUndefOrMatches =
    matcher.summaryRegex === undefined ||
    (event.summary !== undefined && matcher.summaryRegex.test(event.summary));
  const descriptionUndefOrMatches =
    matcher.descriptionRegex === undefined ||
    (event.description !== undefined && matcher.descriptionRegex.test(event.description));

  return calendarWildcardOrMatches && summaryUndefOrMatches && descriptionUndefOrMatches;
}

function applyActions(event: EventWithCalendarId, actions: Actions): EventWithCalendarId {
  if (actions.removeAlerts) {
    event = removeAlerts([event])[0];
    Logger.log(`event: ${event.id} alerts removed by rule`);
  }
  if (actions.transparency === 'makeFree') {
    Logger.log(`event: ${event.id} rule applying makeFree action`);
    event = makeEventBeFree(event).event;
  } else if (actions.transparency === 'makeBusy') {
    Logger.log(`event: ${event.id} rule applying makeBusy action`);
    event = makeEventBeBusy(event).event;
  }
  return event;
}

function jsonOut(json: object): string {
  return JSON.stringify(json, null, 2);
}

function googleCalendarFavicon(): string {
  const baseUrl = 'https://calendar.google.com/googlecalendar/images/favicon_v2014_';
  return baseUrl + new Date().getDate() + '.ico';
}

function standardTemplate(): GoogleAppsScript.HTML.HtmlTemplate {
  const template = HtmlService.createTemplateFromFile('Index');
  return template;
}

function responseStandard(
  template: GoogleAppsScript.HTML.HtmlTemplate
): GoogleAppsScript.HTML.HtmlOutput {
  const output = template.evaluate();
  output.setTitle('Calendar Warden');
  output.addMetaTag('viewport', 'width=device-width, initial-scale=1');
  output.setFaviconUrl(googleCalendarFavicon());
  return output;
}

function responseInvalidParams(request: Request): GoogleAppsScript.HTML.HtmlOutput {
  let message = '<p>Missing parameters:</p>\n<ol>\n';
  if (!request.parameter.calendarId) {
    message += '<li>Missing calendarId.</li>\n';
  }
  if (!request.parameter.eventId) {
    message += '<li>Missing eventId.</li>\n';
  }
  if (!request.parameter.action) {
    message += '<li>Missing action.</li>\n';
  }
  message += '</ol>';
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'error';
  template.message = message;
  template.detail = jsonOut(request);
  return responseStandard(template);
}

function responseEventNotFound(request: Request): GoogleAppsScript.HTML.HtmlOutput {
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'error';
  template.message = '<p>Event not found.</p>\n';
  template.detail = jsonOut(request);
  return responseStandard(template);
}

function responseError(
  request: Request,
  event: EventWithCalendarId,
  err: unknown
): GoogleAppsScript.HTML.HtmlOutput {
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'error';
  if (err instanceof Error) {
    template.message = '<p>' + err + '</p>\n';
  } else {
    template.message = '<p>Unknown error occurred.</p><code>' + JSON.stringify(err) + '</code>\n';
  }
  template.detail = jsonOut({ request, event, error: err });
  return responseStandard(template);
}

function responseSuccess(report: Report): GoogleAppsScript.HTML.HtmlOutput {
  const event = report.event;
  const message =
    '<p><a target="_parent" href="' + event.htmlLink + '">Event</a> ' + report.message + '.</p>\n';
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'success';
  template.message = message;
  template.detail = jsonOut(event);
  return responseStandard(template);
}

function withCalendarId(
  calendarId: string,
  event: GoogleAppsScript.Calendar.Schema.Event | undefined
): EventWithCalendarId {
  if (event) {
    return new EventWithCalendarId(calendarId, event);
  } else {
    throw new Error('Error: Missing Event!');
  }
}

function withCalendarIds(
  calendarId: string,
  events: GoogleAppsScript.Calendar.Schema.Event[]
): EventWithCalendarId[] {
  return events.map((event) => new EventWithCalendarId(calendarId, event));
}

function getCalendarEvent(calendarId: string, eventId: string): EventWithCalendarId | null {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  let gEvent: GoogleAppsScript.Calendar.Schema.Event | null = null;
  try {
    gEvent = es.get(calendarId, eventId);
  } catch (e: unknown) {
    if (e instanceof Error) {
      console.log(e);
    } else {
      console.log('Unknown error occurred');
    }
  }
  if (gEvent && typeof gEvent.id === 'string') {
    return withCalendarId(calendarId, gEvent);
  } else if (gEvent === undefined) {
    return null; // Can't find event from email - probably already processed
  } else {
    throw new Error('Error: Event with no id!' + JSON.stringify(gEvent));
  }
}

function listCalendarEvents(calendarId: string): EventWithCalendarId[] {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  const gEvents = es.list(calendarId, {
    maxResults: MAX_EVENTS_TO_FETCH,
    orderBy: 'startTime',
    singleEvents: true,
    timeMin: new Date().toISOString(),
  });
  if (gEvents.items) {
    return withCalendarIds(calendarId, gEvents.items);
  } else {
    return [];
  }
}

function patchCalendarEvent(event: EventWithCalendarId): EventWithCalendarId {
  const es = Calendar.Events as GoogleAppsScript.Calendar.Collection.EventsCollection;
  const result = withCalendarId(
    event.calendarId,
    es.patch(event, event.calendarId, event.id as string)
  );
  Logger.log(`event: ${event.id} patched (transparency: ${event.transparency})`);
  return result;
}

/**
 * Change state of event.
 *
 * @param {Action} action
 * @param {EventWithCalendarId} event
 * @returns {Report}
 */
function makeEventBe(action: Action, event: EventWithCalendarId): Report {
  let report: Report;
  switch (action) {
    case ACTION_MAKE_FREE:
      report = makeEventBeFree(event);
      break;
    case ACTION_MAKE_BUSY:
      report = makeEventBeBusy(event);
      break;
    default:
      throw new Error(
        'Unrecognised action `' +
          action +
          '`; I know how to `' +
          ACTION_MAKE_FREE +
          '` and `' +
          ACTION_MAKE_BUSY +
          '`. ' +
          `"${action}"` +
          ' | ' +
          event
      );
  }

  return report;
}

function makeEventBeFree(event: EventWithCalendarId): Report {
  let message: string;
  let dirty = false;

  if (event.transparency === 'transparent') {
    message = 'already <em>free</em>';
  } else {
    dirty = true;
    event.transparency = 'transparent';
    message = 'made <em>free</em>';
    Logger.log(`event: ${event.id} made free`);
  }
  if (event.description) {
    if (event.description.match(/\[busy\]/)) {
      dirty = true;
      event.description = event.description.replace(/\n?\[busy\]/, '');
      message = message + ' (<code>[busy]</code> removed from description)';
      Logger.log(`event: ${event.id} [busy] tag removed from description`);
    }
  }

  const patchedEvent: EventWithCalendarId = dirty ? patchCalendarEvent(event) : event;

  const report: Report = { event: patchedEvent, message };

  return report;
}

function makeEventBeBusy(event: EventWithCalendarId): Report {
  let message: string;
  let dirty = false;

  if (event.transparency === 'opaque') {
    message = 'already <em>busy</em>';
  } else {
    dirty = true;
    event.transparency = 'opaque';
    message = 'made <em>busy</em>';
    Logger.log(`event: ${event.id} made busy`);
  }
  if (event.description && event.description.match(/\[busy\]/)) {
    message += ' (<code>[busy]</code> already present in description)';
  } else {
    dirty = true;
    event.description = event.description ? event.description + '\n[busy]' : '[busy]';
    Logger.log(`event: ${event.id} [busy] tag added to description`);
  }

  const patchedEvent: EventWithCalendarId = dirty ? patchCalendarEvent(event) : event;
  const report: Report = { event: patchedEvent, message };

  return report;
}

/**
 * Web App server. Handle GET requests (from links in generated emails).
 *
 * @param {Request} request
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */

function doGet(request: Request): GoogleAppsScript.HTML.HtmlOutput {
  // Should really be a POST, but that's hard to do from an email
  const params: RequestParameters = request.parameter;

  if (!validParams(params)) {
    return responseInvalidParams(request);
  }

  const event = getCalendarEvent(params.calendarId, params.eventId);
  if (!event) {
    return responseEventNotFound(request);
  }

  try {
    Logger.log(`doGet: processing ${params.action} for event ${params.eventId}`);
    const report = makeEventBe(params.action as Action, event);
    return responseSuccess(report);
  } catch (err: unknown) {
    return responseError(request, event, err);
  }
}

/**
 * The next 50 upcoming events in a calendar.
 *
 * @param {string} calendarId
 * @returns {EventWithCalendarId[]}
 */
function upcomingEvents(calendarId: string): EventWithCalendarId[] {
  return listCalendarEvents(calendarId);
}

function eventsEmailSubject(events: EventWithCalendarId[]): string {
  const subject = events
    .map((event) => {
      const summary = event.summary?.match(/^.{0,25}\w{0,15}/)?.[0] || 'Unnamed event';
      if ((event.summary && event.summary.length) || 0 > summary.length) {
        return summary + '…';
      } else {
        return summary;
      }
    })
    .join(' | ');
  return subject;
}

function eventsEmailBody(introText: string, events: EventWithCalendarId[]): string {
  return (
    introText +
    '\n\n<ul>\n' +
    events.reduce((acc, event) => {
      return acc + '  <li>' + eventSummary(event) + '</li>\n';
    }, '') +
    '</ul>'
  );
}

function eventsEmailThreadId(events: EventWithCalendarId[]): string {
  return (
    md5(
      events.reduce(
        (acc: string, e: EventWithCalendarId, ii: number): string =>
          ii === 0 ? e.id : acc + '|' + e.id,
        ''
      )
    ) +
    '@' +
    Session.getActiveUser().getEmail().replace(/@.*/, '')
  );
}

/**
 * Email a list of events, unless that list is empty.
 *
 * @param {string} introText
 * @param {EventWithCalendarId[]} events
 * @returns {EventWithCalendarId[]}
 */
function sendEmailListingEvents(
  introText: string,
  events: EventWithCalendarId[]
): EventWithCalendarId[] {
  const body = eventsEmailBody(introText, events);
  const subject = eventsEmailSubject(events);
  const threadId = eventsEmailThreadId(events);
  const emailAddress = Session.getActiveUser().getEmail();
  sendEmail(body, {
    'Content-Type': 'text/html; charset=UTF-8',
    From: emailAddress,
    'In-Reply-To': '<' + threadId + '>',
    Subject: 'CalendarWarden: ' + subject,
    To: emailAddress,
  });
  return events;
}

/**
 * Remove alerts from events.
 *
 * @param {EventWithCalendarId[]} events
 * @returns {EventWithCalendarId[]}
 */
function removeAlerts(events: EventWithCalendarId[]): EventWithCalendarId[] {
  return events.map((event) => {
    if (event.reminders) {
      event.reminders.useDefault = false;
      delete event.reminders;
    } else {
      event.reminders = { useDefault: false };
    }
    const patchedEvent = patchCalendarEvent(event);
    return patchedEvent;
  });
}

function is_auto_processible_event(event: EventWithCalendarId): boolean {
  return !!(
    event.description &&
    event.description.match(/^This event was created by Reclaim/) &&
    !event.description.match(/matt|fallabria/i)
  );
}

/**
 * checkAndFixCalendar
 *
 * @param {string} calendarId
 * @returns {EventWithCalendarId[]}
 */
function checkAndFixCalendar(calendarId: string): EventWithCalendarId[] {
  Logger.log(`checkAndFixCalendar: processing calendar ${calendarId}`);
  const rulesResult = getRulesFromProperties();
  if (!rulesResult.ok) {
    console.error('Failed to parse rules:', rulesResult.error);
    return [];
  }

  const { validRules, invalidRules } = rulesResult.value;

  // Process events with valid rules
  const events = upcomingEvents(calendarId);
  const processedEvents = events.map((event) =>
    validRules.reduce((acc, rule) => {
      if (eventMatchesRule(acc, rule.matcher)) {
        Logger.log(`event: ${acc.id} matched rule for calendar ${rule.matcher.calendarId}`);
        return applyActions(acc, rule.actions);
      }
      return acc;
    }, event)
  );

  // Check for issues that need nagging (both rule errors and non-compliant events)
  let nonCompliantEvents: EventWithCalendarId[] = [];
  if (calendarId === getProperty('defaultCalendar')) {
    nonCompliantEvents = processedEvents.filter((event) => {
      const markedFree: boolean = event.transparency === 'transparent';
      const taggedBusy = !(!event.description || !event.description.match(/\[busy\]/));
      return !markedFree && !taggedBusy;
    });
  }

  // Use unified nag processing for both rule errors and event issues
  const allIssuesAnalysis = analyzeAllNagStatus(invalidRules, nonCompliantEvents);

  // Log detailed summary
  const ruleIssuesCount = allIssuesAnalysis.issuesToNag.filter(
    (issue) => issue.type === 'rule'
  ).length;
  const eventIssuesCount = allIssuesAnalysis.issuesToNag.filter(
    (issue) => issue.type === 'event'
  ).length;
  const ruleSkippedCount = allIssuesAnalysis.issuesSkipped.filter(
    (issue) => issue.type === 'rule'
  ).length;
  const eventSkippedCount = allIssuesAnalysis.issuesSkipped.filter(
    (issue) => issue.type === 'event'
  ).length;

  Logger.log(
    `checkAndFixCalendar: processed ${processedEvents.length} events, ` +
      `${nonCompliantEvents.length} non-compliant`
  );

  if (allIssuesAnalysis.allIssues.length > 0) {
    Logger.log(
      `nag summary: ${allIssuesAnalysis.issuesToNag.length} to nag ` +
        `(${ruleIssuesCount} rules, ${eventIssuesCount} events), ` +
        `${allIssuesAnalysis.issuesSkipped.length} skipped ` +
        `(${ruleSkippedCount} rules, ${eventSkippedCount} events)`
    );
  }

  if (allIssuesAnalysis.needsEmail) {
    sendConsolidatedIssueEmail(allIssuesAnalysis);
    updateAllNagTimestamps(allIssuesAnalysis.allIssues);
    return nonCompliantEvents;
  }

  return [];
}

/**
 * checkCalendars
 *
 * @returns {void}
 */
function checkCalendars(): void {
  checkAndFixCalendar(getProperty('defaultCalendar'));
}

/**
 * Check calendar, triggered from Calendar change event.
 *
 * @param {GoogleAppsScript.Events.CalendarEventUpdated} data
 * @returns {EventWithCalendarId[]}
 */
function checkCalendarFromChangeEvent(
  data: GoogleAppsScript.Events.CalendarEventUpdated
): EventWithCalendarId[] {
  // { calendarId=example@gmail.com, authMode=FULL, triggerUid=706555 }
  const calendarId = data.calendarId;
  return checkAndFixCalendar(calendarId);
}

/**
 * Check email account for flagged events.
 *
 * @returns {void}
 */
function checkEmailAccount(): void {
  [TAG_MAKE_FREE, TAG_MAKE_BUSY].map((tag) => {
    // Search for events with TAG_MAKE_FREE or TAG_MAKE_BUSY
    let label = GmailApp.getUserLabelByName(tag);
    if (!label) {
      label = GmailApp.createLabel(tag);
    }
    const threads = label.getThreads();
    if (!threads || threads.length === 0) {
      return false;
    }
    const tagDone = tag === TAG_MAKE_FREE ? TAG_MADE_FREE : TAG_MADE_BUSY;
    const labelDone = GmailApp.getUserLabelByName(tagDone) || GmailApp.createLabel(tagDone);
    // for all threads
    threads.map((thread) => {
      thread.getMessages().map((message) => {
        // assume threads have >0 messages
        const re = /data-calendar-id="([^"]+)" +data-event-id="([^"]+)"/g;
        const body = message.getBody();
        // find events
        let matches = re.exec(body);
        while (matches !== null) {
          const calendarId = matches[1];
          const eventId = matches[2];
          const event = getCalendarEvent(calendarId, eventId);
          // make free or busy and replace with TAG_MADE_FREE|BUSY label
          if (event) {
            if (tag === TAG_MAKE_FREE) {
              Logger.log(`email: processing TAG_MAKE_FREE for event ${eventId}`);
              makeEventBe(ACTION_MAKE_FREE, event);
              console.info({
                'From checkEmailAccount:':
                  `Event ${event.htmlLink} made free ` +
                  `(from email subject:"${message.getSubject()}")`,
              });
            } else {
              Logger.log(`email: processing TAG_MAKE_BUSY for event ${eventId}`);
              makeEventBe(ACTION_MAKE_BUSY, event);
              console.info({
                'From checkEmailAccount:':
                  `Event ${event.htmlLink} made busy ` +
                  `(from email subject:"${message.getSubject()}")`,
              });
            }
          }
          matches = re.exec(body);
        }
      });
      labelDone.addToThread(thread);
      label.removeFromThread(thread);
    });
    return true;
  });
}

/**
 * checkEmail
 *
 * @returns {void}
 */
function checkEmail(): void {
  checkEmailAccount();
}

/**
 * Clear event nag timestamp properties.
 * A periodic cleanup function run by a timed trigger.
 *
 * @returns {void}
 */
function clearOldNagTimestamps(): void {
  const cutoffTime: number = new Date().getTime() - NAG_CLEANUP_INTERVAL_MS;
  const scriptProperties = PropertiesService.getScriptProperties();
  const properties: Properties = scriptProperties.getProperties() as Properties;
  Object.keys(properties)
    .filter((key: string) => key.match(new RegExp('^' + NAG_PROPERTY_PREFIX)))
    .map((key: string) => {
      if (!isNaN(Number(properties[key])) && Number(properties[key]) < cutoffTime) {
        scriptProperties.deleteProperty(key);
      }
    });
}

// ## Utility functions

function missingPropertyErrorMessage(property: string) {
  return (
    'No ' +
    property +
    ' script property: Set a calendar email address as the value for a `' +
    property +
    '` key as a "Script Property" (from the script editor on `script.google.com` > ' +
    '"Project properties" ' +
    '> "Script properties")'
  );
}

function include(filename: string) {
  // called from Index.html
  const content = HtmlService.createHtmlOutputFromFile(filename).getContent();
  return content;
}

function getScriptUrl() {
  var scriptId = ScriptApp.getScriptId();
  return 'https://script.google.com/d/' + scriptId + '/edit';
}

function eventActionURL(action: string, event: EventWithCalendarId) {
  return (
    getProperty('selfLink') +
    '?calendarId=' +
    event.calendarId +
    '&eventId=' +
    event.id +
    '&action=' +
    action
  );
}

function eventSummary(event: EventWithCalendarId) {
  return (
    eventLink(event) +
    '<br />' +
    '(' +
    (event.start ? event.start.date || event.start.dateTime : 'no start date') +
    ') ' +
    '[' +
    eventActionLink(ACTION_MAKE_FREE, event) +
    '] [' +
    eventActionLink(ACTION_MAKE_BUSY, event) +
    ']'
  );
}

function eventLink(event: EventWithCalendarId) {
  assert(!!event, 'No Event');
  assert(!!event.htmlLink, 'No event.htmlLink', event);
  assert(!!event.summary, 'No event.summary', event);
  return (
    '<a ' +
    'href="' +
    event.htmlLink +
    '" ' +
    'data-calendar-id="' +
    event.calendarId +
    '" data-event-id="' +
    event.id +
    '"' +
    '>' +
    event.summary +
    '</a>'
  );
}

function eventActionLink(action: string, event: EventWithCalendarId): string {
  return (
    '<a href="' +
    eventActionURL(action, event) +
    '">' +
    'make <em>' +
    (action === ACTION_MAKE_FREE ? 'Free' : 'Busy') +
    '</em>' +
    '</a>'
  );
}

function md5(str: string): string {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, str).reduce(
    (outStr: string, chr: GoogleAppsScript.Byte) => {
      const char = (chr < 0 ? chr + 256 : chr).toString(16);
      return outStr + (char.length === 1 ? '0' : '') + char;
    },
    ''
  );
}

function sendEmail(body: string, headers: { [key: string]: string }): void {
  const msg = Gmail.newMessage();
  const raw =
    Object.keys(headers).reduce((acc, k, ii) => {
      const v = headers[k];
      const e = k + ': ' + v;
      return ii === 0 ? e : acc + '\r\n' + e;
    }, '') +
    '\r\n\r\n' +
    body;
  msg.raw = Utilities.base64EncodeWebSafe(raw);
  const gu = Gmail.Users as GoogleAppsScript.Gmail.Collection.UsersCollection;
  const gm = gu.Messages as GoogleAppsScript.Gmail.Collection.Users.MessagesCollection;
  gm.send(msg, 'me');
}

function getProperty(propertyKey: string, errorIfMissing = false): string {
  const property = PropertiesService.getScriptProperties().getProperty(propertyKey);
  if (errorIfMissing && !property) {
    throw missingPropertyErrorMessage(propertyKey);
  } else {
    return property ? property : '';
  }
}

function eventNagPropertyKey(event: EventWithCalendarId): string {
  return `${EVENT_NAG_PREFIX}${event.id.toString()}`;
}

interface NagIssue {
  type: 'rule' | 'event';
  nagKey: string;
  item: { rule: RawRule; error: Error } | EventWithCalendarId;
}

interface AllIssuesAnalysis {
  needsEmail: boolean;
  allIssues: NagIssue[];
  issuesToNag: NagIssue[];
  issuesSkipped: NagIssue[];
}

// ## Unified Nag Processing Functions

function shouldNagAbout(nagKey: string): boolean {
  const scriptProperties = PropertiesService.getScriptProperties();
  const lastNagTime = scriptProperties.getProperty(nagKey);
  const now = new Date().getTime();

  return !lastNagTime || now - Number(lastNagTime) > NAG_INTERVAL_MS;
}

function analyzeAllNagStatus(
  ruleErrors: { rule: RawRule; error: Error }[],
  events: EventWithCalendarId[]
): AllIssuesAnalysis {
  const allIssues: NagIssue[] = [];
  const issuesToNag: NagIssue[] = [];
  const issuesSkipped: NagIssue[] = [];
  let needsEmail = false;

  // Analyze rule errors
  ruleErrors.forEach(({ rule, error }) => {
    const nagKey = `${RULE_NAG_PREFIX}${generateRuleUid(rule)}`;
    const issue: NagIssue = {
      type: 'rule',
      nagKey,
      item: { rule, error },
    };
    allIssues.push(issue);

    if (shouldNagAbout(nagKey)) {
      needsEmail = true;
      issuesToNag.push(issue);
    } else {
      issuesSkipped.push(issue);
    }
  });

  // Analyze event issues
  events.forEach((event) => {
    const nagKey = eventNagPropertyKey(event);
    const issue: NagIssue = {
      type: 'event',
      nagKey,
      item: event,
    };
    allIssues.push(issue);

    if (shouldNagAbout(nagKey)) {
      needsEmail = true;
      issuesToNag.push(issue);
    } else {
      issuesSkipped.push(issue);
    }
  });

  return { needsEmail, allIssues, issuesToNag, issuesSkipped };
}

function sendConsolidatedIssueEmail(analysis: AllIssuesAnalysis): void {
  if (!analysis.needsEmail || analysis.allIssues.length === 0) return;

  const ruleIssues = analysis.allIssues.filter((issue) => issue.type === 'rule');
  const eventIssues = analysis.allIssues.filter((issue) => issue.type === 'event');

  let emailBody = '';
  let subject = 'Calendar Warden: ';
  const subjectParts: string[] = [];

  // Add rule errors to email
  if (ruleIssues.length > 0) {
    subjectParts.push('Rule Configuration Errors');
    emailBody += '<h2>Rule Configuration Errors</h2>\n';
    ruleIssues.forEach((issue) => {
      const ruleError = issue.item as { rule: RawRule; error: Error };
      emailBody += `<p><strong>Error:</strong> ${ruleError.error.message}</p>\n`;
      const ruleJson = JSON.stringify(ruleError.rule);
      emailBody += `<p><strong>Rule:</strong> <code>${ruleJson}</code></p>\n\n`;
    });
  }

  // Add event issues to email
  if (eventIssues.length > 0) {
    subjectParts.push('Non-Compliant Events');
    const events = eventIssues.map((issue) => issue.item as EventWithCalendarId);
    const introText =
      eventIssues.length > 1
        ? `<p>There are ${eventIssues.length} events that are not marked as <em>Free</em> ` +
          `and do not have <code>[busy]</code> in their descriptions.</p>`
        : '<p>There is 1 event that is not marked as <em>Free</em> and does not have ' +
          '<code>[busy]</code> in its description.</p>';
    emailBody +=
      '<h2>Non-Compliant Events</h2>\n' +
      introText +
      '<p>Please make these events <em>Free</em> or add <code>[busy]</code> ' +
      'to their descriptions.</p>\n';
    const eventEmailContent = eventsEmailBody('', events);
    emailBody += eventEmailContent.replace(/^.*<body[^>]*>/i, '').replace(/<\/body>.*$/i, '');
  }

  subject += subjectParts.join(' & ');

  sendEmail(emailBody, {
    'Content-Type': 'text/html; charset=UTF-8',
    Subject: subject,
    To: Session.getActiveUser().getEmail(),
  });
}

function updateAllNagTimestamps(issues: NagIssue[]): void {
  const scriptProperties = PropertiesService.getScriptProperties();
  const now = new Date().getTime();

  issues.forEach((issue) => {
    scriptProperties.setProperty(issue.nagKey, now.toString());
  });
}

// TODO: nice to have a version of this for type assertions
function assert(test: boolean, ...rest: any[]): void | Error {
  if (!test) {
    throw new Error('Error: ' + JSON.stringify(rest));
  }
}

Object.assign(globalThis as object, {
  doGet,
  checkCalendars,
  checkCalendarFromChangeEvent,
  checkEmail,
  clearOldNagTimestamps,
});
