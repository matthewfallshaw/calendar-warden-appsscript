# Refactoring Plan

!!IMPORTANT!!: Keep this file clean and focused. It is not a historical record of what we have done. As soon as something seems unlikely to be relevant to _future work_ we still need to do, remove it from this file.

## 1) Architecture at a Glance

- **Rules**: Declarative conditions/matchers + (templated) notifiables + (templated) actions.
- **Actions**: Pure transformations on events plus deferred side-effects via **Jobs**.
- **Capabilities**: Providers that encapsulate system integrations (Calendar, Gmail, etc.). Typed interface for dependency injection.
- **Runner**: Evaluates rules over candidate events, applies actions, executes jobs via Capabilities.
- **No hardcoded rules**: _All_ event changes and notifications are triggered by **Rules**.

### Testability as Core Design Goal

**This architecture enables comprehensive testing without Google Apps Script infrastructure.** Testing IO in Google Apps Script is painful and slow, so we separate pure logic from IO operations:

- **Pure Functions** (fast, no mocks needed):
  - Matcher evaluation: `evaluateMatcher(matcher, event) => boolean`
  - Action transforms: `action(event) => ActionResult` (no IO, just data transformation)
  - Template processing: `processTemplate(template, context) => string`
  - Event log building: `addEventLog(event, message) => EventWithCalendarId` (pure data transformation)

- **Deferred IO via Jobs** (testable with mock Capabilities):
  - Calendar operations (`patch`, `insert`, `upcoming`)
  - Email sending
  - All IO isolated behind `Capabilities` interface for easy mocking

### Important: GAS is Synchronous

Google Apps Script does not have an async runtime. There is no event loop. While you can write `async/await` syntax, it's just syntactic sugar over synchronous execution. **This plan uses synchronous functions throughout** to match GAS's actual execution model and avoid confusion.

---

## 2) Rules & Matchers

### 2.1 Matcher Model

```ts
// Transparency constants (P5 compliance)
export const TRANSPARENCY = {
  transparent: 'transparent',
  opaque: 'opaque',
} as const;

export type TransparencyValue = (typeof TRANSPARENCY)[keyof typeof TRANSPARENCY];

// Primitive fields only — keep this simple for now.
export type PrimitiveMatcher = {
  summaryRegex?: RegExp;
  descriptionRegex?: RegExp;
  transparency?: TransparencyValue;
};

export type Matcher = PrimitiveMatcher | { and: Matcher[] } | { or: Matcher[] } | { not: Matcher };

// Side-effect-free evaluation
export function evaluateMatcher(m: Matcher, e: EventWithCalendarId): boolean {
  /* pure function */
}
```

Notes:

- **Calendar scoping** is handled at the Rule level via `calendarId: RegExp` field (see §2.2).
- **Attendees/guest safety** is handled in Actions (see §9 Sync).

### 2.2 Rule Schema

```ts
export type Rule = {
  calendarId: RegExp; // Regex pattern for matching calendar IDs
  name: string;
  matcher: Matcher;
  actions: ActionSpec[];
  notifiables?: NotifiableSpec[];
  continue?: boolean; // default false - stop processing on first match
};
```

### 2.3 Ruleset Validation with Partial Success

Rules are validated individually to allow partial success - some rules can work even if others are invalid.

```ts
interface RuleValidationResult {
  validRules: Rule[];
  invalidRules: { rule: unknown; errors: ValidationError[]; index: number }[];
  parseError?: string;
}
```

**Validation checks:**

- **Regex compilation**: All regex patterns must compile successfully
- **Template validation**: Deferred to §14 Future Work (simple string replacement for now)
- **Diagnostics**: Invalid rules trigger `ruleValidationError` notifiables with detailed error messages

---

## 3) Template System (Simple Implementation)

For now, templates use simple string replacement with `{{placeholder}}` syntax.

**Current Implementation:**

- `summaryTransform`: Optional string with placeholders like `{{event.summary}}`, `{{calendar.source.name}}`
- `descriptionTransform`: Optional string with placeholders
- `eventLogTemplate`: String for log messages
- **Escaped newlines**: `\n` in templates should be converted to actual newlines

**Available Context Keys:**

- `event.summary`, `event.description`, `event.location`, `event.status`, `event.transparency`
- `calendar.source.name`, `calendar.source.id`
- `calendar.target.name`, `calendar.target.id`

**Template processing:**

```ts
export function processTemplate(template: string, context: Record<string, string>): string {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;

  const result = template.replace(regex, (match, key) => {
    return context.hasOwnProperty(key) ? context[key] : match;
  });

  // Convert escaped newlines to actual newlines
  return result.replace(/\\n/g, '\n');
}
```

---

## 4) Actions & Jobs

### 4.1 Action Pattern

Actions are created by parsing configuration with Zod schemas. Each schema transforms raw config into an `Action` function that, when called with an event, returns an `ActionResult` with the transformed event and deferred Jobs.

```ts
// The Action function signature
export type Action = (event: EventWithCalendarId) => ActionResult;

export type ActionResult = {
  updatedEvent: EventWithCalendarId; // Transformed event (may be unchanged)
  jobs: Job[]; // Zero or more Jobs to execute
};

export type Job = {
  label: string; // Action type for logging
  run: (caps: Capabilities) => void; // Synchronous - GAS has no async runtime
};
```

**Example: Simple action (makeFree)**

```ts
export const makeFreeSchema = z.literal(ACTION_TYPE.makeFree).transform((): Action => {
  return (event: EventWithCalendarId): ActionResult => {
    const updatedEvent = { ...event, transparency: TRANSPARENCY.transparent };
    return {
      updatedEvent,
      jobs: [], // No IO needed
    };
  };
});
```

**Example: Complex action with Jobs (sync)**

```ts
export const syncSchema = z
  .object({
    type: z.literal(ACTION_TYPE.sync),
    targetCalendarIds: z.array(z.string()),
    // ... other config
  })
  .transform((cfg): Action => {
    return (sourceEvent: EventWithCalendarId): ActionResult => {
      return {
        updatedEvent: sourceEvent, // sync doesn't mutate source
        jobs: cfg.targetCalendarIds.map((targetCalId) => ({
          label: ACTION_TYPE.sync,
          run: (caps) => runSyncJob(caps, sourceEvent, targetCalId, cfg),
        })),
      };
    };
  });
```

### 4.2 Runner

The Runner processes matched rules, applies actions, and executes jobs:

```ts
export function processEvent(event: EventWithCalendarId, rules: Rule[], caps: Capabilities): void {
  for (const rule of rules) {
    if (!matchesRule(event, rule)) continue;

    for (const action of rule.actions) {
      // Apply action (pure transformation + job generation)
      const result = action(event);
      event = result.updatedEvent;

      // Execute jobs (IO operations)
      for (const job of result.jobs) {
        try {
          job.run(caps);
        } catch (e) {
          console.error(`Job ${job.label} failed:`, e);
        }
      }
    }

    if (!rule.continue) break;
  }
}
```

### 4.3 Registry Pattern & Type Auto-Generation

All action types are auto-generated from the registry to maintain type safety and enforce P4 (Clean Actions policy).

```ts
// src/actions/registry.ts
export const ACTION_REGISTRY = {
  makeFree: makeFreeSchema,
  makeBusy: makeBusySchema,
  removeAlerts: removeAlertsSchema,
  notify: notifySchema,
  sync: syncSchema,
} as const satisfies Record<string, z.ZodType<Action>>;

// Auto-generate ActionType from registry keys
export type ActionType = keyof typeof ACTION_REGISTRY;

// Auto-generate ACTION_TYPE constants for P5 compliance (no magic strings)
export const ACTION_TYPE = Object.fromEntries(
  (Object.keys(ACTION_REGISTRY) as ActionType[]).map((key) => [key, key])
) as { [K in ActionType]: K };

// Union schema for parsing any action
export const ActionSchema = z.union(Object.values(ACTION_REGISTRY));
```

**Benefits:**

- Adding a new action requires changes to only two files: the action definition and registry import/entry
- `ActionType`, `ACTION_TYPE`, and `ActionSchema` are automatically derived from the registry
- Type safety ensures all actions return `Action` functions
- No scattered updates across multiple files (P4 compliance)

---

## 5) Logging & Audit

We maintain two synchronized logs for every mutation:

1. **Extended Properties**: `extendedProperties.private['calendarWarden.log']` stores canonical entries for machine parsing and idempotency checks.
2. **Description Log Block**: a fenced block within the event description for human visibility.

### 5.1 Log Block Format

```
[[ Calendar Warden actions:
  - <all log lines…>

  <link to GAS script: {{selfLink}}>
]]
```

### 5.2 Logging Utilities

```ts
const LOG_BLOCK_PATTERN = /\[\[ Calendar Warden actions:(.*?)\]\]/s;

/**
 * Add log entry to event (MUST be called before IO operations)
 *
 * @param event - Event to log to
 * @param logEntry - Human-readable log message
 * @returns Updated event with logs added
 */
export function addEventLog(event: EventWithCalendarId, logEntry: string): EventWithCalendarId {
  const timestamp = new Date().toISOString();
  const logLine = `${timestamp}: ${logEntry}`;

  // 1. Add to extended properties (canonical)
  const updatedEvent = { ...event };
  if (!updatedEvent.extendedProperties?.private) {
    updatedEvent.extendedProperties = { private: {} };
  }

  const existingLog = updatedEvent.extendedProperties.private['calendarWarden.log'];
  const logArray = existingLog ? JSON.parse(existingLog) : [];
  logArray.push(logLine);
  updatedEvent.extendedProperties.private['calendarWarden.log'] = JSON.stringify(logArray);

  // 2. Update description log block (human-readable)
  updatedEvent.description = updateDescriptionLogBlock(
    updatedEvent.description || '',
    `- ${logLine}`
  );

  return updatedEvent;
}

/**
 * Update or create log block in description
 */
function updateDescriptionLogBlock(description: string, logLine: string): string {
  const selfLink = `<link to GAS script: ${getProperty('selfLink')}>`;

  if (LOG_BLOCK_PATTERN.test(description)) {
    return description.replace(LOG_BLOCK_PATTERN, (_, existing) => {
      return `[[ Calendar Warden actions:${existing}\n  ${logLine}\n\n  ${selfLink}\n]]`;
    });
  } else {
    return `${description}\n\n[[ Calendar Warden actions:\n  ${logLine}\n\n  ${selfLink}\n]]`;
  }
}
```

### 5.3 Critical Policy (P1)

**IMPORTANT**: `addEventLog()` must be called BEFORE any IO operation (`caps.calendar.patch()` or `caps.calendar.insert()`). Logs cannot be added to events after they've been persisted.

```ts
// ✅ CORRECT
const eventWithLog = addEventLog(event, 'synced from calendar X');
caps.calendar.patch(eventWithLog);

// ❌ WRONG - logs added after IO
const patched = caps.calendar.patch(event);
addEventLog(patched, 'synced from calendar X'); // Too late!
```

---

## 6) Notifications & Notifiables

`Notifiable`s are message _items_. Multiple `Notifiable`s are collected by the **nags** system and composed into emails, grouped by kind.

```ts
// Notifiable kind constants (P5 compliance)
export const NOTIFIABLE_KIND = {
  jsonParseError: 'jsonParseError',
  ruleValidationError: 'ruleValidationError',
  eventNotification: 'eventNotification',
} as const;

export type NotifiableKind = (typeof NOTIFIABLE_KIND)[keyof typeof NOTIFIABLE_KIND];

interface Notifiable {
  kind: NotifiableKind;
  id: string; // stable id for nag deduplication
  message: string; // short subject/summary line
  details?: string; // optional richer content (HTML fragment) for this message
  timestamp: Date;
}
```

**Example message details for validation errors:**

```ts
function createValidationErrorDetails(errors: ValidationError[]): string {
  return `
<ul>
${errors.map((error) => `<li><strong>${error.path}</strong>: ${error.message}</li>`).join('\n')}
</ul>
`;
}
```

The nags system is responsible for:

- Collecting Notifiables that need to be sent
- Grouping them by kind
- Composing complete emails with multiple messages
- Adding CalendarWarden signature to each email (P3 compliance)

### 6.1 Nag Interval & Statement View

**Correct behavior:**

(a) **Email trigger**: Send an email if at least ONE notifiable should be notified (is new OR hasn't been notified for NAG_INTERVAL_MS)
(b) **Email contents**: When email is sent, include ALL notifiables (provides complete "statement" of outstanding issues)
(c) **Timestamp updates**: Update timestamps for ALL notifiables included in the email

This ensures users get a complete picture of all outstanding issues whenever any issue needs attention.

---

## 7) Recurring Events

**Note:** This section documents the intended design for recurring event sync. Implementation is deferred to future work.

**Glossary (Google terminology)**

- **Recurring event (series/master):** An event with a `recurrence` array (e.g., `RRULE:...`).
- **Instance:** A materialized occurrence from a series. Appears when calling `events.list` with `singleEvents=true` or `events.instances`. Carries `recurringEventId` and `originalStartTime`.
- **Exception instance:** An instance whose fields diverge from its master (edited, moved, or cancelled). A cancelled instance has `status: 'cancelled'`.
- **Note:** The `recurrence` array holds rules (RRULE/RDATE/EXDATE), **not** instances. For series with no end date, the rule has no `UNTIL`/`COUNT`; the API returns **only instances within your requested time window**, not an infinite list.

### 7.1 Fetch Strategy

- When processing events we will have collected some number of upcoming events (say 50) that may include multiple **instances** of the same **master** recurring event (`recurringEventId`) and may or may not include the **master**. For this reason we suggest caching fetched master instances to avoid duplicated fetching.
- Always fetch the **master** when we encounter an instance (with caching).
- Always sync the **master** from the source to the destination. When we first sync the master from source to destination, it will create its own instances in the destination calendar. We must then find those created instances and match instances from source to destination (updating extended properties source id in each).
- Check each instance

Note: This may or may not work and requires further research. For infinite recurring events we can't find and update all instances. How do exceptions work? Do extended properties added to the master propagate to instances? It might work to add the (source) `recurringEventId` to the master, and have only exceptions matched by their individual ids…

---

## 8) Web Handler & Email Entry Points

Two entry points, both funneled into Action execution via the Runner.

### 8.1 `doGet` (HTTP)

- Read `calendarId`, `eventId`, `actionKind` from GET params.
- Instantiate the Action and execute via the Runner for consistent logging/notifications.

### 8.2 `checkEmailAccount` (Email)

**Label → ActionKind mapping**

```ts
const EmailActionMap: Record<string, ActionKind> = {
  'calendarwarden/make-free': ACTION_TYPE.makeFree,
  'calendarwarden/make-busy': ACTION_TYPE.makeBusy,
};
```

**Flow**

1. For each configured label, fetch threads; for each message, parse `data-calendar-id` and `data-event-id` from the HTML body.
2. Build an `ActionSpec` from the label via `EmailActionMap`.
3. Execute via the Runner (so §5 logging and §6 notifications apply uniformly).
4. On success, swap the processing label to a corresponding **done** label.
   **Errors & Safety**

- On parse failure or missing events, trigger `Notifiable` (include label and message subject).
- If the action is already applied, log a no‑op and still move the thread to the **done** label.
- Restrict to a whitelist of ActionKinds.

### 8.3 Gmail Action Requests (Future Enhancement)

Using [Gmail Action Requests](https://developers.google.com/workspace/gmail/markup/actions/handling-action-requests) enables interactive buttons directly within Gmail that trigger server-side operations without opening a new page.

**Benefits**:

- **Better UX**: Actions execute in Gmail without opening a new page
- **More secure**: Google validates requests with Limited-Use Access Tokens and Bearer Tokens
- **Faster workflow**: One-click actions with inline feedback

**Implementation**:

1. **Email Markup**: Add JSON-LD schema to notification emails

   ```html
   <script type="application/ld+json">
     {
       "@context": "http://schema.org",
       "@type": "EmailMessage",
       "potentialAction": [
         {
           "@type": "HttpActionHandler",
           "name": "Make Free",
           "handler": {
             "@type": "HttpActionHandler",
             "url": "https://script.google.com/...?calendarId={{calendarId}}&eventId={{eventId}}&action=makeFree"
           }
         },
         {
           "@type": "HttpActionHandler",
           "name": "Make Busy",
           "handler": {
             "@type": "HttpActionHandler",
             "url": "https://script.google.com/...?calendarId={{calendarId}}&eventId={{eventId}}&action=makeBusy"
           }
         }
       ]
     }
   </script>
   ```

2. **Security Verification** (in `doPost` handler):
   - Verify User-Agent: `"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/1.0 (KHTML, like Gecko; Gmail Actions)"`
   - Validate Limited-Use Access Token from request headers
   - Verify Bearer Token to confirm request originates from Google
   - Implement replay attack prevention

3. **Request Handler**: Implement `doPost` to handle action requests

   ```ts
   export function doPost(request: Request): GoogleAppsScript.Content.TextOutput {
     // 1. Verify the request is from Google
     if (!verifyGmailActionRequest(request)) {
       return ContentService.createTextOutput('Unauthorized').setMimeType(
         ContentService.MimeType.TEXT
       );
     }

     // 2. Parse action parameters from URL query string and request body
     const params = parseActionParams(request);

     // 3. Execute action via Runner
     const result = executeAction(params);

     // 4. Return appropriate HTTP status code:
     //    - 200: Success
     //    - 400/401/404: Permanent failure (user notified)
     //    - 408: Temporary failure (Google will retry)
     return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(
       ContentService.MimeType.JSON
     );
   }
   ```

4. **Response Codes**:
   - `200 OK`: Action completed successfully
   - `400/401/404`: Permanent failure (Google tells user action failed)
   - `408`: Temporary failure (Google retries the request)

**Notes**:

- Gmail Actions may require registration/approval with Google for external use
- Google Apps Script web apps may have limitations on custom authentication headers
- Can be implemented after core refactoring is complete

---

## 9) Sync Action

The **sync** action demonstrates loop prevention, create/update/noop paths, correct logging flow (P1), and multiple target calendars.

### 9.1 Guest & Invitation Safety

- **Do not copy `attendees`** to target events (prevents unwanted invitations)
- Use Calendar API with `sendUpdates='none'` on all inserts/patches
- Optionally add attendee info to target event description for reference

### 9.2 Schema & Action Generation

```ts
// actions/sync.ts
import { z } from 'zod';
import { ACTION_TYPE } from './registry';

// Extended property keys for sync tracking
export const SYNC_SOURCE_EVENT_ID = 'calendarWarden.sourceEventId';
export const SYNC_SOURCE_CALENDAR_ID = 'calendarWarden.sourceCalendarId';

// Log level constants (P5 compliance)
export const LOG_LEVEL = {
  info: 'info',
  warn: 'warn',
  error: 'error',
} as const;

type LogLevel = (typeof LOG_LEVEL)[keyof typeof LOG_LEVEL];

/**
 * Zod schema that parses raw config and produces an Action.
 * Supports multiple target calendars (generates one Job per target).
 */
export const syncSchema = z
  .object({
    type: z.literal(ACTION_TYPE.sync),
    targetCalendarIds: z.array(z.string().min(1, 'Target calendar ID is required')),
    excludeFields: z.array(z.string()).optional(),
    summaryTransform: z.string().optional(), // Simple string replacement
    descriptionTransform: z.string().optional(), // Simple string replacement
    eventLogTemplate: z.string().optional(),
  })
  .transform((cfg): Action => {
    return (sourceEvent: EventWithCalendarId): ActionResult => {
      return {
        updatedEvent: sourceEvent, // sync doesn't mutate source
        jobs: cfg.targetCalendarIds.map((targetCalId) => ({
          label: ACTION_TYPE.sync,
          maxRetries: 2,
          run: (caps) => runSyncJob(caps, sourceEvent, targetCalId, cfg),
        })),
      };
    };
  });
```

### 9.3 Job Execution with Correct Logging Flow

```ts
/**
 * Execute a sync for one source event to one target calendar.
 * Note: Synchronous - GAS has no async runtime.
 *
 * Steps:
 * 1) Loop prevention: skip if source was created by sync
 * 2) Find existing synced event in target (by extended property)
 * 3) Build target event with transformations
 * 4) Add logs BEFORE IO
 * 5) Create or update via IO
 */
function runSyncJob(
  caps: Capabilities,
  source: EventWithCalendarId,
  targetCalId: string,
  cfg: SyncConfig
): void {
  // 1. Loop prevention
  if (source.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID]) {
    caps.log({
      level: LOG_LEVEL.info,
      code: 'sync_skip_loop',
      human: `Skip sync for ${source.id}; already a sync child.`,
    });
    return;
  }

  try {
    // 2. Find existing
    const existing = findExistingSyncedEvent(caps, source, targetCalId);

    // 3. Build target event (no logs yet)
    const targetEvent = buildSyncedEventFromSource(source, targetCalId, cfg);

    if (existing) {
      // UPDATE PATH
      targetEvent.id = existing.id;
      targetEvent.calendarId = existing.calendarId;

      if (!hasEventChanges(existing, targetEvent)) {
        // NOOP - no changes needed
        caps.log({
          level: LOG_LEVEL.info,
          code: 'sync_noop',
          human: `No changes for ${existing.id} in ${targetCalId}`,
        });
        return;
      }

      // Add log BEFORE IO
      const logMsg = renderSyncLog(caps, source, targetCalId, cfg, 'updated');
      const eventWithLog = addEventLog(targetEvent, logMsg);

      // Now do IO
      caps.calendar.patch(eventWithLog);
      caps.log({
        level: LOG_LEVEL.info,
        code: 'sync_updated',
        human: `Updated ${existing.id} in ${targetCalId}`,
      });
    } else {
      // CREATE PATH
      targetEvent.calendarId = targetCalId;

      // Add log BEFORE IO
      const logMsg = renderSyncLog(caps, source, targetCalId, cfg, 'created');
      const eventWithLog = addEventLog(targetEvent, logMsg);

      // Now do IO
      caps.calendar.insert(eventWithLog, targetCalId);
      caps.log({
        level: LOG_LEVEL.info,
        code: 'sync_created',
        human: `Created event in ${targetCalId}`,
      });
    }
  } catch (err) {
    caps.log({
      level: LOG_LEVEL.error,
      code: 'sync_failed',
      human: `Failed to sync ${source.id} → ${targetCalId}`,
      meta: { err: String(err) },
    });
  }
}
```

### 9.4 Helper Functions

```ts
/**
 * Find existing sync'd event in target calendar
 */
function findExistingSyncedEvent(
  caps: Capabilities,
  source: EventWithCalendarId,
  targetCalId: string
): EventWithCalendarId | null {
  try {
    const events = caps.calendar.upcoming(targetCalId);
    return (
      events.find((e) => e.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID] === source.id) ??
      null
    );
  } catch (err) {
    caps.log({
      level: LOG_LEVEL.warn,
      code: 'sync_lookup_failed',
      human: `Lookup failed in ${targetCalId}`,
      meta: { err: String(err) },
    });
    return null;
  }
}

/**
 * Build target event from source with transformations and tracking properties.
 * Does NOT add logs - caller's responsibility (they know create vs update).
 */
function buildSyncedEventFromSource(
  source: EventWithCalendarId,
  targetCalId: string,
  cfg: SyncConfig
): EventWithCalendarId {
  // Start with copy, remove source-specific fields
  const synced: any = {
    ...source,
    id: undefined,
    calendarId: undefined,
    htmlLink: undefined,
    iCalUID: undefined,
    attendees: undefined, // Guest safety: don't copy attendees
  };

  // Apply field exclusions
  if (cfg.excludeFields) {
    for (const field of cfg.excludeFields) {
      synced[field] = undefined;
    }
  }

  // Apply simple string transformations
  if (cfg.summaryTransform && source.summary) {
    const context = buildSyncContext(source, targetCalId, cfg);
    synced.summary = processTemplate(cfg.summaryTransform, context);
  }

  if (cfg.descriptionTransform) {
    const context = buildSyncContext(source, targetCalId, cfg);
    synced.description = processTemplate(cfg.descriptionTransform, context);
  }

  // Add sync tracking extended properties
  if (!synced.extendedProperties) {
    synced.extendedProperties = { private: {} };
  }
  if (!synced.extendedProperties.private) {
    synced.extendedProperties.private = {};
  }
  synced.extendedProperties.private[SYNC_SOURCE_EVENT_ID] = source.id;
  synced.extendedProperties.private[SYNC_SOURCE_CALENDAR_ID] = source.calendarId;

  return synced as EventWithCalendarId;
}

/**
 * Render human-readable log message for sync operation
 */
function renderSyncLog(
  caps: Capabilities,
  source: EventWithCalendarId,
  targetCalId: string,
  cfg: SyncConfig,
  operation: 'created' | 'updated'
): string {
  if (cfg.eventLogTemplate) {
    const context = buildSyncContext(source, targetCalId, cfg);
    return processTemplate(cfg.eventLogTemplate, context);
  }
  const sourceName = caps.calendar.nameOf(source.calendarId);
  return `${operation} from ${sourceName}`;
}

/**
 * Build template context for simple string substitution
 */
function buildSyncContext(
  event: EventWithCalendarId,
  targetCalId: string,
  cfg: SyncConfig
): Record<string, string> {
  return {
    'event.summary': event.summary || '',
    'event.description': event.description || '',
    'event.location': event.location || '',
    'event.status': event.status || '',
    'event.transparency': event.transparency || '',
    'calendar.source.id': event.calendarId,
    'calendar.target.id': targetCalId,
  };
}

/**
 * Deep comparison for event changes (using fast-deep-equal)
 */
function hasEventChanges(oldE: EventWithCalendarId, newE: EventWithCalendarId): boolean {
  const fields = [
    'summary',
    'description',
    'location',
    'start',
    'end',
    'transparency',
    'status',
    'reminders',
  ];

  for (const field of fields) {
    if (!isEqual((oldE as any)[field], (newE as any)[field])) {
      return true;
    }
  }
  return false;
}
```

### 9.5 Testing Sync Jobs

Jobs contain IO logic but are testable with mock Capabilities. Test all paths (create, update, noop, loop prevention, error handling) without GAS environment. Keep integration tests minimal - only test GAS wiring.

---

## 10) Types & Helpers

### 10.1 Core Types

```ts
// Action pattern
export type Action = (event: EventWithCalendarId) => ActionResult;

export type ActionResult = {
  updatedEvent: EventWithCalendarId;
  jobs: Job[];
};

export type Job = {
  label: string;
  run: (caps: Capabilities) => void; // Synchronous
};

// Capabilities interface — the operations a Rule/Action/Job can perform.
// This is the user-facing DSL, not a dump of all GAS APIs.
// Infrastructure IO (PropertiesService for nag timestamps, Session for user
// identity, script properties for config) is handled separately via simple
// dependency injection where needed.
export interface Capabilities {
  calendar: {
    upcoming(calendarId: string): EventWithCalendarId[];
    patch(event: EventWithCalendarId): EventWithCalendarId;
    insert(event: EventWithCalendarId, calendarId: string): EventWithCalendarId;
    get(calendarId: string, eventId: string): EventWithCalendarId | null;
    nameOf(calendarId: string): string;
  };
  log(entry: LogEntry): void;
}

export type LogEntry = {
  level: LogLevel;
  code: string;
  human: string;
  meta?: Record<string, unknown>;
};

export type LogLevel = (typeof LOG_LEVEL)[keyof typeof LOG_LEVEL];
```

### 10.2 GAS Implementation

```ts
// Capabilities implementation for Google Apps Script
const gasCapabilities: Capabilities = {
  calendar: {
    upcoming: (calId) => {
      const events = Calendar.Events.list(calId, {
        timeMin: new Date().toISOString(),
        maxResults: 50,
        singleEvents: true,
      });
      return events.items?.map((e) => ({ ...e, calendarId: calId })) || [];
    },

    patch: (event) => {
      const patched = Calendar.Events.patch(
        event,
        event.calendarId,
        event.id,
        { sendUpdates: 'none' } // Guest safety
      );
      return { ...patched, calendarId: event.calendarId };
    },

    insert: (event, calId) => {
      const created = Calendar.Events.insert(event, calId, { sendUpdates: 'none' });
      return { ...created, calendarId: calId };
    },

    nameOf: (calId) => {
      try {
        return Calendar.Calendars.get(calId).summary || calId;
      } catch {
        return calId;
      }
    },
  },

  log: (entry) => {
    console.log(`[${entry.level}] ${entry.code}: ${entry.human}`);
    if (entry.meta) {
      console.log('  meta:', entry.meta);
    }
  },
};
```

---

## 11) Testing Strategy

### Testing Layers

**1. Pure Functions (Fast, No Mocks)**

- Matcher evaluation
- Action transforms (event → ActionResult)
- Template processing
- Log building
- Schema validation

**2. Job Logic (Mock Capabilities)**

- Sync jobs (create/update/noop/loop prevention)
- Notification jobs

Test with mock `Capabilities` interface. Verify all paths including error handling.

**3. Integration Tests (Minimal)**

- GAS entry points (`checkAndFixCalendar`, `doGet`)
- Capabilities implementation wiring
- Only test that components connect correctly - business logic tested in layers 1 & 2

Keep integration tests minimal - they're slow and painful to maintain.

---

## 13) Future Work

### 14.1 Advanced Template System

The current implementation uses simple string replacement for templates (e.g., `summaryTransform`, `descriptionTransform`). Future enhancements could include:

#### Template Context Generation

The Runner could build a rich `TemplateContext` per evaluation/execution, merging core keys with Action/Capability contributed generators.

```ts
export type TemplateContext = {
  rule: { name: string };
  calendar: { id: string; name?: string };
  event: {
    id: string;
    htmlLink?: string;
    summary?: string;
    description?: string;
    start?: string;
    end?: string;
    transparency?: TransparencyValue;
    attendees?: string[];
    isAllDay?: boolean;
    durationMinutes?: number; // Derived field
  };
  now: string; // ISO timestamp
};
```

**Extensibility**: Each Action may expose `templateGenerators(ctx0) => Partial<TemplateContext>` to add derived keys (for example, `event.durationMinutes`, `sync.sourceId`). Generators run before compiling templates used by that action or its notifiables.

#### Template Validation

Comprehensive template validation catches configuration errors early and provides helpful feedback. This should be implemented after the core system is working and tested.

```ts
/**
 * Validate a template string against available context keys
 */
function validateTemplateString(template: string, availableKeys: string[]): string[] {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;
  const errors: string[] = [];
  let match;

  while ((match = regex.exec(template)) !== null) {
    const placeholder = match[1];
    if (!availableKeys.includes(placeholder)) {
      errors.push(`Unknown placeholder: ${placeholder}. Available: ${availableKeys.join(', ')}`);
    }
  }

  return errors;
}

/**
 * Validate all templates in a rule (actions and notifiables)
 */
function validateRuleTemplates(rule: Rule): ValidationError[] {
  const errors: ValidationError[] = [];
  const availableKeys = getAvailableTemplateKeys(rule);

  rule.actions.forEach((action, actionIndex) => {
    if (action.type === 'notify' && action.template) {
      const templateErrors = validateTemplateString(action.template, availableKeys);
      errors.push(
        ...templateErrors.map((error) => ({
          path: `actions[${actionIndex}].template`,
          message: error,
          code: 'invalid_template',
        }))
      );
    }

    if (action.type === 'sync') {
      if (action.summaryTransform) {
        const summaryErrors = validateTemplateString(action.summaryTransform, availableKeys);
        errors.push(
          ...summaryErrors.map((error) => ({
            path: `actions[${actionIndex}].summaryTransform`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }

      if (action.descriptionTransform) {
        const descErrors = validateTemplateString(action.descriptionTransform, availableKeys);
        errors.push(
          ...descErrors.map((error) => ({
            path: `actions[${actionIndex}].descriptionTransform`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }
    }
  });

  return errors;
}

/**
 * Get available template keys for a rule context
 */
function getAvailableTemplateKeys(rule: Rule): string[] {
  const baseKeys = [
    'event.summary',
    'event.description',
    'event.location',
    'event.status',
    'event.transparency',
    'event.startTime',
    'event.endTime',
    'event.duration',
    'rule.name',
    'calendar.name',
  ];

  // Add keys from actions that provide templateGenerators
  const actionKeys: string[] = [];
  for (const action of rule.actions) {
    if (action.templateGenerators) {
      const dummyEvent = { id: '', calendarId: '', summary: '' } as EventWithCalendarId;
      const generators = action.templateGenerators(dummyEvent);
      actionKeys.push(...Object.keys(generators));
    }
  }

  return [...baseKeys, ...actionKeys];
}
```

**Integration with rule validation:**

- Run template validation after schema validation succeeds
- Invalid templates prevent rule execution and trigger `RuleValidationError` notifiables
- Provides clear feedback about available placeholders

### 14.2 Advanced Recurring Event Sync

Current sync implementation handles basic recurring events. Future enhancements:

- Research whether extended properties on master events propagate to instances
- Implement instance-level tracking for exceptions
- Handle infinite recurring series with proper caching strategies
- Sync recurring event exceptions separately when they differ from master

### 14.3 Other Future Enhancements

- **Multi-action batching**: Optimize when multiple actions apply to the same event
- **Webhook notifications**: Support webhook channels in addition to email
- **Action result caching**: Avoid redundant processing for identical events
- **Conditional sync**: Only sync events matching additional criteria (time ranges, attendee patterns, etc.)
- **Bidirectional sync**: Support two-way synchronization with conflict resolution

---

## 14) Implementation Status

### What Exists

- Modular `src/` structure with types, config, utils, rules, actions, calendar, email, notifications, web
- ActionSpec Registry with auto-generated types (`src/actions/registry.ts`)
- Recursive Matcher with and/or/not support (`src/rules/recursive-matcher.ts`)
- Actions: makeFree, makeBusy, removeAlerts, notify, sync — all Zod-schema-based
- Notification service with statement-view nag behavior
- Template system with escaped newline support
- Notifiable type uses `kind` field with `NOTIFIABLE_KIND` constants (P5 compliance)
- 127 tests passing, `npm run check` green

### What's Missing

- **Capabilities Interface** — IO is called directly, not via injected interface
- **Job Abstraction** — Actions use `transform()` + `sideEffect()` pattern, not Jobs
- **Runner Pattern** — No centralized `processEvent()` function

---

## 15) Migration Path

### Phase 2: Introduce Capabilities Interface ⬅️ START HERE

**Goal:** Abstract action/job IO behind an injected `Capabilities` interface for testability.

Capabilities is the user-facing DSL — the operations Rules/Actions/Jobs can perform (calendar, logging). Infrastructure IO (PropertiesService for nag timestamps, Session for user identity, script properties for config storage) remains separate and will be addressed via simple DI where needed in later phases.

**Tasks:**

1. Create `src/capabilities/types.ts` with `Capabilities` interface (see §10.1)
2. Create `src/capabilities/gas.ts` with GAS implementation (see §10.2)
3. Create `test/helpers/mock-capabilities.ts` for testing
4. Thread `caps` through `applyAction()` first (smallest consumer — only calls `patchCalendarEvent`)
5. Thread `caps` through sync action (biggest payoff — calls upcoming, patch, insert, nameOf)
6. Thread `caps` through `checkAndFixCalendar()` / processor

**Implementation notes (from code review 2026-03-10):**

Current IO call sites that Capabilities will absorb:
- `src/calendar/events.ts` — wraps `Calendar.Events` (list/get/patch). Exports `patchCalendarEvent()`, `upcomingEvents()`, `getCalendarEvent()`.
- `src/actions/sync.ts` — calls `Calendar.Events?.insert()` directly in `createSyncedEvent()`, plus `patchCalendarEvent()` and `upcomingEvents()` from events.ts, plus `getCalendarName()` from templates.ts.

Current IO call sites that are **infrastructure** (NOT Capabilities — handle via simple DI later):
- `src/notifications/service.ts` — `PropertiesService` (nag timestamps), `Session.getActiveUser()` (email address), `sendEmail()`.
- `src/actions/utils.ts` — `getProperty('selfLink')` for log block links.
- `src/rules/storage.ts` — `PropertiesService` for rules JSON.
- `src/config/properties.ts` — `PropertiesService` wrapper.

Starting point: `applyAction()` in `src/actions/utils.ts`. It calls exactly one IO function (`patchCalendarEvent`), making it the smallest place to prove the pattern. Current tests (`test/actions/utils.test.ts`) use `vi.mock('../../src/calendar/events')` — the goal is to replace this with an injected `caps` parameter.

Threading path: `applyAction(action, event)` → `applyAction(action, event, caps)`. Callers:
- `src/calendar/processor.ts` (`checkAndFixCalendar`) — pass caps down
- `src/web/handlers.ts` (`doGet`) — pass caps down
- `src/entry-points.ts` — construct `gasCapabilities` and pass to processor/handlers

**Success criteria:** `applyAction` and sync can be tested with mock Capabilities, no module-level mocking of calendar functions

---

### Phase 3: Introduce Job Abstraction

**Goal:** Actions return `ActionResult` with jobs instead of using `sideEffect()`

**Tasks:**

1. Define `Job` and `ActionResult` types (see §4.1)
2. Update simple actions (makeFree, makeBusy) to return `{ updatedEvent, jobs: [] }`
3. Update sync action to return jobs instead of calling IO directly
4. Update `applyAction()` to execute jobs via Capabilities
5. Write tests for job execution

**Success criteria:** All actions return ActionResult with jobs

---

### Phase 4: Implement Runner

**Goal:** Centralize event processing logic

**Tasks:**

1. Create `src/runner/index.ts` with `processEvent()` (see §4.2)
2. Write tests with mock Capabilities
3. Update `checkAndFixCalendar()` to use Runner
4. Remove old action application code

**Success criteria:** All event processing goes through Runner

---

### Phase 5: Cleanup

**Goal:** Remove legacy code, update docs

**Tasks:**

1. Remove deprecated functions
2. Update CLAUDE.md with architecture notes
3. Review and update this refactoring plan
4. Ensure `npm run check` passes with no warnings

**Success criteria:** Clean codebase, accurate documentation
