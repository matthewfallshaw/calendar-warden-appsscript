# Refactoring Plan

## 1) Architecture at a Glance

- **Rules**: Declarative conditions/matchers + (templated) notifiables + (templated) actions.
- **Actions**: Pure transformations on events plus optional side‑effects, executed via **Jobs**.
- **Capabilities**: Providers that encapsulate system integrations (Calendar, Gmail, etc.). Provide typed helpers, template keys, and notifiable senders.
- **Runner**: Evaluates rules over candidate events, instantiates jobs, executes actions, and records audit logs.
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
  - External API calls
  - All IO isolated behind `Capabilities` interface for easy mocking

- **Test-Driven Development Required**: All implementation must be test-driven. Write tests first for pure functions, then implement. This ensures correctness and prevents regressions during migration from current synchronous architecture.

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

// Side‑effect‑free evaluation
export function evaluateMatcher(m: Matcher, e: EventWithCalendarId): boolean {
  /* unchanged */
}
```

Notes:

- **Calendar scoping** is handled at the Rule level via `calendarId: RegExp` field (see §2.2).
- **Attendees/guest safety** is handled in Actions (see §9 Sync).

#### Testing Matchers

Matchers are pure functions (no IO, no side effects) - test them directly without any GAS infrastructure. Write tests first (TDD), then implement.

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

interface ValidationError {
  path: string;
  message: string;
  code: string;
}

function validateRules(rulesData: unknown): RuleValidationResult {
  // Handle JSON parsing errors
  if (!Array.isArray(rulesData)) {
    return {
      validRules: [],
      invalidRules: [],
      parseError: 'Rules data must be an array',
    };
  }

  const validRules: Rule[] = [];
  const invalidRules: { rule: unknown; errors: ValidationError[]; index: number }[] = [];

  // Validate each rule individually to allow partial success
  rulesData.forEach((ruleData, index) => {
    const result = RuleSchema.safeParse(ruleData);

    if (result.success) {
      validRules.push(result.data);
    } else {
      const validationErrors = result.error.issues.map((issue) => ({
        path: issue.path.join('.'),
        message: issue.message,
        code: issue.code as string,
      }));

      invalidRules.push({
        rule: ruleData,
        errors: validationErrors,
        index,
      });
    }
  });

  return { validRules, invalidRules };
}
```

**Validation checks:**

- **Regex compilation**: All regex patterns (calendarId, summaryRegex, descriptionRegex) must compile successfully
- **Template validation**: Deferred to §14.1 Future Work (simple string replacement for now)
- **Diagnostics**: Each rule emits per‑rule diagnostics. Invalid rules trigger `RuleValidationError` notifiables with detailed error messages

---

## 3) Template System (Simple Implementation)

For now, templates use simple string replacement with `{{placeholder}}` syntax. Advanced template features are deferred to §14 Future Work.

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
  maxRetries?: number; // Optional retry count
  run: (caps: Capabilities) => Promise<void>;
};
```

**Example: Simple action (makeFree)**

```ts
export const makeFreeSchema = z.literal(ACTION_TYPE.makeFree).transform((): Action => {
  return (event: EventWithCalendarId): ActionResult => {
    const updatedEvent = { ...event, transparency: TRANSPARENCY.transparent };
    return {
      updatedEvent,
      jobs: [], // No async operations needed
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
          maxRetries: 2,
          run: (caps) => runSyncJob(caps, sourceEvent, targetCalId, cfg),
        })),
      };
    };
  });
```

#### Testing Actions

Actions are pure transforms that return `ActionResult` synchronously. Test the transform logic (event changes, job generation) without any GAS infrastructure. Jobs containing IO are tested separately with mock Capabilities.

### 4.2 Runner

The Runner processes matched rules, applies actions, and executes jobs:

```ts
export async function processEvent(
  event: EventWithCalendarId,
  rules: Rule[],
  caps: Capabilities
): Promise<void> {
  for (const rule of rules) {
    if (!matchesRule(event, rule)) continue;

    for (const action of rule.actions) {
      // Apply action (pure transformation + job generation)
      const result = action(event);
      event = result.updatedEvent;

      // Execute jobs (IO operations)
      for (const job of result.jobs) {
        try {
          await job.run(caps);
        } catch (e) {
          console.error(`Job ${job.label} failed:`, e);
        }
      }
    }

    if (!rule.continue) break;
  }
}
```

#### Testing Runner

The Runner uses `Capabilities` for all IO - test with mock Capabilities implementation. No GAS environment needed.

### 4.3 Registry Pattern & Type Auto-Generation

All action types are auto-generated from the registry to maintain type safety and enforce P4 (Clean Actions policy).

```ts
// src/actions/registry.ts
import { makeFreeSchema } from './make-free';
import { makeBusySchema } from './make-busy';
import { removeAlertsSchema } from './remove-alerts';
import { notifySchema } from './notify';
import { syncSchema } from './sync';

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

- Adding a new action requires changes to only two files: the action definition (`src/actions/new-action.ts`) and registry import/entry (`src/actions/registry.ts`)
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
await caps.calendar.patch(eventWithLog);

// ❌ WRONG - logs added after IO
const patched = await caps.calendar.patch(event);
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

**Correct behavior (per original design):**

(a) **Email trigger**: Send an email if at least ONE notifiable should be notified (is new OR hasn't been notified for NAG_INTERVAL_MS)
(b) **Email contents**: When email is sent, include ALL notifiables (provides complete "statement" of outstanding issues)
(c) **Timestamp updates**: Update timestamps for ALL notifiables included in the email

This ensures users get a complete picture of all outstanding issues whenever any issue needs attention.

**Current implementation bug:**

`src/notifications/service.ts` incorrectly filters notifiables and only sends those past their interval:
```ts
const notificationsToSend = pendingNotifications.filter(shouldSendNotification);
sendBatchedEmail(notificationsToSend); // BUG: Should send ALL, not just filtered
```

**Fix required (Phase 1.75):**

```ts
// Check if ANY notifiable needs sending (trigger decision)
const needsSending = pendingNotifications.some(shouldSendNotification);

if (!needsSending) {
  return; // No email needed
}

// Send ALL notifiables (statement view)
sendBatchedEmail(pendingNotifications);

// Update timestamps for ALL sent
updateNagTimestamps(pendingNotifications);
```

**Cleanup mechanism:**

`clearOldNagTimestamps()` (triggered daily) removes timestamps older than NAG_CLEANUP_INTERVAL_MS (48 hours - 2x the nag interval). This prevents unbounded growth of ScriptProperties.

---

## 7) Recurring Events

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

1. For each configured label, fetch threads; for each message, parse `data-calendar-id` and `data-event-id` from the HTML body. (Existing code)
2. Build an `ActionSpec` from the label via `EmailActionMap`.
3. Execute via the Runner (so §5 logging and §6 notifications apply uniformly).
4. On success, swap the processing label to a corresponding **done** label (e.g., `…/made-free`, `…/made-busy`). (Existing code)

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

The **sync** action demonstrates loop prevention, create/update/noop paths, correct logging flow (P1), multiple target calendars, and P5 compliance.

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
 *
 * Steps:
 * 1) Loop prevention: skip if source was created by sync
 * 2) Find existing synced event in target (by extended property)
 * 3) Build target event with transformations
 * 4) Add logs BEFORE IO
 * 5) Create or update via IO
 */
async function runSyncJob(
  caps: Capabilities,
  source: EventWithCalendarId,
  targetCalId: string,
  cfg: SyncConfig
): Promise<void> {
  // 1. Loop prevention
  if (source.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID]) {
    await caps.log({
      level: LOG_LEVEL.info,
      code: 'sync_skip_loop',
      human: `Skip sync for ${source.id}; already a sync child.`,
    });
    return;
  }

  try {
    // 2. Find existing
    const existing = await findExistingSyncedEvent(caps, source, targetCalId);

    // 3. Build target event (no logs yet)
    const targetEvent = buildSyncedEventFromSource(source, targetCalId, cfg);

    if (existing) {
      // UPDATE PATH
      targetEvent.id = existing.id;
      targetEvent.calendarId = existing.calendarId;

      if (!hasEventChanges(existing, targetEvent)) {
        // NOOP - no changes needed
        await caps.log({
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
      await caps.calendar.patch(eventWithLog);
      await caps.log({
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
      await caps.calendar.insert(eventWithLog, targetCalId);
      await caps.log({
        level: LOG_LEVEL.info,
        code: 'sync_created',
        human: `Created event in ${targetCalId}`,
      });
    }
  } catch (err) {
    await caps.log({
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
async function findExistingSyncedEvent(
  caps: Capabilities,
  source: EventWithCalendarId,
  targetCalId: string
): Promise<EventWithCalendarId | null> {
  try {
    const events = await caps.calendar.upcoming(targetCalId);
    return (
      events.find((e) => e.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID] === source.id) ??
      null
    );
  } catch (err) {
    await caps.log({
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
  maxRetries?: number;
  run: (caps: Capabilities) => Promise<void>;
};

// Capabilities interface (minimal facade for Actions)
export interface Capabilities {
  calendar: {
    upcoming(calendarId: string): Promise<EventWithCalendarId[]>;
    patch(event: EventWithCalendarId): Promise<EventWithCalendarId>;
    insert(event: EventWithCalendarId, calendarId: string): Promise<EventWithCalendarId>;
    nameOf(calendarId: string): string;
  };
  log(entry: LogEntry): Promise<void>;
}

export type LogEntry = {
  level: LogLevel;
  code: string;
  human: string;
  meta?: Record<string, unknown>;
};

export type LogLevel = (typeof LOG_LEVEL)[keyof typeof LOG_LEVEL];
```

### 10.2 Example GAS Implementation

```ts
// Example Capabilities implementation for Google Apps Script
const gasCapabilities: Capabilities = {
  calendar: {
    upcoming: async (calId) => {
      const events = Calendar.Events.list(calId, {
        timeMin: new Date().toISOString(),
        maxResults: 50,
        singleEvents: true,
      });
      return events.items?.map((e) => ({ ...e, calendarId: calId })) || [];
    },

    patch: async (event) => {
      const patched = Calendar.Events.patch(
        event,
        event.calendarId,
        event.id,
        { sendUpdates: 'none' } // Guest safety
      );
      return { ...patched, calendarId: event.calendarId };
    },

    insert: async (event, calId) => {
      const created = Calendar.Events.insert(
        event,
        calId,
        { sendUpdates: 'none' } // Guest safety
      );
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

  log: async (entry) => {
    console.log(`[${entry.level}] ${entry.code}: ${entry.human}`);
    if (entry.meta) {
      console.log('  meta:', entry.meta);
    }
  },
};
```

---

## 11) Policies

**P1. Dual logging required**
Every event mutation (including sync creates) must update both that event's (a) `calendarWarden.log` extended property; and (b) description log block. _(Suggested: regenerate description log block on each change to the extended property.)_

**P2. Errors must surface as notifications**
Any runtime failure must trigger a `Notifiable` that is sent to the user via our nags system. (Obviously not possible for errors that break the notification system.)

**P3. Notifications must identify the sender**
Every notification must include a signature block identifying CalendarWarden and linking to the GAS project page.

**P4. Clean Actions**
Implementing new Actions should require changes to only the new Action definition in src/actions/, and registering that action in src/actions/registry.ts. All other code locations should _build_ what they need from `ACTION_REGISTRY`, instead of requiring future developers to find other locations they need to register their new action.

**P5. No magic strings**

Use constants/enums for all string literals that appear in type definitions or comparisons.

Bad:

```ts
// Magic string in comparison
if (action.kind === 'removeAlerts') { ... }

// Magic strings in code
await caps.log({
  level: 'info',
  code: 'sync_created',
  ...
});
```

Good:

```ts
// Define constants
export const ACTION_TYPE = {
  makeFree: 'makeFree',
  makeBusy: 'makeBusy',
  removeAlerts: 'removeAlerts',
  notify: 'notify',
  sync: 'sync',
} as const;

export const LOG_LEVEL = {
  info: 'info',
  warn: 'warn',
  error: 'error',
} as const;

// Use constants
if (action.kind === ACTION_TYPE.removeAlerts) { ... }

await caps.log({
  level: LOG_LEVEL.info,
  code: 'sync_created',
  ...
});
```

**P6. Test-Driven Development Required**

All implementation must follow TDD practices:

- Write tests FIRST for all pure functions (matchers, actions, templates, etc.)
- Test job logic with mock Capabilities before implementation
- Achieve 100% coverage for pure functions
- Keep integration tests minimal (GAS IO testing is painful)

**Rationale**: Testing IO in Google Apps Script is slow, brittle, and quota-limited. The architecture enables fast, reliable testing by separating pure logic from IO. TDD ensures correctness and prevents regressions during migration from the current synchronous architecture.

**P7. Replace, then prune**

Don't delete something because you intend to replace it. Replace it, then delete.
Don't delete something because you intend to talk to me about it. Talk to me, then delete.

---

## 12) Testing Strategy & TDD Approach

### Why TDD for Migration

**Testing IO in Google Apps Script is Not Fun.** GAS tests are slow, require authentication, hit quotas, and are brittle. The architecture solves this by separating pure logic from IO, enabling comprehensive testing without GAS infrastructure.

### Testing Layers

**1. Pure Functions (Fast, No Mocks)**

- Matcher evaluation: `evaluateMatcher(matcher, event) => boolean`
- Action transforms: `action(event) => ActionResult`
- Template processing: `processTemplate(template, context) => string`
- Log building: `addEventLog(event, message) => event`
- Schema validation and parsing

**100% test coverage required for pure functions before implementation.**

**2. Job Logic (Mock Capabilities)**

- Sync jobs (create/update/noop/loop prevention)
- Notification jobs
- Any IO-heavy logic

Test with mock `Capabilities` interface - no real Calendar API calls. Verify all paths including error handling.

**3. Integration Tests (Minimal)**

- GAS entry points (`checkAndFixCalendar`, `doGet`)
- Capabilities implementation wiring
- Only test that components connect correctly - business logic tested in layers 1 & 2

**Keep integration tests minimal** - they're slow and painful to maintain.

### TDD Workflow

1. **Write tests first** for pure functions and transformations
2. **Watch them fail** (red)
3. **Implement** to make tests pass (green)
4. **Refactor** with confidence (tests protect you)
5. **Repeat** for each component

### Test Coverage Requirements

- **Pure functions**: 100% coverage, tested before implementation
- **Jobs with mock Capabilities**: All paths (success, failure, idempotent)
- **Integration**: Minimal - just wiring verification

### Benefits of Testing Approach

- **Fast**: Pure function tests run in milliseconds
- **Reliable**: No quota limits, network issues, or authentication failures
- **Local**: Develop and test without deploying to GAS
- **Debuggable**: Standard Node.js debugging tools work
- **CI-friendly**: Run full test suite on every commit

**Implementation detail**: Keep acceptance tests and broader test suites in `/docs/testing.md`.

---

## 13) Developer Notes & GAS Constraints

Implementation detail. Move GAS‑specific tips (CacheService, retries, quotas) to `/docs/gas-notes.md`.

---

## 14) Future Work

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

## 15) Implementation Status

### Current Architecture (As of Verification)

**What Exists Today:**

✅ **ActionSpec Registry System**

- Location: `src/actions/registry.ts`
- Auto-generated types: `ActionType`, `ACTION_TYPE`, `ActionSchema`
- All action schemas properly registered (makeFree, makeBusy, removeAlerts, notify, sync)
- Complies with P4 (Clean Actions) and P5 (No magic strings)

✅ **Recursive Matcher System**

- Location: `src/types/rules.ts`, `src/rules/recursive-matcher.ts`
- Types: `PrimitiveMatcher`, `RecursiveMatcher` with and/or/not support
- Function: `evaluateRecursiveMatcher()` correctly handles boolean logic

✅ **Basic Actions**

- makeFree, makeBusy, removeAlerts all implemented
- Use Zod schemas transforming config → Action

✅ **Advanced Actions**

- Notify action: `src/actions/notify.ts` with template support
- Sync action: `src/actions/sync.ts` with Extended Properties tracking and loop prevention

✅ **Notification Service**

- Location: `src/notifications/service.ts`
- Batching, nag interval tracking, email grouping by type
- Integration with `addNotification()`

**Current Architecture is SYNCHRONOUS:**

- Uses `applyAction(event, action) => Report` pattern
- Actions have `transform()` returning modified event
- Optional `sideEffect()` runs immediately (synchronous)
- No Job abstraction - IO happens inline

### Target Architecture

**What is Required:**

🔄 **Async Action Pattern**

- Actions return `ActionResult` with `updatedEvent` + `jobs[]`
- Jobs defer IO: `{ label, maxRetries?, run: (caps) => Promise<void> }`
- Runner executes jobs asynchronously with error handling

🔄 **Capabilities Interface**

- Facade for all IO: Calendar API, logging, notifications
- Enables testing with mock implementations
- No direct GAS API calls in business logic

🔄 **Runner Pattern**

- `processEvent(event, rules, caps)` orchestrates flow
- Applies actions (pure transforms)
- Executes jobs (async IO)
- Handles continue/stop logic

### Critical Bugs Found

✅ **Rule Validation Notifiables Not Sent** (Policy P2 Violation) - FIXED

- Location: `src/calendar/processor.ts:22`
- Status: Fixed - notifiables are now sent to users
- Fix date: 2025-11-05

✅ **Sync Action Logging Violations** (Policy P1 Violation) - FIXED

- Location: `src/actions/sync.ts:139-143, 157-159`
- Status: Fixed - logs now added BEFORE all IO operations
- Fix date: 2025-11-05
- Tests: Added comprehensive sync action tests (7 new tests)

### Other Issues Found

✅ **Deep Equality Check Using JSON.stringify** - FIXED

- Location: `src/actions/sync.ts:248`
- Status: Fixed - now uses `fast-deep-equal` library
- Fix date: 2025-11-05
- Note: Reviewed all JSON.stringify usages in codebase - all others are legitimate (serialization/display)

✅ **Confusing Variable Naming** - FIXED

- Location: `src/calendar/processor.ts:27`
- Status: Fixed - renamed `processedEvent` to `currentEvent`
- Fix date: 2025-11-05

### Test Status

**Actual Test Results (as of 2025-11-05):**

- ✅ 73 passing tests (all passing!)
- Test files: 7 passed (added test/actions/sync.test.ts)
- Added test helpers: `test/helpers/factories.ts`, `test/helpers/mocks.ts`
- Current tests use real GAS APIs (slow, brittle) - needs Phase 2 refactoring

**Test Requirements:**

- Pure function tests (fast, no mocks)
- Job tests with mock Capabilities
- Minimal integration tests
- TDD workflow for all new code

### Migration Complexity

**Medium Effort - Not a Rewrite:**

- Core abstractions (ActionSpec registry, matchers, actions) exist and work well
- Need to refactor from synchronous `applyAction()` to async Jobs/Runner pattern
- Need to introduce Capabilities interface for IO abstraction
- Need to write tests FIRST for new patterns (TDD)

---

## 16) Migration Path from Current Implementation

### Overview

The current implementation uses a **synchronous action model** where actions directly mutate events and perform IO. The target uses an **async job model** where actions return pure transforms plus deferred IO jobs. This migration can be done incrementally without a big-bang rewrite.

### Phase 1: Fix Critical Bug (Immediate) - ✅ COMPLETED

**Goal:** Fix rule validation notifiables not being sent

**Status:** COMPLETED 2025-11-05

**Tasks:**

1. ✅ In `src/calendar/processor.ts`, after line 19 - added notifiable sending
2. ✅ Tests passing (66/66)
3. ✅ All test suite passing

### Phase 1.5: Fix P1 Logging Violations (Immediate) - ✅ COMPLETED

**Goal:** Fix sync action logging to comply with Policy P1

**Status:** COMPLETED 2025-11-05

**Tasks:**

1. ✅ Write failing tests first (TDD approach)
   - Created `test/actions/sync.test.ts` with 7 comprehensive tests
   - Tests verify P1 policy: logs added before IO operations
   - Created reusable test helpers in `test/helpers/`

2. ✅ Fix `updateSyncedEvent()` in `src/actions/sync.ts:139-143`
   - Moved `addEventLog()` call BEFORE `patchCalendarEvent()`
   - Logs now persist correctly

3. ✅ Fix `createSyncedEvent()` in `src/actions/sync.ts:157-159`
   - Moved `addEventLog()` call BEFORE `Calendar.Events.insert()`
   - Logs now persist correctly

4. ✅ Replace `JSON.stringify()` comparison with `fast-deep-equal` (line 248)
   - Now uses `isEqual()` from `fast-deep-equal` library
   - Reviewed all codebase JSON.stringify usages - all others legitimate

5. ✅ Fix confusing variable naming in `src/calendar/processor.ts:27`
   - Renamed `processedEvent` → `currentEvent`

6. ✅ Run full test suite to verify fixes
   - All 73 tests passing
   - Lint, format, type-check all pass

### Phase 1.75: Test Architecture & Coverage (Pre-Phase 2) - 🔄 IN PROGRESS

**Goal:** Establish clean test patterns and cover untested code we're keeping before introducing Capabilities interface

**Status:** IN PROGRESS 2025-11-05

**Why This Phase:** Testing pure business logic now (with current GAS mock patterns) prevents rework later. Once we have good test coverage, migrating to Capabilities-based mocking will be straightforward. Testing untested code after changing the architecture would be wasteful.

#### Part A: Fix Test Architecture Anti-Patterns

These fixes establish patterns all future tests will follow.

**A1. Refactor web/handlers.test.ts (currently over-mocked)**

Current problems:
- Mocks 8 different modules
- Tests implementation (which functions called) not behavior (actual responses)
- Brittle - breaks when refactoring internals

Fix approach:
- Mock only IO boundary (Calendar API, PropertiesService)
- Let validation, action creation, and processing run for real
- Test actual HTML response content and error messages
- Remove `expect(functionName).toHaveBeenCalledWith(...)` assertions

**A2. Improve processor.test.ts coverage**

Current problems:
- Only 4 test cases for core module
- Missing: rule `continue` behavior, multiple rules, error paths

Fix approach:
- Add tests for rule `continue` flag (stop vs keep processing)
- Test multiple rules applying to same event
- Test rule evaluation order
- Mock only Calendar API

**A3. Consolidate duplicate mock setup**

Current problem:
- `test/actions/sync.test.ts` duplicates 20 lines of mock code that exists in `test/helpers/mocks.ts`

Fix approach:
- Update sync.test.ts to use `mockActionUtils()` from helpers
- Document helper usage patterns in test/helpers/README.md (create)

#### Part B: Align Type Definitions with Plan

**B1. Fix Notifiable type definition (P5 compliance)**

Current state (src/types/rules.ts:28):
```ts
export interface Notifiable {
  type: 'jsonParseError' | 'ruleValidationError' | 'eventNotification'; // Wrong field name
  id: string;
  message: string;
  details?: string;
  // Missing: timestamp field
}
```

Target state (per §6):
```ts
// Add constants (P5 compliance)
export const NOTIFIABLE_KIND = {
  jsonParseError: 'jsonParseError',
  ruleValidationError: 'ruleValidationError',
  eventNotification: 'eventNotification',
} as const;

export type NotifiableKind = (typeof NOTIFIABLE_KIND)[keyof typeof NOTIFIABLE_KIND];

export interface Notifiable {
  kind: NotifiableKind; // Renamed from 'type'
  id: string;
  message: string;
  details?: string;
  timestamp: Date; // Added
}
```

Updates required:
- src/types/rules.ts: Add constants, rename field, add timestamp
- src/notifications/service.ts: Use `kind` instead of `type`
- src/rules/schema.ts: Use NOTIFIABLE_KIND constants when creating notifiables
- Update all code creating Notifiables to include timestamp

#### Part C: Test Untested Pure Functions

These are pure business logic with ZERO test coverage. Must be tested before Phase 2.

**C1. Test recursive matcher (CRITICAL - 0% coverage)**

File: Create `test/rules/recursive-matcher.test.ts`

Test cases required:
- Primitive matchers: summaryRegex, descriptionRegex, transparency
- AND logic: all conditions must match
- OR logic: any condition matches
- NOT logic: inverts result
- Complex nesting: AND inside OR, NOT inside AND, etc.
- Edge cases: empty matchers, null/undefined fields

Estimated: 15-20 test cases

**C2. Test template processing (HIGH PRIORITY - 0% coverage)**

File: Create `test/utils/templates.test.ts`

Current implementation (`src/utils/templates.ts`):
```ts
export function processTemplate(template: string, context: Record<string, string>): string {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;
  return template.replace(regex, (match, key) => {
    return context.hasOwnProperty(key) ? context[key] : match;
  });
}
```

Missing feature (per §3): Escaped newline support `\\n` → `\n`

Test cases required:
- Variable substitution: `{{event.summary}}` → actual value
- Nested keys: `{{calendar.source.name}}` → actual value
- Missing keys: `{{unknown.key}}` → unchanged placeholder
- Empty context values: `{{event.summary}}` with empty string
- Multiple substitutions in one template
- **NEW**: Escaped newlines: `First line\\nSecond line` → actual newline
- Malformed templates: `{{unclosed`, `no-braces`

Implementation task:
- Add newline conversion to processTemplate: `result.replace(/\\n/g, '\n')`

**C3. Improve getCalendarName() implementation (REQUIRED)**

Current stub (`src/utils/templates.ts:15`):
```ts
export function getCalendarName(calendarId: string): string {
  // For now, just return the calendar ID
  // In the future, this could lookup actual calendar names
  return calendarId;
}
```

Target implementation:
```ts
export function getCalendarName(calendarId: string): string {
  try {
    const calendar = Calendar.CalendarList.get(calendarId);
    return calendar.summary || calendarId;
  } catch (error) {
    console.warn(`Could not fetch calendar name for ${calendarId}:`, error);
    return calendarId; // Fallback to ID on error
  }
}
```

Test cases required:
- Successful lookup returns calendar name
- Failed lookup returns calendar ID
- Caching behavior (if implemented)

Note: This function performs IO, so tests will need to mock Calendar.CalendarList.get

**C4. Test and fix notification service (CRITICAL - 0% coverage + bug)**

File: Create `test/notifications/service.test.ts`

Current implementation (`src/notifications/service.ts`) has a bug (see §6.1):
- Currently: filters notifiables and sends only those past interval
- Correct: send ALL notifiables if ANY needs sending (statement view)

Test cases required (write FIRST per TDD):
- `addNotification()`: adds to pending queue
- `processBatchedNotifications()`: triggers email when ANY notifiable needs sending
- **Statement view**: when triggered, sends ALL notifiables (not just filtered ones)
- **Timestamp updates**: updates timestamps for ALL sent notifiables
- Nag interval: no email if all notifiables were sent recently
- Nag interval: email sent when at least one notifiable is past interval
- Grouping: multiple notification kinds grouped correctly in email
- Empty queue: no email sent
- Email formatting: CalendarWarden signature added (P3 compliance)
- Error handling: email send failure doesn't break system

Fix implementation:
```ts
// BEFORE (incorrect):
const notificationsToSend = pendingNotifications.filter(shouldSendNotification);
if (notificationsToSend.length === 0) return;
sendBatchedEmail(notificationsToSend);
updateNagTimestamps(notificationsToSend);

// AFTER (correct):
const needsSending = pendingNotifications.some(shouldSendNotification);
if (!needsSending) return;
sendBatchedEmail(pendingNotifications); // ALL notifiables
updateNagTimestamps(pendingNotifications); // ALL timestamps
```

Note: Will need to mock PropertiesService, sendEmail

Estimated: 12-15 test cases

**C5. Test notification cleanup (coverage needed)**

File: Add tests to `test/notifications/service.test.ts` or create `test/notifications/cleanup.test.ts`

Current implementation (`src/notifications/cleanup.ts:clearOldNagTimestamps()`):
- Removes nag timestamps older than NAG_CLEANUP_INTERVAL_MS
- Prevents unbounded growth of ScriptProperties

Test cases required:
- Deletes timestamps older than cleanup interval
- Keeps timestamps newer than cleanup interval
- Only touches properties with NAG_PROPERTY_PREFIX (`nag-`)
- Handles empty properties
- Handles properties with non-numeric values

Note: Will need to mock PropertiesService

Estimated: 5-6 test cases

#### Part D: Expand Test Infrastructure

**D1. Expand test factories (test/helpers/factories.ts)**

Add missing factories for untested code:
```ts
export function createMockRule(overrides?: Partial<Rule>): Rule;
export function createMockMatcher(overrides?: Partial<RecursiveMatcher>): RecursiveMatcher;
export function createTemplateContext(overrides?: Record<string, string>): Record<string, string>;
export function createNotifiable(overrides?: Partial<Notifiable>): Notifiable;
```

**D2. Create mock Capabilities structure (future-proofing)**

File: Create `test/helpers/capabilities.ts`

Even though Capabilities interface doesn't exist yet, create the mock structure now:
```ts
// Mock structure aligned with Phase 2 Capabilities interface (§10.1)
export function createMockCapabilities(overrides?: Partial<Capabilities>) {
  return {
    calendar: {
      upcoming: vi.fn().mockResolvedValue([]),
      patch: vi.fn((event) => Promise.resolve(event)),
      insert: vi.fn((event) => Promise.resolve({ ...event, id: 'new-id' })),
      nameOf: vi.fn((id) => id),
    },
    log: vi.fn(),
    ...overrides,
  };
}
```

Benefit: When Phase 2 implements Capabilities interface, test infrastructure is ready.

**D3. Document test patterns**

File: Create `test/helpers/README.md`

Document:
- When to use each factory
- When to use centralized mocks vs inline mocks
- Test structure standards (describe blocks, beforeEach usage)
- Examples of good vs bad test patterns

**D4. Clarify test/setup.ts TODO**

Current confusing TODO:
```ts
/* TODO: Isn't **all of this** already done by the @types/google-apps-script package? Why are we
doing this work? */
```

Replace with clarifying comment:
```ts
// Mock Google Apps Script runtime globals for testing
// Note: @types/google-apps-script provides TYPE definitions only
//       This file provides RUNTIME mock implementations for tests
// After Phase 2 (Capabilities), most tests will use mock Capabilities instead
```

#### Success Criteria

- ✅ All 73+ tests passing (added ~40-50 new tests)
- ✅ Test coverage: recursive matcher 100%, templates 100%, notifications 100%, cleanup 100%
- ✅ No duplicated mock setup across test files
- ✅ Notifiable type aligned with plan (kind field, timestamp, constants)
- ✅ Template system supports escaped newlines (`\\n` → actual newline)
- ✅ getCalendarName() looks up actual calendar names via Calendar.CalendarList.get
- ✅ **Nags statement view bug fixed**: sends ALL notifiables when ANY needs sending
- ✅ web/handlers.test.ts tests behavior not implementation
- ✅ processor.test.ts has comprehensive coverage (continue flag, multiple rules)
- ✅ Test infrastructure ready for Phase 2 (mock Capabilities structure exists)
- ✅ npm run check passes with no warnings

**Result:** Solid foundation for Phase 2. All pure business logic tested, critical nags bug fixed, test patterns clean, ready for Capabilities-based testing.

### Phase 2: Introduce Capabilities Interface

**Goal:** Abstract IO operations for testability

**Tasks:**

1. Create `src/capabilities/types.ts` with `Capabilities` interface (see §10.1)
2. Implement `src/capabilities/gas-impl.ts` with real GAS API calls
3. Create `src/capabilities/mock-impl.ts` for testing
4. Update existing code to receive `caps: Capabilities` parameter
5. Keep current synchronous flow - just wrap IO operations

**Testing:** Write tests for Capabilities implementations using TDD

### Phase 3: Add Job Abstraction (No Breaking Changes)

**Goal:** Introduce Job type alongside existing side effects

**Tasks:**

1. Create `src/actions/types.ts` with `Job` type (see §4.1)
2. Update `ActionResult` to include optional `jobs: Job[]` field
3. Modify existing actions to return empty jobs arrays (backward compatible)
4. Update `applyAction()` to execute jobs if present (fall back to side effects)
5. Write tests for job execution with mock Capabilities

**Testing:** TDD - write job execution tests first

### Phase 4: Migrate Actions to Job Pattern

**Goal:** Convert actions from side effects to jobs

**Tasks:**

1. Start with simple action (e.g., makeFree) - write tests first
2. Convert notify action to return notification job
3. Verify sync action already uses job-like pattern
4. Remove `sideEffect` from Action interface once all migrated
5. Update all action tests to verify job generation

**Testing:** Write tests for each action's job generation before implementation

### Phase 5: Implement Runner Pattern

**Goal:** Centralize event processing logic

**Tasks:**

1. Create `src/runner/process-event.ts` with `processEvent()` (see §4.2)
2. Write tests with mock Capabilities first (TDD)
3. Update `checkAndFixCalendar()` to use Runner
4. Remove old `applyAction()` function
5. Verify all tests pass

**Testing:** TDD - write Runner tests with mocks first

### Phase 6: Cleanup and Documentation

**Goal:** Remove legacy code, update docs

**Tasks:**

1. Remove `applyAction()` from `src/actions/utils.ts`
2. Update `CLAUDE.md` with architecture notes
3. Add `/docs/testing.md` with test examples and patterns
4. Run `npm run check` - address all warnings
5. Update this refactoring plan with "COMPLETED" status

### Risk Mitigation

- **Test coverage:** Write tests FIRST (TDD) for each phase
- **Incremental:** Each phase is deployable and backward compatible
- **Rollback:** Keep old code until new code is tested and deployed
- **User impact:** Phase 1 (bug fix) provides immediate user value
