# Refactoring Plan v2.4

## 1) Architecture at a Glance

- **Rules**: Declarative conditions/matchers + (templated) notifiables + (templated) actions.
- **Actions**: Pure transformations on events plus optional side‑effects, executed via **Jobs**.
- **Capabilities**: Providers that encapsulate system integrations (Calendar, Gmail, etc.). Provide typed helpers, template keys, and notifiable senders.
- **Runner**: Evaluates rules over candidate events, instantiates jobs, executes actions, and records audit logs.
- **No hardcoded rules**: _All_ event changes and notifications are triggered by **Rules**.

---

## 2) Rules & Matchers

### 2.1 Matcher Model

```ts
// Primitive fields only — keep this simple for now.
export type PrimitiveMatcher = {
  summaryRegex?: RegExp;
  descriptionRegex?: RegExp;
  transparency?: 'transparent' | 'opaque';
};

export type Matcher = PrimitiveMatcher | { and: Matcher[] } | { or: Matcher[] } | { not: Matcher };

// Side‑effect‑free evaluation
export function evaluateMatcher(m: Matcher, e: EventWithCalendarId): boolean {
  /* unchanged */
}
```

Notes:

- **Calendar scoping** remains outside the matcher (see Calendar Scoping section).
- **Attendees/guest safety** is handled in Actions (see §10 Sync).

### 2.2 Rule Schema

```ts
export type Rule = {
  name: string;
  matcher: Matcher;
  actions: ActionSpec[];
  notifiables?: NotifiableSpec[];
  continue?: boolean; // default true
};
```

### 2.3 Ruleset Validation & Template Safety

- **Regex compilation**: All regex patterns must compile successfully.
- **Template validation**: Every template in actions and notifiables is validated against the available TemplateContext keys (§3).
- **Diagnostics**: Each rule emits per‑rule diagnostics. Invalid rules are not executed; instead, an `RuleValidationError` notifiable is triggered.

---

## 3) Template System

TODO: Move this to Future work. In Sync actions, `summaryTemplate` & `descriptionTemplate` should be implemented first as simple strings that replace `summary` and `description`.

### 3.1 Template Context

The Runner builds a `TemplateContext` per evaluation/execution, merging core keys with Action/Capability contributed generators.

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
    transparency?: 'opaque' | 'transparent';
    attendees?: string[];
    isAllDay?: boolean;
  };
  now: string; // ISO timestamp
};
```

**Extensibility**: Each Action may expose `templateGenerators(ctx0) => Partial<TemplateContext>` to add derived keys (for example, `event.durationMinutes`, `sync.sourceId`). Generators run before compiling templates used by that action or its notifiables.

### 3.2 Template Validation Workflow

- `validateTemplateString` ensures all placeholders exist in the context.
- `validateRuleTemplates` runs the action’s `templateGenerators` first, then validates every template in the rule (actions and notifiables). Blocks execution on failure and triggers an `RuleValidationError` notifiable.

---

## 4) Actions & Jobs

### 4.1 Action Contract

```ts
export type ActionSpec = {
  kind: ActionKind; // e.g., 'makeFree', 'makeBusy', 'sync', 'delete'
  params?: unknown; // discriminated by ActionKind
};

export type ActionResult = {
  event: CalendarEvent; // final state
  logLines?: string[]; // for description block (see §5)
};
```

### 4.2 Jobs & Runner

- For each `ActionSpec` in each matched `(rule, event)`, create one Job.
- Attach audit logs described in §5.

**GAS Runner implementation:**

```ts
export function runJobs(jobs: Job[]): void {
  for (const job of jobs) {
    try {
      job.run();
    } catch (e) {
      logJob(job, 'job_failed', { error: String(e) });
    }
  }
}
```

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

Utilities:

- `addEventLog(event, entries)` appends to extended properties and updates the description block.
- `updateDescriptionLogBlock(event, newLines)` locates and rewrites the block via `LOG_BLOCK_PATTERN = /\[\[ Calendar Warden actions:(.*)\]\]/s`. (Don't try to parse and update the content of the log block. If it exists, replace it whole; if it doesn't exist, append it.)

**Policy link**: All mutating actions must write both logs (see Policy P1 in §7).

---

## 6) Notifications & Notifiables

`Notifiable`s are message _items_. `Notifiable`s are collected and sent in a single message (email), grouped by kind, via the existing **nags** system.

```ts
interface Notifiable {
  kind: 'jsonParseError' | 'ruleValidationError' | 'eventNotification';
  id: string; // stable id for nags
  message: string; // subject/summary
  timestamp: Date;
}
```

Helper: `getCalendarWardenSignature()` appends the sig block with a link to the GAS project page to messages.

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
     "potentialAction": [{
       "@type": "HttpActionHandler",
       "name": "Make Free",
       "handler": {
         "@type": "HttpActionHandler",
         "url": "https://script.google.com/...?calendarId={{calendarId}}&eventId={{eventId}}&action=makeFree"
       }
     }, {
       "@type": "HttpActionHandler",
       "name": "Make Busy",
       "handler": {
         "@type": "HttpActionHandler",
         "url": "https://script.google.com/...?calendarId={{calendarId}}&eventId={{eventId}}&action=makeBusy"
       }
     }]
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
       return ContentService.createTextOutput('Unauthorized').setMimeType(ContentService.MimeType.TEXT);
     }

     // 2. Parse action parameters from URL query string and request body
     const params = parseActionParams(request);

     // 3. Execute action via Runner
     const result = executeAction(params);

     // 4. Return appropriate HTTP status code:
     //    - 200: Success
     //    - 400/401/404: Permanent failure (user notified)
     //    - 408: Temporary failure (Google will retry)
     return ContentService
       .createTextOutput(JSON.stringify(result))
       .setMimeType(ContentService.MimeType.JSON);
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

The **sync** action demonstrates loop prevention via extended props, create/update/noop paths, and structured logging.

_Guest & invitation safety_ (default):

- **Do not copy attendees** to the target event by default.
- Use Calendar API with `sendUpdates='none'` on inserts/patches to suppress invites.
- Copy removed attendee info into the **description** for reference.

```ts
// actions/sync.ts
import { z } from 'zod';

// Extended property keys used to track sync origin
export const SYNC_SOURCE_EVENT_ID = 'calendarWarden.sourceEventId';
export const SYNC_SOURCE_CALENDAR_ID = 'calendarWarden.sourceCalendarId';
// TODO: Recurring events not implemented here. Should be included in actual implementation.
export const SYNC_SOURCE_RECURRING_EVENT_ID = 'calendarWarden.sourceRecurringEventId';

/**
 * Zod schema that parses raw config and produces an Action.
 * The Action returns a sync Job for the provided source event.
 */
export const syncSchema = z
  .object({
    type: z.literal(ACTION_TYPE.sync),
    targetCalendarIds: z.array(z.string().min(1, 'Target calendar ID is required')),
    summaryTemplate: z.string().optional(),
    descriptionTemplate: z.string().optional(),
    eventLogTemplate: z.string(),
  })
  .transform((cfg): Action => {
    return (sourceEvent: EventWithCalendarId) => {
      return {
        updatedEvent: sourceEvent, // sync doesn't mutate source
        jobs: [
          {
            label: ACTION_TYPE.sync,
            maxRetries: 2,
            run: (caps) => runSyncJob(caps, sourceEvent, cfg),
          },
        ],
      };
    };
  });

/**
 * Execute a sync for one source event into a target calendar.
 *
 * Steps:
 * 1) Loop-prevention: skip if the source was created by sync.
 * 2) Find an existing synced event in target (by extended property).
 * 3) Create or update target event based on source; add sync log.
 */
export async function runSyncJob(
  caps: Capabilities,
  source: EventWithCalendarId,
  cfg: SyncConfig
): Promise<void> {
  if (source.extendedProperties?.private?.[SYNC_SOURCE_EVENT_ID]) {
    await caps.log({
      level: 'info', // TODO: P5 violation
      code: 'sync_skip_loop',
      human: `Skip sync for ${source.id}; already a sync child.`,
    });
    return;
  }

  try {
    const existing = await findExistingSyncedEvent(caps, source, cfg.targetCalendarId);

    if (existing) {
      /* TODO:
      `buildSyncedEventFromSource` needs a clear responsibility. Is it going to properly create
      logs (per P1)? Then it needs to know whether it's an update or a create. Seems very ugly if
      it adds logs assuming that it's a create, then we later alter those logs to make them no
      longer lie.
      */
      const updated = buildSyncedEventFromSource(source, cfg);
      updated.id = existing.id;
      updated.calendarId = existing.calendarId;

      if (hasEventChanges(existing, updated)) {
        // TODO: updated should be properly updated before IO (patch), including logs
        const patched = await caps.calendar.patch(updated);
        const logMsg = renderSyncLog(caps, source, cfg);
        addEventLog(patched, logMsg); // TODO: seems wrong - ….calendar.patch is the IO op
        await caps.log({
          level: 'info', // TODO: P5 violation
          code: 'sync_updated',
          human: `Updated ${existing.id} in ${cfg.targetCalendarId}`,
        });
      } else {
        await caps.log({
          level: 'info', // TODO: P5 violation
          code: 'sync_noop',
          human: `No changes for ${existing.id} in ${cfg.targetCalendarId}`,
        });
      }
    } else {
      const newEvent = buildSyncedEventFromSource(source, cfg);
      const created = await caps.calendar.insert(newEvent, cfg.targetCalendarId);
      const logMsg = renderSyncLog(caps, source, cfg);
      addEventLog(created, logMsg);
      await caps.log({
        level: 'info', // TODO: P5 violation
        code: 'sync_created',
        human: `Created ${created.id} in ${cfg.targetCalendarId}`,
      });
    }
  } catch (err) {
    await caps.log({
      level: 'error', // TODO: P5 violation
      code: 'sync_failed',
      human: `Failed to sync ${source.id} → ${cfg.targetCalendarId}`,
      meta: { err: String(err) },
    });
  }
}

/** Lookup existing target event that was created by a previous sync. */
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
      level: 'warn',
      code: 'sync_existing_lookup_failed',
      human: `Lookup failed in ${targetCalId}`,
      meta: { err: String(err) },
    });
    return null;
  }
}

/** Render a human log line for the target event after sync. */
function renderSyncLog(caps: Capabilities, source: EventWithCalendarId, cfg: SyncConfig): string {
  if (cfg.eventLogTemplate) {
    const ctx = buildSyncContext(caps, source, cfg);
    return processTemplate(cfg.eventLogTemplate, ctx);
  }
  return `synced to ${caps.calendar.nameOf(cfg.targetCalendarId)}`;
}
```

```ts
// actions/sync.ts (helpers)

/** Build a template context for sync log/field transforms. */
function buildSyncContext(
  caps: Capabilities,
  event: EventWithCalendarId,
  cfg: SyncConfig
): Record<string, string> {
  return {
    'event.summary': event.summary || '',
    'event.description': event.description || '',
    'event.location': event.location || '',
    'event.status': event.status || '',
    'event.transparency': event.transparency || '',
    'calendar.source.name': caps.calendar.nameOf(event.calendarId),
    'calendar.target.name': caps.calendar.nameOf(cfg.targetCalendarId),
    'calendar.target.id': cfg.targetCalendarId,
  };
}

/**
 * Build the target event from a source event, applying excludes and
 * text transforms, and stamping sync tracking extended properties.
 */
function buildSyncedEventFromSource(
  source: EventWithCalendarId,
  cfg: SyncConfig
): EventWithCalendarId {
  const synced: any = {
    ...source,
    id: undefined,
    calendarId: undefined,
    htmlLink: undefined,
    iCalUID: undefined,
  };

  if (cfg.excludeFields) {
    for (const field of cfg.excludeFields) {
      synced[field] = undefined;
    }
  }

  if (cfg.summaryTransform && source.summary) {
    const ctx = buildSyncContext({ calendar: { nameOf: (id: string) => id } } as any, source, cfg); // minimal ctx
    synced.summary = processTemplate(cfg.summaryTransform, ctx);
  }

  if (cfg.descriptionTransform) {
    const ctx = buildSyncContext({ calendar: { nameOf: (id: string) => id } } as any, source, cfg);
    synced.description = processTemplate(cfg.descriptionTransform, ctx);
  }

  if (!synced.extendedProperties) synced.extendedProperties = { private: {} };
  if (!synced.extendedProperties.private) synced.extendedProperties.private = {};
  synced.extendedProperties.private[SYNC_SOURCE_EVENT_ID] = source.id;
  synced.extendedProperties.private[SYNC_SOURCE_CALENDAR_ID] = source.calendarId;

  return synced as EventWithCalendarId;
}

/**
 * Detect meaningful changes between two events.
 *
 * TODO: replace JSON stringify with a deterministic deep compare helper
 * (e.g., deterministicStringify or lodash isEqual wrapper).
 */
function hasEventChanges(oldE: EventWithCalendarId, newE: EventWithCalendarId): boolean {
  const fields: Array<keyof EventWithCalendarId | string> = [
    'summary',
    'description',
    'location',
    'start',
    'end',
    'transparency',
    'status',
    'reminders',
  ];
  for (const f of fields) {
    const a = (oldE as any)[f];
    const b = (newE as any)[f];
    if (JSON.stringify(a) !== JSON.stringify(b)) return true;
  }
  return false;
}
```

---

## 10) Types & Helpers

### 10.1 Core Types

```ts
export type Executable = () => Promise<ActionResult>;

export type Job = {
  id: string;
  calendarId: string;
  eventId: string;
  run: Executable;
  params?: unknown; // action-specific params
};

export type ActionResult = {
  event: CalendarEvent;
  logs?: LogEntry[];
};

export interface Capabilities {
  upcoming(calendarId: string): Promise<CalendarEvent[]>;
  patch(calendarId: string, eventId: string, patch: Partial<CalendarEvent>): Promise<CalendarEvent>;
  insert(calendarId: string, event: CalendarEvent): Promise<CalendarEvent>;
  nameOf(calendarId: string): string;
  notify(spec: NotifiableSpec, ctx: TemplateContext): Promise<void>;
  log(entry: LogEntry): void;
  now(): string;
}

export type LogEntry = {
  kind: string; // e.g., 'sync_created'
  when: string; // ISO
  details?: Record<string, any>;
};

export type NotifiableSpec = {
  when: 'onSuccess' | 'onFailure' | 'RuleValidationError' | 'always';
  channel: 'email' | 'log' | 'webhook';
  subject?: string;
  message?: string;
};
```

### 10.2 Capabilities

The exact capability interfaces for Calendar/Notifications are left to the implementer. Actions should depend only on a **narrow façade** passed in by the Runner.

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
No string comparisons on concrete strings:
bad: `if (action.kind === 'removeAlerts')`
good: `if (action.kind === ACTION_TYPE.removeAlerts)`

No duplicated magic strings:
bad:

```ts
interface LogEntry { level: 'info' | 'warn' | 'error'; … }
…
      await caps.log({
        level: 'info',
        …
      });
```

good: some constant or enum supplying the strings

---

## 12) Testing Strategy

Implementation detail. Keep the acceptance tests and broader suites in `/docs/testing.md` (out of scope for this spec).

---

## 13) Developer Notes & GAS Constraints

Implementation detail. Move GAS‑specific tips (CacheService, retries, quotas) to `/docs/gas-notes.md`.
