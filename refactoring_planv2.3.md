# Refactoring Plan v2.3

## 1) Architecture at a Glance

- **Rules**: Declarative conditions/matchers + (templated) notifiables + (templated) actions.
- **Actions**: Pure transformations on events plus optional side‑effects, executed via **Jobs**.
- **Capabilities**: Providers that encapsulate system integrations (Calendar, Gmail, etc.). Provide typed helpers, template keys, and notifiable senders.
- **Runner**: Evaluates rules over candidate events, instantiates jobs, executes actions, and records audit logs.
- **No hardcoded rules**: _All_ event changes and notifications are triggered by **Rules**.

---

## 2) Rules & Matchers

### 2.1 Matcher Model

A recursive boolean matcher over event and calendar fields, evaluated deterministically by the Runner.

```ts
export type PrimitiveMatcher =
  | { field: 'calendarId'; regex: string }
  | { field: 'calendarName'; regex: string }
  | { field: 'eventSummary'; regex: string }
  | { field: 'eventDescription'; regex: string }
  | { field: 'attendees'; any: string } // contains attendee email
  | { field: 'isAllDay'; equals: boolean }
  | { field: 'transparency'; equals: 'opaque' | 'transparent' }
  | { field: 'start' | 'end'; before?: string; after?: string };

export type Matcher = PrimitiveMatcher | { and: Matcher[] } | { or: Matcher[] } | { not: Matcher };

export function evaluateMatcher(
  m: Matcher,
  ctx: {
    calendar: { id: string; name?: string };
    event: {
      id: string;
      summary?: string;
      description?: string;
      start?: string;
      end?: string;
      transparency?: 'opaque' | 'transparent';
      attendees?: string[];
      isAllDay?: boolean;
    };
    now: string;
  }
): boolean;
```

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

Rules are validated both at load and during CI:

- **Regex compilation**: All regex patterns must compile successfully.
- **Template validation**: Every template in actions and notifiables is validated against the available TemplateContext keys (§3).
- **Diagnostics**: Each rule emits per‑rule diagnostics. Invalid rules are not executed; instead, an `onValidationError` notifiable is triggered.

---

## 3) Template System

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
- `validateRuleTemplates` runs the action’s `templateGenerators` first, then validates every template in the rule (actions and notifiables). Blocks execution on failure and triggers an `onValidationError` notifiable.

---

## 4) Actions & Jobs

### 4.1 Action Contract

```ts
export type ActionSpec = {
  type: ActionType; // e.g., 'makeFree', 'makeBusy', 'sync', 'delete'
  params?: unknown; // discriminated by ActionType
};

export type ActionResult = {
  event: CalendarEvent; // final state
  logLines?: string[]; // for description block (see §5)
};
```

### 4.2 Jobs & Runner

- For each matched `(rule, event)`, create one Job per `ActionSpec`.
- Execute sequentially per event; respect `rule.continue` for chaining.
- Attach audit logs described in §5.

**GAS Runner implementation:**

```ts
export function runJobs(jobs: Job[]): void {
  const cache = CacheService.getScriptCache();
  for (const job of jobs) {
    const key = `job_${job.id}`;
    if (cache.get(key)) {
      logJob(job, 'job_deduped');
      continue;
    }
    try {
      cache.put(key, '1', 300); // 5 min dedupe window
      executeWithRetry(job, 3);
    } catch (e) {
      logJob(job, 'job_failed', { error: String(e) });
    }
  }
}

function executeWithRetry(job: Job, attempts: number) {
  let delay = 500; // ms
  for (let i = 0; i < attempts; i++) {
    try {
      job.run();
      return;
    } catch (e) {
      if (i < attempts - 1) {
        Utilities.sleep(delay);
        delay *= 2;
        logJob(job, 'job_retry', { attempt: i + 1 });
      } else {
        throw e;
      }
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
<!-- CalendarWarden:LOG v1 -->
YYYY-MM-DDTHH:mm:ssZ | action=<type> rule=<ruleName> by=CalendarWarden
<!-- /CalendarWarden:LOG -->
```

Utilities:

- `addEventLog(entries)` appends to extended properties and updates the description block.
  // TODO: Treat the properties as canonical. updateDescriptionLogBlock should not attempt a complicated edit to any existing log block; it should replace or create it
- `updateDescriptionLogBlock(body, newLines)` locates and rewrites the block.

**Policy link**: All mutating actions must write both logs (see Policy P1 in §7).

---

## 6) Notifications & Notifiables

### 6.1 NotifiableSpec

```ts
export type NotifiableSpec = {
  when: 'onSuccess' | 'onFailure' | 'onValidationError' | 'always';
  channel: 'email' | 'log' | 'webhook';
  subject?: string; // templated
  message?: string; // templated; HTML allowed for email
};
```

### 6.2 Email specifics

- Append a standard signature via `getCalendarWardenSignature()` to all email bodies.
- Support templating with `TemplateContext` keys.
- For validation errors, use a distinct subject prefix like `[CalendarWarden Validation]` and include a concise diagnostics table with affected rules/events.

### 6.3 Routing & Fan‑out

- Capabilities provide concrete senders (e.g., Gmail) and resolve recipients.
- Notifiables can be attached per rule or at a global scope.

---

## 7) Policies

**P1. Dual logging required**
Every event mutation (including sync event creations) must update both that event's:
(a) `calendarWarden.log` extended property; and
(b) description log block
(Suggested implementation: Create or regenerate description log block on each change to the extended property.)

**P2. Errors must surface as notifications**
Any runtime failure must trigger a `Notifiable` that is sent to the user via our nags system. (Obviously not possible for errors that break the notification system.)

**P3. Notifications must identify the sender**
Every notification sent to the user (currently only emails) must contain a "sig block" that identifies the sender as CalendarWarden and includes a link back to this script's GAS project page.

**P4. Clean Actions**
Implementing new Actions should require changes to only the new Action definition in src/actions/, and registering that action in src/actions/registry.ts. All other code locations should _build_ what they need from `ACTION_REGISTRY`, instead of requiring the user to find other locations they need to register their new action.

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

## 8) Recurring Events

**Goals**: correctness, performance, and idempotency for series masters and expanded instances.

### 8.1 Fetch Strategy

- Identify events that are instances of recurrence rules. Review whether fetching `singleEvents=true` will help.
- When correlating previously touched instances, search by `extendedProperties.private['calendarWarden.sourceEventId']`.

### 8.2 Mutation Strategy

- Single occurrence changes write to the **instance** (creating an exception via `RECURRENCE-ID`) and log at instance level with cross‑reference to master.
- Series‑wide changes write to the **master**; tests must confirm propagation semantics.

### 8.3 Loop Prevention & Idempotency

- Store `sourceEventId` and last applied `actionHash` in extended props to detect no‑ops.
- De‑duplicate human‑visible description log lines.

### 8.5 Performance

- Time‑window scans; avoid expanding far‑future ranges repeatedly.
- Cache compiled regexes and the parsed ruleset for the evaluation session.

---

## 9) Web Handler & Email Entry Points

Two entry points, both funneled into Action execution via the Runner.

### 9.1 `doGet` (HTTP)

- Read `calendarId`, `eventId`, `actionType` from GET params.
- Enforce that a Rule allows the requested action for the event; otherwise respond with a validation error (and trigger a notifiable per §6).
- Instantiate the Action and execute via the Runner for consistent logging/notifications.

### 9.2 `checkEmailAccount` (Email)

**Label → ActionType mapping**

```ts
const EmailActionMap: Record<string, ActionType> = {
  'calendarwarden/make-free': 'makeFree',
  'calendarwarden/make-busy': 'makeBusy',
};
```

**Flow**

1. For each configured label, fetch threads; for each message, parse `data-calendar-id` and `data-event-id` from the HTML body.
2. Build an `ActionSpec` from the label via `EmailActionMap`.
3. Execute via the Runner (so §5 logging and §6 notifications apply uniformly).
4. On success, swap the processing label to a corresponding **done** label (e.g., `…/made-free`, `…/made-busy`).

**Errors & Safety**

- On parse failure or missing events, trigger `onFailure` notifiable (include label and message subject).
- If the action is already applied, log a no‑op and still move the thread to the **done** label.
- Restrict to a whitelist of ActionTypes and optionally require a sender whitelist or embedded token.

---

## 10) Sync Action

The **sync** action is our canonical, fully worked example. It demonstrates loop prevention via extended props, create/update/noop paths, and structured logging.

```ts
const syncSchema = z.object({
  sourceCalendarId: z.string(),
  targetCalendarId: z.string(),
  summaryTransform: z.string().optional(),
  descriptionTransform: z.string().optional(),
});

export async function runSyncJob(job: Job): Promise<ActionResult> {
  const { sourceCalendarId, targetCalendarId, summaryTransform, descriptionTransform } =
    job.params as z.infer<typeof syncSchema>;

  const source = await getEvent(sourceCalendarId, job.eventId);
  if (!source) throw new Error(`source event ${job.eventId} not found`);

  // Prevent loops
  if (source.extendedProperties?.private?.['calendarWarden.synced'] === targetCalendarId) {
    return logAndSkip(job, 'sync_skip_loop');
  }

  const existing = await findExistingSyncedEvent(source.id, targetCalendarId);
  if (!existing) {
    const newEvent = buildSyncedEventFromSource(source, summaryTransform, descriptionTransform);
    const created = await insertEvent(targetCalendarId, newEvent);
    return log(job, 'sync_created', created);
  }

  const updatedEvent = buildSyncedEventFromSource(source, summaryTransform, descriptionTransform);
  if (hasEventChanges(existing, updatedEvent)) {
    const patched = await patchEvent(targetCalendarId, existing.id, updatedEvent);
    return log(job, 'sync_updated', patched);
  }

  return log(job, 'sync_noop', existing);
}
```

## 11) Types & Helpers

### 11.1 Core Types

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
  type: string; // e.g., 'sync_created'
  when: string; // ISO
  details?: Record<string, any>;
};

export type NotifiableSpec = {
  when: 'onSuccess' | 'onFailure' | 'onValidationError' | 'always';
  channel: 'email' | 'log' | 'webhook';
  subject?: string;
  message?: string;
};
```

### 11.2 Additional Helpers

```ts
export interface CalendarCapability {
  getEvent(calendarId: string, eventId: string): Promise<CalendarEvent | null>;
  updateEvent(
    calendarId: string,
    eventId: string,
    patch: Partial<CalendarEvent>
  ): Promise<CalendarEvent>;
}

export interface NotificationCapability {
  sendEmail(to: string[], subject: string, html: string): Promise<void>;
}
```

## 12) Testing Strategy

### 12.1 Acceptance Tests

1. Sync create
2. Sync update
3. Sync noop
4. Loop prevention
5. Dedupe
6. Retry
7. Error

### 12.2 Broader Tests

- Policy tests (P1–P7)
- Template tests
- Recurrence tests
- Email tests
- Web tests

## 13) Developer Notes & GAS Constraints

### 13.1 GAS Constraints

- **Single-threaded**: GAS runs sequentially; avoid blocking calls.
- **CacheService**: Use for dedupe/idempotency windows.
- **Utilities.sleep**: Implement exponential backoff between retries.
- **Time limits**: Bound job batches to avoid 6‑minute execution caps.

### 13.2 Operational Notes

- Centralize regex compilation for matchers & email body parsing.
- Provide a `ContextBuilder` to assemble `TemplateContext` consistently across Runner, doGet, and email entry points.
- Keep Rules JSON/TOML in repo with schema checks in CI.

---

### Appendix A — Description Log Utilities

```ts
export const LOG_BLOCK_PATTERN = /<!-- CalendarWarden:LOG v1 -->([\s\S]*?)<!-- \/CalendarWarden:LOG -->/m;

export function renderLogBlock(lines: string[]): string {
  return [
    "<!-- CalendarWarden:LOG v1 -->",
    ...lines,
    "<!-- /CalendarWarden:LOG -->",
  ].join("
");
}
```

---

### Appendix B — Example Notifiable Templates

- **Success** subject: "[CalendarWarden] {{rule.name}} applied to {{event.summary}}"
- **Failure** subject: "[CalendarWarden Failure] {{rule.name}} on {{event.summary}}"
- **Validation** subject: "[CalendarWarden Validation] Rule {{rule.name}} blocked"

Body starts with a compact table of key facts (event link, calendar name, time window), then signature block.
