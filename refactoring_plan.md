# Refactoring Plan

!!IMPORTANT!!: Keep this file clean and focused. It is not a historical record of what we have done. As soon as something seems unlikely to be relevant to _future work_ we still need to do, remove it from this file.

## 1) Architecture at a Glance

- **Rules**: Declarative conditions/matchers + (templated) notifiables + (templated) actions.
- **Actions**: Pure transformations on events plus deferred side-effects via **Jobs**.
- **Capabilities**: Providers that encapsulate system integrations (Calendar, Gmail, etc.). Typed interface for dependency injection.
- **Runner**: Evaluates rules over candidate events, applies actions, executes jobs via Capabilities.
- **No hardcoded rules**: _All_ event changes and notifications are triggered by **Rules**.
- **Target DSL**: See `target-rules.json` for concrete examples of the rules JSON we're building toward.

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

- `summaryTemplate`: Optional string with placeholders like `{{event.summary}}`, `{{calendar.source.name}}`
- `descriptionTemplate`: Optional string with placeholders. Absent = keep original; empty string = clear field.
- `eventLogTemplate`: String for log messages
- **Escaped newlines**: `\n` in templates should be converted to actual newlines

**Available Context Keys:**

Sync action context:
- `event.summary`, `event.description`, `event.location`, `event.status`, `event.transparency`
- `calendar.source.id`, `calendar.source.name`, `calendar.target.id`, `calendar.target.name`

Notify action context:
- `event.summary`, `event.description`, `event.location`, `event.status`, `event.transparency`
- `calendar.name` (resolved via `caps.calendar.nameOf()`)
- `action.makeFree.link`, `action.makeFree.url`, `action.makeBusy.link`, `action.makeBusy.url`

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
  updatedEvent: EventWithCalendarId; // For threading to next action (may be unchanged)
  dirty: boolean; // true if updatedEvent differs from input
  jobs: Job[]; // Deferred IO (sync reconciliation, notifications, etc.)
};

export type Job = {
  label: string; // For logging
  run: (caps: Capabilities) => void; // Synchronous — GAS has no async runtime
};
```

**Example: Simple action (makeFree)**

```ts
export const makeFreeSchema = z.literal(ACTION_KIND.makeFree).transform((): Action => {
  return (event: EventWithCalendarId): ActionResult => {
    if (event.transparency === TRANSPARENCY.transparent) {
      return { updatedEvent: event, dirty: false, jobs: [] };
    }
    const transformed = { ...event, transparency: TRANSPARENCY.transparent };
    const logged = addEventLog(transformed, 'made free');
    return { updatedEvent: logged, dirty: true, jobs: [] };
  };
});
```

**Example: Action with Jobs (sync)**

The pure part computes the desired state of each target event. The job reconciles reality with that desired state (fetch existing → diff → log what changed → create/patch). See §9.

```ts
export const syncSchema = z
  .object({
    kind: z.literal(ACTION_KIND.sync),
    targetCalendars: z.array(z.string()),
    // ... other config
  })
  .transform((cfg): Action => {
    return (sourceEvent: EventWithCalendarId): ActionResult => {
      const targets = cfg.targetCalendars.map((calId) => ({
        calendarId: calId,
        desiredEvent: buildDesiredTargetEvent(sourceEvent, calId, cfg),
      }));

      return {
        updatedEvent: sourceEvent,
        dirty: false, // sync doesn't mutate source
        jobs: targets.map(({ calendarId, desiredEvent }) => ({
          label: ACTION_KIND.sync,
          run: (caps) => reconcileSyncedEvent(caps, desiredEvent, calendarId),
        })),
      };
    };
  });
```

### 4.2 Runner

The Runner processes matched rules, applies actions, persists source-event changes, and executes jobs:

```ts
export function processEvent(event: EventWithCalendarId, rules: Rule[], caps: Capabilities): void {
  for (const rule of rules) {
    if (!matchesRule(event, rule)) continue;

    let dirty = false;
    for (const action of rule.actions) {
      const result = action(event);
      event = result.updatedEvent;
      dirty = dirty || result.dirty;

      for (const job of result.jobs) {
        try { job.run(caps); }
        catch (e) { console.error(`Job ${job.label} failed:`, e); }
      }
    }

    // Persist source-event changes once per rule, not per action
    if (dirty) caps.calendar.patch(event);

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

// Auto-generate ActionKind from registry keys
export type ActionKind = keyof typeof ACTION_REGISTRY;

// Auto-generate ACTION_KIND constants for P5 compliance (no magic strings)
export const ACTION_KIND = Object.fromEntries(
  (Object.keys(ACTION_REGISTRY) as ActionKind[]).map((key) => [key, key])
) as { [K in ActionKind]: K };

// Union schema for parsing any action
export const ActionSchema = z.union(Object.values(ACTION_REGISTRY));
```

**Benefits:**

- Adding a new action requires changes to only two files: the action definition and registry import/entry
- `ActionKind`, `ACTION_KIND`, and `ActionSchema` are automatically derived from the registry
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

See `refactoring_plan_recurring_events.md`.

## 8) Web Handler & Email Entry Points

Two entry points, both funneled into Action execution via the Runner.

### 8.1 `doGet` (HTTP)

- Read `calendarId`, `eventId`, `actionKind` from GET params.
- Instantiate the Action and execute via the Runner for consistent logging/notifications.

### 8.2 `checkEmailAccount` (Email)

**Label → ActionKind mapping**

```ts
const EmailActionMap: Record<string, ActionKind> = {
  'calendarwarden/make-free': ACTION_KIND.makeFree,
  'calendarwarden/make-busy': ACTION_KIND.makeBusy,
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

See `refactoring_plan_gmail_actions.md`.

## 9) Sync Action

The sync action separates pure desired-state computation from IO reconciliation.

### 9.1 Safety

- **Do not copy `attendees`** to target events (prevents unwanted invitations)
- Use Calendar API with `sendUpdates='none'` on all inserts/patches
- Loop prevention: skip source events that are themselves sync children (have `SYNC_SOURCE_EVENT_ID` extended property)

### 9.2 Pure: Compute Desired Target State

`buildDesiredTargetEvent(source, targetCalId, cfg)` is pure. It takes the source event and config, returns the complete desired state of the target event — all fields, templates applied, tracking extended properties set. No logs (because log entries describe what *changed*, which requires knowing the current state).

The description field in the desired event is the *content* portion only (from `descriptionTemplate` or copied from source). The existing log block on the target event is preserved by the reconciliation layer.

```ts
// Pure function — testable without mocks
function buildDesiredTargetEvent(
  source: EventWithCalendarId,
  targetCalId: string,
  cfg: SyncConfig
): EventWithCalendarId {
  // Copy source, strip source-specific fields, strip attendees (safety)
  // Apply excludeFields, summaryTemplate, descriptionTemplate, transparency override
  // Set SYNC_SOURCE_EVENT_ID and SYNC_SOURCE_CALENDAR_ID extended properties
  // Return desired state (no logs)
}
```

### 9.3 IO: Reconcile Desired State with Reality

`reconcileSyncedEvent(caps, desiredEvent, calendarId)` is the generic job. It:

1. Fetches existing target event (by `SYNC_SOURCE_EVENT_ID` extended property match)
2. If no existing → `addEventLog(desiredEvent, "created from …")` → `caps.calendar.insert`
3. If existing but no field changes → noop
4. If existing with changes → merge desired fields onto existing (preserving existing log block), `addEventLog(merged, "updated from …")` → `caps.calendar.patch`

The key detail in step 4: the merge preserves the existing event's log block (in both `extendedProperties` and `description`), then appends new log entries via `addEventLog`. This is why the pure function doesn't include logs — they're appended to the *existing* event's log history.

```ts
// IO — testable with mock Capabilities
function reconcileSyncedEvent(
  caps: Capabilities,
  desiredEvent: EventWithCalendarId,
  calendarId: string
): void {
  const existing = findExistingSyncedEvent(caps, calendarId, desiredEvent);

  if (!existing) {
    const logged = addEventLog(desiredEvent, 'created from …');
    caps.calendar.insert(logged, calendarId);
    return;
  }

  if (!hasFieldChanges(existing, desiredEvent)) return; // noop

  const merged = mergeDesiredOntoExisting(existing, desiredEvent);
  const logged = addEventLog(merged, 'updated from …');
  caps.calendar.patch(logged);
}
```

### 9.4 Template Context

`buildSyncContext` produces the `Record<string, string>` for template substitution. It needs `caps.calendar.nameOf()` for human-readable calendar names, so it takes `caps`. This is called during the pure phase (desired-state computation) — `nameOf` is a read-only lookup, not a mutation.

### 9.5 Testing

- **Pure functions** (no mocks): `buildDesiredTargetEvent`, `hasFieldChanges`, `buildSyncContext`, template rendering
- **Reconciliation** (mock Capabilities): create/update/noop paths, loop prevention, error handling, log preservation

---

## 10) Types & Helpers

### 10.1 Core Types

```ts
// Action pattern
export type Action = (event: EventWithCalendarId) => ActionResult;

export type ActionResult = {
  updatedEvent: EventWithCalendarId; // For threading to next action
  dirty: boolean;                     // true if updatedEvent differs from input
  jobs: Job[];                        // Deferred IO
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

### 10.2 Scope: Capabilities vs Infrastructure IO

**Capabilities** is the interface for operations that Rules/Actions/Jobs perform — calendar manipulation and structured logging. It's the interface whose methods can appear in generated documentation for rule authors.

**Infrastructure IO** is everything else — configuration storage, nag timestamps, user identity, email sending. These are internal plumbing, not user-facing operations. They get simple DI where needed for testability, but are NOT part of Capabilities.

Infrastructure IO call sites (not yet refactored):
- `src/notifications/service.ts` — `PropertiesService` (nag timestamps), `Session.getActiveUser()` (email), `sendEmail()`
- `src/actions/utils.ts` — `getProperty('selfLink')` for log block links
- `src/rules/storage.ts` — `PropertiesService` for rules JSON
- `src/config/properties.ts` — `PropertiesService` wrapper

### 10.3 Implementation

The real implementation is in `src/capabilities/real.ts` (`createCapabilities()`). It delegates to the existing functions in `src/calendar/events.ts` for `upcoming`, `patch`, and `get`, calls the Calendar API directly for `insert` and `nameOf`, and logs to `console.log`.

For testing, `test/helpers/mock-capabilities.ts` provides `createMockCapabilities()` with `vi.fn()` for every method.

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

See `refactoring_plan_future_work.md`.

## 14) Implementation Status

### What Exists

- Modular `src/` structure with types, config, utils, rules, actions, calendar, email, notifications, web, **capabilities**
- ActionSpec Registry with auto-generated types (`src/actions/registry.ts`)
- Recursive Matcher with and/or/not support (`src/rules/recursive-matcher.ts`)
- Actions: makeFree, makeBusy, removeAlerts, notify, sync — all Zod-schema-based
- **Capabilities interface** (`src/capabilities/`) — all calendar IO flows through injected `caps: Capabilities`
- Notification service with statement-view nag behavior
- Template system with escaped newline support
- Notifiable type uses `kind` field with `NOTIFIABLE_KIND` constants (P5 compliance)
- 127 tests passing, `npm run check` green

### Current Action Interface (intermediate state)

The current `Action` interface uses `transform` + `sideEffect`, not the target Job pattern:

```ts
interface Action {
  kind: string;
  transform: (event: EventWithCalendarId) => EventWithCalendarId;
  sideEffect?: (event: EventWithCalendarId, caps: Capabilities) => void;
  eventLogTemplate: (event: EventWithCalendarId) => string;
  templateGenerators?: (event: EventWithCalendarId) => Record<string, string>;
}
```

`applyAction(action, event, caps)` orchestrates: transform → log if changed → patch if changed → sideEffect. The sync action's IO (find/create/update in target calendar) lives in `sideEffect`, using `caps` for all calendar operations.

### What's Missing

- **Job Abstraction** — Actions use `transform()` + `sideEffect()` pattern, not Jobs
- **Runner Pattern** — No centralized `processEvent()` function

---

## 15) Migration Path

### Phase 2: Introduce Capabilities Interface ✅ DONE

All calendar IO now flows through `caps: Capabilities`. Tests use `createMockCapabilities()` — no module-level mocking of calendar functions.

---

### Phase 3: Introduce Job Abstraction ⬅️ START HERE

**Goal:** Actions return `ActionResult` with jobs instead of using `sideEffect()`.

This replaces the current `transform` + `sideEffect` pattern (see §14 "Current Action Interface") with the target `Action → ActionResult { updatedEvent, jobs }` pattern (see §4.1).

**Tasks:**

1. Define `Job`, `ActionResult` (with `dirty` flag), and `Action` function type (see §4.1)
2. Update simple actions (makeFree, makeBusy, removeAlerts): transform + `addEventLog` + set `dirty: true`, or return unchanged with `dirty: false`
3. Update notify action: `dirty: false`, one notification job
4. Update sync action: `dirty: false`, pure desired-state computation + reconcile jobs (see §9)
5. Update `applyAction()`: thread `updatedEvent`, persist if `dirty`, run jobs
6. Write tests for job execution

**Migration order:** makeFree → makeBusy → removeAlerts → notify → sync.

**`applyAction` after migration:**

1. Call `action(event)` → `{ updatedEvent, dirty, jobs }`
2. If `dirty`, `caps.calendar.patch(updatedEvent)`
3. Execute each `job.run(caps)`

(The Runner in §4.2 batches: one patch per rule instead of per action.)

**Delete after migration:** `Action` interface (replaced by function type), `eventLogTemplate` and `templateGenerators` properties, `deepEqual`, logging orchestration inside current `applyAction`. Keep `addEventLog`, `updateDescriptionLogBlock` in utils.

**Success criteria:** All actions return `ActionResult`; `Action` is a function type; `applyAction` is ~5 lines

---

### Phase 4: Implement Runner

**Goal:** Centralize event processing logic

Once Phase 3 is done, `applyAction()` will already be executing the Action→ActionResult→Jobs pattern. Phase 4 extracts the rule-matching + action-execution loop from `checkAndFixCalendar()` into a standalone `processEvent()` (see §4.2), making the processor a thin shell.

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
