# Rules & Actions System Refactoring Plan

Transform the current hardcoded + simple rules system into a recursive matcher system with notification templates and cross-calendar sync capabilities using a data-driven ActionSpec registry pattern.

## Overview

**Core Philosophy**: Replace inheritance and switch statements with data-driven capability records. Each action is described by a single "spec" object colocated with its schema and behavior. The system looks up specs in a central registry rather than hard-coding knowledge in switches.

Do not attempt to maintain "legacy" support for old installs, configuration, etc. The user working with you on this document is likely the sole user of this code. Keep the code simple, as if we were writing it from scratch.

**Key Benefits**:

- Eliminates all switch statements and discriminated union type guards
- Colocation of schema, behavior, templates, and logging
- Type-safe action types derived from registry
- Easy to add new actions without touching core logic
- Automatic event logging and change detection

## 1. ActionSpec Registry Architecture

### 1.1 File Organization

```
src/actions/
├── Action.ts            # Interface definitions and types
├── registry.ts          # Manual registry and exports
├── make-free.ts         # makeFreeSpec export
├── make-busy.ts         # makeBusySpec export
├── remove-alerts.ts     # removeAlertsSpec export
├── notify.ts           # notifySpec export
├── sync.ts             # syncSpec export
└── utils.ts            # Shared action utilities
```

### 1.2 Core Types and Interfaces

```typescript
// IMPORTANT: this code for explanation only - this type is never used, and details should be defined in the individual Action implementations at src/actions/<action name>.ts

// ActionInvocation - raw JSON DSL from user configuration
type ActionInvocation =
  | 'makeFree'
  | 'makeBusy'
  | 'removeAlerts'
  | {
      type: 'notify';
      template: string;
      subject?: string;
    }
  | {
      type: 'sync';
      targetCalendarId: string;
      excludeFields?: string[];
      summaryTransform?: string;
      descriptionTransform?: string;
      eventLogTemplate?: string;
    };
```

```typescript
// src/actions/Action.ts

// Action - fully configured, ready-to-use result with user config baked into functions
interface Action {
  type: string;
  transform: (event: EventWithCalendarId) => EventWithCalendarId;
  sideEffect?: (event: EventWithCalendarId) => void;

  // Representations of the Action on an Event, used by e.g. notifications
  templateGenerators?: (event: EventWithCalendarId) => Record<string, string>;

  // All changed or generated Events must output user visible logs. This template generates those logs.
  eventLogTemplate: (event: EventWithCalendarId) => string;
}

// ActionSchemaType - Type constraint ensuring all registry entries output Action objects
type ActionSchemaType = z.ZodType<Action>;
```

### 1.3 Registry Pattern and Usage

```typescript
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
} as const satisfies Record<string, ActionSchemaType>;

export type ActionType = keyof typeof ACTION_REGISTRY;

export const ACTION_TYPE = Object.fromEntries(
  (Object.keys(ACTION_REGISTRY) as ActionType[]).map((key) => [key, key])
) as { [K in ActionType]: K };

export const ActionSchema = z.union(Object.values(ACTION_REGISTRY));
```

### 1.4 Action Schema Implementation Examples

```typescript
// src/actions/make-free.ts
import { eventActionLink, eventActionURL } from '../utils/formatting';
import { ACTION_TYPE } from './registry';

// TODO: Original code → aborted refactoring → new idea. This schema is still aborted refactoring.
export const makeFreeSchema: ActionSchema = z.literal(ACTION_TYPE.makeFree).transform(
  (invocation): Action => ({
    type: ACTION_TYPE.makeFree,
    transform: (event: EventWithCalendarId) => {
      if (event.transparency === 'transparent' && !event.description?.includes('[busy]')) {
        return event; // No change needed
      }

      let transformed = { ...event, transparency: 'transparent' as const };
      if (transformed.description?.includes('[busy]')) {
        transformed.description = transformed.description.replace(/\n?\[busy\]/, '');
      }
      return transformed;
    },
    eventLogTemplate: (_event: EventWithCalendarId) => 'made free',
    templateGenerators: (event: EventWithCalendarId) => ({
      [`action.${ACTION_TYPE.makeFree}.link`]: eventActionLink(ACTION_TYPE.makeFree, event),
      [`action.${ACTION_TYPE.makeFree}.url`]: eventActionURL(ACTION_TYPE.makeFree, event),
    }),
  })
);

// src/actions/remove-alerts.ts
// TODO: Original code → aborted refactoring → new idea. This schema is still aborted refactoring.
export const removeAlertsSchema: ActionSchema = z.literal(ACTION_TYPE.removeAlerts).transform(
  (invocation): Action => ({
    type: ACTION_TYPE.removeAlerts,
    transform: (event: EventWithCalendarId) => ({
      ...event,
      reminders: { useDefault: false },
    }),
    eventLogTemplate: (_event: EventWithCalendarId) => 'alerts removed',
  })
);

// src/actions/notify.ts
// TODO: Original code → aborted refactoring → new idea. This schema is still aborted refactoring.
export const notifySchema: ActionSchema = z
  .object({
    type: z.literal(ACTION_TYPE.notify),
    template: z.string().min(1, 'Template cannot be empty'),
    subject: z.string().optional(),
  })
  .transform(
    (invocation): Action => ({
      type: ACTION_TYPE.notify,
      transform: (event: EventWithCalendarId) => event, // Notify doesn't modify event
      sideEffect: (event: EventWithCalendarId) => {
        // Build a minimal context for template processing
        // Note: Full rule context not available here, only event and invocation data
        const context: Record<string, string> = {
          'event.summary': event.summary || '',
          'event.description': event.description || '',
          'event.location': event.location || '',
          'calendar.name': getCalendarName(event.calendarId),
          // Add other basic event properties as needed
        };

        const emailBody = processTemplate(invocation.template, context);
        const subject = invocation.subject
          ? processTemplate(invocation.subject, context)
          : `Calendar Warden: ${event.summary}`;

        const notification: Notifiable = {
          type: 'eventNotification',
          id: `event-${event.calendarId}-${event.id}`,
          message: subject,
          emailBody: emailBody + getCalendarWardenSignature(),
          timestamp: new Date(),
        };

        addNotification(notification);
      },
      eventLogTemplate: (event: EventWithCalendarId) => {
        const subject = invocation.subject || 'Calendar Warden notification';
        return `notification sent: ${subject}`;
      },
    })
  );
```

## 2. Core Data Structure Changes

### 2.1 New Rule Structure

Rule Architecture:

1. User writes ActionInvocations in JSON DSL (either strings or objects)
2. RulesSchema.parse() transforms ActionInvocations → Actions (with user config baked in)
3. applyAction() uses the ready-to-use Action functions

```typescript
interface Rule {
  calendarId: RegExp; // Regex pattern for matching calendar IDs
  name: string; // For notification grouping: "Fallabria events not marked free|busy"
  matcher: Matcher; // Recursive boolean logic for event matching
  actions: Action[]; // Array of baked Actions (output of RulesSchema.parse())
  continue?: boolean; // If true, continue processing other rules after match (default: false)
}

// Example Rule JSON showing ActionInvocation formats:
/*
{
  "calendarId": "work@company\\.com",
  "name": "Work calendar events must be marked",
  "matcher": {"transparency": "opaque"},
  "actions": [
    "makeFree",  // Simple ActionInvocation - just the type string
    {           // Complex ActionInvocation - full configuration
      "type": "notify",
      "template": "Event '{{event.summary}}' needs attention",
      "subject": "{{calendar.name}}: Action required"
    }
  ]
}
*/
```

### 2.2 Recursive Matcher System

```typescript
type PrimitiveMatcher = {
  summaryRegex?: RegExp;
  descriptionRegex?: RegExp;
  transparency?: 'transparent' | 'opaque';
  // add any required other basic tests that can be applied to EventWithCalendarIds
};

type Matcher = PrimitiveMatcher | { and: Matcher[] } | { or: Matcher[] } | { not: Matcher };

/**
 * Evaluate a matcher against an event
 */
function evaluateMatcher(matcher: Matcher, event: EventWithCalendarId): boolean {
  // Handle composite matchers
  if ('and' in matcher) {
    return matcher.and.every((subMatcher) => evaluateMatcher(subMatcher, event));
  }

  if ('or' in matcher) {
    return matcher.or.some((subMatcher) => evaluateMatcher(subMatcher, event));
  }

  if ('not' in matcher) {
    return !evaluateMatcher(matcher.not, event);
  }

  // Handle primitive matcher (TypeScript knows this is PrimitiveMatcher after the above checks)
  const primitive = matcher;

  // Check summary regex
  if (primitive.summaryRegex && event.summary) {
    if (!primitive.summaryRegex.test(event.summary)) {
      return false;
    }
  }

  // Check description regex
  if (primitive.descriptionRegex && event.description) {
    if (!primitive.descriptionRegex.test(event.description)) {
      return false;
    }
  }

  // Check transparency
  if (primitive.transparency) {
    if (event.transparency !== primitive.transparency) {
      return false;
    }
  }

  // If we get here, all specified conditions matched
  return true;
}
```

## 3. Registry-Driven Action Processing

### 3.1 Unified Action Application

```typescript
// TODO: Original code → aborted refactoring → new idea. This code is still aborted refactoring.
/**
 * Apply an action to an event with automatic logging and persistence
 * Action objects contain all user configuration baked into their functions
 */
function applyAction(action: Action, event: EventWithCalendarId): Report {
  // 1. Transform the event (pure function with user config baked in)
  const transformedEvent = action.transform(event);

  // 2. Add automatic event logging if anything changed (use deep equality check)
  const eventChanged = !deepEqual(transformedEvent, event);
  const loggedEvent = eventChanged
    ? addEventLog(transformedEvent, action.eventLogTemplate(transformedEvent))
    : transformedEvent;

  // 3. Persist changes if needed
  const persistedEvent = eventChanged ? patchCalendarEvent(loggedEvent) : loggedEvent;

  // 4. Run side effects (notification sending, sync operations, etc.)
  action.sideEffect?.(persistedEvent);

  // 5. Log the action for debugging/monitoring
  Logger.log(
    `Applied ${action.type} to event ${event.id}: ${action.eventLogTemplate(persistedEvent)}`
  );

  return { event: persistedEvent };
}

// Helper function for proper object equality checking
function deepEqual(obj1: any, obj2: any): boolean {
  return JSON.stringify(obj1) === JSON.stringify(obj2);
  // Check: does JSON.stringify return a deterministic ordering? I think this has to be a more complicated implementation than this.
}

/**
 * Factory function for web handlers that only have actionType string
 * Used when doGet() receives simple action requests via URL parameters
 */
function createSimpleAction(actionType: ActionType): Action {
  return ACTION_REGISTRY[actionType].parse(actionType);
}

function getCalendarWardenSignature(): string {
  return `\n\n<hr><p><em>This message was sent by CalendarWarden</em></p><p><a href="${getProperty('selfLink')}">View CalendarWarden Script</a></p>`;
}
```

### 3.2 Automatic Event Logging

```typescript
// Constants for event logging
const CALENDAR_WARDEN_LOG_PROPERTY = 'calendarWarden.log';
const LOG_BLOCK_PATTERN = /\[\[ Calendar Warden actions:(.*?)\]\]/s;

/**
 * Add log entry to event's Extended Properties (canonical) and description log block (user visibility)
 */
// TODO: Original code → aborted refactoring → new idea. This code is still aborted refactoring.
function addEventLog(event: EventWithCalendarId, logEntry: string): EventWithCalendarId {
  const timestamp = new Date().toISOString();
  const logLine = `- ${timestamp}: ${logEntry}`;

  // Add to Extended Properties for canonical logging using structured JSON
  const updatedEvent = { ...event };
  if (!updatedEvent.extendedProperties) {
    updatedEvent.extendedProperties = { private: {} };
  }

  // Use JSON structure for machine-readable logging
  const existingLogJson = updatedEvent.extendedProperties.private?.[CALENDAR_WARDEN_LOG_PROPERTY];
  const existingLog: string[] = existingLogJson ? JSON.parse(existingLogJson) : [];
  const updatedLog = [...existingLog, `${timestamp}: ${logEntry}`];
  updatedEvent.extendedProperties.private![CALENDAR_WARDEN_LOG_PROPERTY] =
    JSON.stringify(updatedLog);

  // Also add to description log block for user visibility
  updatedEvent.description = updateDescriptionLogBlock(updatedEvent.description || '', logLine);

  return updatedEvent;
}

/**
 * Update or create log block in event description
 */
function updateDescriptionLogBlock(description: string, logLine: string): string {
  const gasScriptLink = `<link to GAS script: ${getProperty('selfLink')}>`;

  if (LOG_BLOCK_PATTERN.test(description)) {
    // Update existing log block
    return description.replace(LOG_BLOCK_PATTERN, (match, existing) => {
      return `[[ Calendar Warden actions:${existing}\n  ${logLine}\n\n  ${gasScriptLink}\n]]`;
    });
  } else {
    // Add new log block
    const logBlock = `\n\n[[ Calendar Warden actions:\n  ${logLine}\n\n  ${gasScriptLink}\n]]`;
    return description + logBlock;
  }
}
```

## 4. Template System

### 4.1 Template Context Builder

```typescript
/**
 * Creates a context object for template processing.
 */
function buildTemplateContext(rule: Rule, event: EventWithCalendarId): Record<string, string> {
  const context: Record<string, string> = {};

  // 1. Add event properties to the context dynamically
  const eventProps = ['summary', 'description', 'location', 'status', 'transparency'];
  for (const prop of eventProps) {
    if (prop in event) {
      context[`event.${prop}`] = String(event[prop] || '');
    }
  }
  // Add formatted time properties
  context['event.startTime'] = formatEventTime(event.start);
  context['event.endTime'] = formatEventTime(event.end);
  context['event.duration'] = calculateDuration(event);

  // 2. Add rule/calendar context
  context['rule.name'] = rule.name;
  context['calendar.name'] = getCalendarName(event.calendarId);

  // 3. Add template context from actions that provide generators
  for (const action of rule.actions) {
    if (action.templateGenerators) {
      const generators = action.templateGenerators(event);
      Object.assign(context, generators);
    }
  }

  return context;
}

/**
 * Replaces placeholders in a string with values from the context.
 */
function processTemplate(template: string, context: Record<string, string>): string {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;
  const invalidPlaceholders: string[] = [];

  const result = template.replace(regex, (match, key) => {
    if (context.hasOwnProperty(key)) {
      return context[key];
    } else {
      invalidPlaceholders.push(key);
      return match; // Keep original placeholder for error visibility
    }
  });

  // Validate that all placeholders were resolved
  if (invalidPlaceholders.length > 0) {
    throw new Error(
      `Template contains invalid placeholders: ${invalidPlaceholders.join(', ')}. ` +
        `Available placeholders: ${Object.keys(context).join(', ')}`
    );
  }

  return result.replace(/\\n/g, '\n'); // Convert escaped newlines to actual newlines
}
```

## 5. Rule Validation with Zod

### 5.1 Simplified Schema Definition

```typescript
import { z } from 'zod';
import { ActionSchema } from '../actions/registry';

// Transform strings to RegExp objects with validation
const RegexSchema = z.string().transform((val, ctx) => {
  try {
    return new RegExp(val);
  } catch (e) {
    ctx.addIssue({
      code: z.ZodIssueCode.custom,
      message: `Invalid regular expression: ${e instanceof Error ? e.message : 'Unknown error'}`,
    });
    return z.NEVER;
  }
});

// Processed schema with RegExp objects
const PrimitiveMatcherSchema = z.object({
  summaryRegex: RegexSchema.optional(),
  descriptionRegex: RegexSchema.optional(),
  transparency: z.enum(['transparent', 'opaque']).optional(),
});

// Recursive matcher schema
const MatcherSchema: z.ZodType<Matcher> = z.lazy(() =>
  z.union([
    PrimitiveMatcherSchema,
    z.object({ and: z.array(MatcherSchema) }),
    z.object({ or: z.array(MatcherSchema) }),
    z.object({ not: MatcherSchema }),
  ])
);

// Rule schema - ActionSchema is imported from actions/registry and auto-generated
const RuleSchema = z.object({
  calendarId: RegexSchema,
  name: z.string(),
  matcher: MatcherSchema,
  actions: z.array(ActionSchema), // ActionSchema transforms ActionInvocations → Actions
  continue: z.boolean().optional(),
});

const RulesSchema = z.array(RuleSchema);

// Infer types from schemas - Rule.actions will be Action[] after transformation
type Rule = z.infer<typeof RuleSchema>;
type Rules = z.infer<typeof RulesSchema>;
```

### 5.2 Template Validation Integration

```typescript
interface RuleValidationResult {
  validRules: Rule[];
  invalidRules: { rule: unknown; errors: ValidationError[]; index: number }[];
  parseError?: string;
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
      // Additional template validation for complex actions
      const templateErrors = validateRuleTemplates(result.data);

      if (templateErrors.length === 0) {
        validRules.push(result.data);
      } else {
        invalidRules.push({
          rule: ruleData,
          errors: templateErrors,
          index,
        });
      }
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

function validateRuleTemplates(rule: Rule): ValidationError[] {
  const errors: ValidationError[] = [];
  const availableKeys = getAvailableTemplateKeys(rule);

  rule.actions.forEach((action, actionIndex) => {
    if (action.type === 'notify') {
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
      // Validate summaryTransform if present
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

      // Validate descriptionTransform if present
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
 * Gets available template keys for a specific rule context.
 */
// Template key definitions with their implementations
const TEMPLATE_KEY_IMPLEMENTATIONS = {
  // Event properties
  'event.summary': (context: TemplateContext) => context.event.summary || '',
  'event.description': (context: TemplateContext) => context.event.description || '',
  'event.location': (context: TemplateContext) => context.event.location || '',
  'event.status': (context: TemplateContext) => context.event.status || '',
  'event.transparency': (context: TemplateContext) => context.event.transparency || '',
  'event.startTime': (context: TemplateContext) => formatEventTime(context.event.start),
  'event.endTime': (context: TemplateContext) => formatEventTime(context.event.end),
  'event.duration': (context: TemplateContext) => calculateDuration(context.event),

  // Rule and calendar context
  'rule.name': (context: TemplateContext) => context.rule.name,
  'calendar.name': (context: TemplateContext) => getCalendarName(context.event.calendarId),

  // Action-specific keys (generated dynamically)
  // These will be added by actions that provide templateGenerators
} as const;

interface TemplateContext {
  rule: Rule;
  event: EventWithCalendarId;
}

function getAvailableTemplateKeys(rule: Rule): string[] {
  const baseKeys = Object.keys(TEMPLATE_KEY_IMPLEMENTATIONS);

  // Add template keys from actions that provide generators
  const actionTemplateKeys: string[] = [];
  for (const action of rule.actions) {
    if (action.templateGenerators) {
      // Use a minimal event object just to get the template keys structure
      const dummyEvent = { id: '', calendarId: '', summary: '' } as EventWithCalendarId;
      const generators = action.templateGenerators(dummyEvent);
      actionTemplateKeys.push(...Object.keys(generators));
    }
  }

  return [...baseKeys, ...actionTemplateKeys];
}
```

## 6. Integration and Migration

### 6.1 Eliminate Existing Code

**Remove these functions entirely from `src/rules/actions.ts`:**

- `makeEventBeFree()` - Logic moves to `makeFreeSpec.transform`
- `makeEventBeBusy()` - Logic moves to `makeBusySpec.transform`
- `removeAlerts()` - Logic moves to `removeAlertsSpec.transform`
- `applyActions()` - Replaced by `applyAction()`

**Remove `makeEventBe()` entirely:**

The `makeEventBe()` function is no longer needed. The web controller `doGet()` should directly use the unified action processing:

```typescript
// In src/web/handlers.ts - doGet() implementation
export function doGet(e: GoogleAppsScript.Events.DoGet): GoogleAppsScript.HTML.HtmlOutput {
  const params = extractRequestParams(e.parameter);

  if (params.action) {
    // Create simple action for web requests (complex actions can't be triggered via URL)
    const action = createSimpleAction(params.action);
    const event = getCalendarEvent(params.calendarId, params.eventId);

    // Use same action processing as rule engine
    const result = applyAction(action, event);

    // Generate success response with generic message
    return generateSuccessResponse(result.event, params.action);
  }

  // Handle other web requests...
}

function generateSuccessResponse(
  event: EventWithCalendarId,
  actionType: string
): GoogleAppsScript.HTML.HtmlOutput {
  const actionMap = {
    makeFree: 'made free',
    makeBusy: 'made busy',
    removeAlerts: 'alerts removed',
  };

  const message = `<p><a target="_parent" href="${event.htmlLink}">Event</a> ${actionMap[actionType] || 'updated'}.</p>`;

  const template = standardTemplate() as ResponseTemplate;
  template.status = 'success';
  template.message = message;
  template.detail = jsonOut(event);
  return responseStandard(template);
}
```

This ensures both rule processing and web requests use the same unified action system.

**Update Report type:**

```typescript
// Simplified Report type - no longer needs message field
interface Report {
  event: EventWithCalendarId;
}
```

The `applyAction()` function handles its own logging, and web handlers generate their own user-facing messages as needed.

**Remove constants from `src/config/constants.ts`:**

- `ACTION_MAKE_FREE` - Replaced by `'makeFree'` ActionType
- `ACTION_MAKE_BUSY` - Replaced by `'makeBusy'` ActionType

### 6.2 Update Shared Utilities

**Update `src/utils/formatting.ts`:**

- Change `eventActionLink` parameter type from `string` to `TemplatableActionType`
- Change `eventActionURL` parameter type from `string` to `TemplatableActionType`
- Remove hardcoded action string references

```typescript
function eventActionURL(actionType: TemplatableActionType, event: EventWithCalendarId): string {
  return (
    getProperty('selfLink') +
    '?calendarId=' +
    event.calendarId +
    '&eventId=' +
    event.id +
    '&action=' +
    actionType
  );
}

function eventActionLink(actionType: TemplatableActionType, event: EventWithCalendarId): string {
  return (
    '<a href="' +
    eventActionURL(actionType, event) +
    '">' +
    'make <em>' +
    (actionType === 'makeFree' ? 'Free' : 'Busy') +
    '</em>' +
    '</a>'
  );
}
```

### 6.3 Unified Error Handling

All issues that need user notification implement a common interface and feed into the existing nag system:

```typescript
interface Notifiable {
  type: 'jsonParseError' | 'ruleValidationError' | 'eventNotification';
  id: string; // Unique identifier for nag tracking - implementation not specified, but it must ensure that the same root cause will generate a stable identifier
  message: string; // Human-readable description for email subject/summary
  emailBody: string; // Full HTML email content with CalendarWarden signature
  timestamp: Date; // When the issue was detected
}

// Example email body structure:
function createValidationErrorEmailBody(errors: ValidationError[]): string {
  const errorList = errors.map((error) => `• ${error.path}: ${error.message}`).join('\n');

  return `
<p>CalendarWarden encountered validation errors in your rules configuration:</p>

<ul>
${errors.map((error) => `<li><strong>${error.path}</strong>: ${error.message}</li>`).join('\n')}
</ul>

<p>Please check your Script Properties and fix these issues.</p>

<hr>
<p><em>This message was sent by CalendarWarden</em></p>
<p><a href="${getProperty('selfLink')}">View CalendarWarden Script</a></p>
`;
}
```

## 7. Calendar Scoping and Rule Processing

### 7.1 Calendar Matching with Regex

- `calendarId` field is a regex pattern
- Filter events calendarId by rule's `calendarId` regex before applying matcher

### 7.2 Rule Processing Order

- Process rules in array order
- If `continue: true`, process additional rules after match
- If `continue: false` or omitted, event drops out on first match

## 8. Sync System Implementation

### 8.1 Extended Properties for Sync Tracking

**Loop Prevention**: Skip source events with `calendarWarden.sourceEventId` property (these have been sync'd from somewhere else, and should not be propagated on to other calendars)
**Search for previously Sync'd Events first**: When we have a source event and a SyncAction, first search the destination calendar for an event(s) with extended property `calendarWarden.sourceEventId` matching the source event's `eventId`.
**Update found previously Sync'd Events**: If a matching event is found in the destination calendar, ensure it matches the source (other than extended properties and description log block, which will not and should not match).
**Create new Sync'd Events if not found**: If a matching event is not found, create one in the destination calendar, then update that event's extended properties and add a log block. If the source event includes a `calendarWarden.log` extended property, append a new sync log item and update the destination's description log block.

### 8.2 Recurring Event Handling

- If matched source event has `recurringEventId`, fetch and sync the master event, with its recurrence rules to create corresponding destination recurring series
- Modified/cancelled instances not described or considered here — consider complexity and decide whether to handle these during implementation
- Note that the system currently collects 50 future events, so may collect a recurring event _instance_ but not the _master_. The master should be fetched, updated and sync'd.
- Note that multiple instances of the same master recurring event may be collected and processed, so keeping a list of processed `recurringEventId`s when we process a calendar will likely save pointlessly re-processing the same master.

## 9. Replace Hardcoded Logic

### 9.1 Convert Current Hardcoded Rule

The hardcoded logic in `processor.ts` lines 40-46 becomes a configurable rule in Script Properties:

```json
{
  "calendarId": "{{defaultCalendar}}",
  "name": "Events must be marked free or busy",
  "matcher": {
    "and": [{ "transparency": "opaque" }, { "not": { "descriptionRegex": "\\[busy\\]" } }]
  },
  "actions": [
    {
      "type": "notify",
      "template": "Event '{{event.summary}}' on {{calendar.name}} is not marked as free or busy. Please update it:\n\n{{action.makeFree.link}} | {{action.makeBusy.link}}",
      "subject": "{{calendar.name}}: {{rule.name}}"
    }
  ]
}
```

**User Action Required**: Add this rule to Script Properties ('rule' property) and remove hardcoded logic from code.

## 10. Implementation Order

### Phase 1: ActionSpec Infrastructure

1. Create ActionSpec interface and registry structure
2. Implement `makeFreeSpec`, `makeBusySpec`, `removeAlertsSpec`
3. Build `applyAction()` with automatic logging
4. Update `makeEventBe()` to use registry
5. Remove old action functions and constants

### Phase 2: Rule System Updates

1. Update Rule structure and Zod schemas
2. Implement recursive matcher evaluation
3. Add calendar regex matching
4. Integrate with existing rule processing

### Phase 3: Template System

1. Build template context and processing functions
2. Add template key validation
3. Update email generation system
4. Create `valid_rules_template.md`

### Phase 4: Advanced Actions

1. Implement notify action with template support
2. Implement sync action with Extended Properties tracking
3. Add cross-calendar operations
4. Test sync loop prevention

### Phase 5: Migration and Cleanup

1. Convert hardcoded rule to Script Properties
2. Remove all hardcoded logic from processor.ts
3. Test new system against known behaviors
4. Update error handling to use Notifiable interface

This plan provides a complete, data-driven architecture that eliminates switch statements, colocates action behavior with schemas, and provides automatic logging and type safety throughout the system.

## Summary of Key Changes

### Architecture Improvements

1. **Eliminated Switch Statements**: All action logic moves to registry-based lookup with unified `applyAction()` function
2. **Type Safety**: Action types derived from registry, with Zod validation for all rule configurations
3. **Colocation**: Each action spec contains schema, transform logic, templates, and logging in one place
4. **Automatic Logging**: Every action automatically logs to both Extended Properties (JSON) and description blocks

### New Capabilities

1. **Complex Actions**: Support for `NotifyAction` and `SyncAction` with custom configuration
2. **Template System**: Full template processing with validation and context building
3. **Recursive Matchers**: Boolean logic (`and`, `or`, `not`) for sophisticated event matching
4. **Partial Validation**: Rules can fail validation individually without breaking the entire system
5. **Loop Prevention**: Sync actions track source events to prevent infinite loops

### Implementation Strategy

The implementation follows a clear dependency order:

1. **Phase 1**: ActionSpec registry (foundation)
2. **Phase 2**: Rule system updates (matchers, validation)
3. **Phase 3**: Template system (context, processing)
4. **Phase 4**: Advanced actions (notify, sync)
5. **Phase 5**: Migration and cleanup

Each phase builds on the previous one and can be tested independently, ensuring a smooth transition from the current hardcoded system to the new data-driven architecture.

## 11. Policies

**Ensure** that the following policies are **strictly** followed:

1. Every change to an event must be logged to that event's `calendarWarden.log` extended property.
2. Every change to an event must create or replace the log block in that event's description.
3. Every notification sent to the user (currently only emails) must contain a "sig block" that identifies the sender as CalendarWarden and includes a link back to this script's GAS project page.
4. Every error (other than errors that break our notification system) must produce a Notifiable that is sent to the user through our nags system.
5. Implementing new Actions should require changes to only the new Action definition in src/actions/, and registering that action in src/actions/registry.ts. All other code locations should _build_ what they need from `ACTION_REGISTRY`, instead of requiring the user to find other locations they need to register their new action.

Note: You're welcome to argue with the user if any of these policies seems overly restrictive or silly, or if any are very difficult to follow. You absolutely should not silently ignore them.

## 12. Later feature enhancements

1. Recurring event cancelled or altered instances, if not addressed by this work
2. **Gmail Action Requests for In-Email Actions** ✨

### 12.2 Gmail Action Requests Implementation

**Documentation**: [Handling Action Requests](https://developers.google.com/workspace/gmail/markup/actions/handling-action-requests)

**Current State**: Action links in emails open new browser pages via `doGet()` handler, requiring disruptive page navigation.

**Goal**: Replace HTML links with Gmail Action Request buttons that execute actions directly in Gmail UI without page navigation.

#### 12.2.1 Architecture Changes

**Email Markup Requirements:**
- Add JSON-LD schema markup to notification emails
- Support `ConfirmAction` types for makeFree/makeBusy actions
- Include `HttpActionHandler` with action endpoint URLs

**Example Email Structure:**
```html
<html>
<head>
  <script type="application/ld+json">
  {
    "@context": "http://schema.org",
    "@type": "EmailMessage",
    "potentialAction": [
      {
        "@type": "ConfirmAction",
        "name": "Mark Free",
        "handler": {
          "@type": "HttpActionHandler",
          "url": "https://script.google.com/...?action=makeFree&calendarId=...&eventId=..."
        }
      },
      {
        "@type": "ConfirmAction",
        "name": "Mark Busy",
        "handler": {
          "@type": "HttpActionHandler",
          "url": "https://script.google.com/...?action=makeBusy&calendarId=...&eventId=..."
        }
      }
    ]
  }
  </script>
</head>
<body>
  <!-- Existing email content, HTML links removed -->
</body>
</html>
```

#### 12.2.2 Security Implementation

**Request Verification** (required for Gmail Action Requests):
```typescript
// In src/web/handlers.ts or new src/web/action-verification.ts

function verifyGmailActionRequest(request: GoogleAppsScript.Events.DoGet): boolean {
  // 1. Verify User Agent
  const userAgent = request.parameter['User-Agent'] || request.headers?.['User-Agent'];
  const expectedUA = 'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/1.0 (KHTML, like Gecko; Gmail Actions)';
  if (userAgent !== expectedUA) {
    console.log('Invalid user agent for Gmail action');
    return false;
  }

  // 2. Verify Bearer Token (extract from Authorization header)
  const authHeader = request.headers?.['Authorization'];
  if (!authHeader || !authHeader.startsWith('Bearer ')) {
    console.log('Missing or invalid bearer token');
    return false;
  }

  const bearerToken = authHeader.substring(7);
  // Verify token with Google's OAuth validation endpoint
  // https://developers.google.com/identity/protocols/oauth2/web-server#tokeninfo

  return true;
}
```

**Update doGet() Handler:**
```typescript
export function doGet(e: GoogleAppsScript.Events.DoGet): GoogleAppsScript.HTML.HtmlOutput {
  const params = extractRequestParams(e.parameter);

  // Gmail Action Request path
  if (params.action && isGmailActionRequest(e)) {
    if (!verifyGmailActionRequest(e)) {
      return generateErrorResponse(401, 'Unauthorized');
    }

    const action = createSimpleAction(params.action);
    const event = getCalendarEvent(params.calendarId, params.eventId);
    const result = applyAction(action, event);

    // Return 200 OK response (Gmail expects minimal response)
    return generateGmailActionResponse(result.event, params.action);
  }

  // Handle other web requests...
}
```

#### 12.2.3 Template System Updates

**Update Action Template Generators:**
```typescript
// In src/actions/make-free.ts and make-busy.ts

templateGenerators: (event: EventWithCalendarId) => ({
  [`action.${ACTION_TYPE}.schema`]: eventActionSchema(ACTION_TYPE, event),
  // Remove old link/url generators
}),
```

**New Utility Function:**
```typescript
// In src/utils/formatting.ts

export function eventActionSchema(action: ActionType, event: EventWithCalendarId): string {
  return JSON.stringify({
    "@type": "ConfirmAction",
    "name": action === ACTION_TYPE.makeFree ? "Mark Free" : "Mark Busy",
    "handler": {
      "@type": "HttpActionHandler",
      "url": eventActionURL(action, event)
    }
  });
}
```

**Update Email Generation:**
```typescript
// In src/email/templates.ts or notification service

function wrapEmailWithActionSchema(htmlBody: string, actions: string[]): string {
  return `
<html>
<head>
  <script type="application/ld+json">
  {
    "@context": "http://schema.org",
    "@type": "EmailMessage",
    "potentialAction": [${actions.join(',\n      ')}]
  }
  </script>
</head>
<body>
  ${htmlBody}
</body>
</html>
  `;
}
```

#### 12.2.4 Code Cleanup

**Remove Old HTML Link Functions:**
- Remove `eventActionLink()` from formatting.ts (replaced by schema)
- Update `eventSummary()` to remove action link generation
- Clean up template variables that referenced `.link` properties

#### 12.2.5 Testing Requirements

1. **Manual Gmail Testing:**
   - Send test notifications to Gmail account
   - Verify action buttons appear in Gmail UI
   - Test actions execute correctly

2. **Security Testing:**
   - Verify bearer token validation
   - Test rejection of requests without proper auth
   - Ensure user agent checking works

3. **Response Validation:**
   - Confirm 200 OK responses for successful actions
   - Test error codes (400, 401, 404)
   - Verify Gmail displays appropriate feedback

#### 12.2.6 Implementation Order

1. Add JSON-LD schema generation utilities
2. Update email templates to include action schemas
3. Remove old HTML link generation code
4. Implement request verification in doGet()
5. Add Gmail-specific response handlers
6. Test with real Gmail account
7. Document schema.org markup requirements

#### 12.2.7 Limitations & Considerations

- **Gmail Only**: Action buttons only work in Gmail
- **Schema.org Evolution**: Some schemas still in standardization, may change
- **Security Overhead**: Bearer token verification adds complexity
- **Testing Challenges**: Requires real Gmail account for full testing
- **Documentation**: Limited official examples beyond ConfirmAction

#### 12.2.8 Future Enhancements

- Support for more complex action types (ViewAction, SaveAction)
- Parameterized actions (e.g., "Postpone for X hours")
- Action response feedback in Gmail UI
- Analytics tracking for action usage

---

## 🔄 IMPLEMENTATION PROGRESS

### ✅ COMPLETED PHASES

**PHASE 1: ActionSpec Infrastructure** ✅ COMPLETE

- ✅ Built complete ActionSpec registry system with type-safe auto-generation
- ✅ Implemented unified applyAction() function with automatic logging
- ✅ Achieved Policy 5 compliance (single-location action registration)
- ✅ Updated web handlers to use new action system
- ✅ All basic actions (makeFree, makeBusy, removeAlerts) working

**PHASE 2: Rule System Updates** ✅ COMPLETE

- ✅ Created recursive matcher system (PrimitiveMatcher, RecursiveMatcher types)
- ✅ Built evaluateRecursiveMatcher() function supporting boolean logic (and, or, not)
- ✅ Updated Rule structure with new recursive matchers and ActionSchema
- ✅ ELIMINATED ALL LEGACY COMPATIBILITY CODE - System now works as if built from scratch
- ✅ Comprehensive cleanup: removed 6+ legacy files, simplified all type definitions
- ✅ Fixed TypeScript configuration to properly handle all files with ESLint

**PHASE 3: Template System** ✅ COMPLETE

- ✅ Implemented buildTemplateContext() and processTemplate() functions in `src/utils/templates.ts`
- ✅ Added comprehensive template key validation system in `src/utils/template-validation.ts`
- ✅ Created template generators for actions with dynamic context building
- ✅ Integrated template validation with rule validation system
- ✅ Added getAvailableTemplateKeys() function for validation feedback
- ✅ All template placeholders properly validated against available context

**PHASE 4: Advanced Actions** ✅ COMPLETE

- ✅ Implemented notify action with full template support in `src/actions/notify.ts`
- ✅ Implemented sync action with Extended Properties tracking in `src/actions/sync.ts`
- ✅ Added cross-calendar sync operations with loop prevention
- ✅ Integrated notification service in `src/notifications/service.ts`
- ✅ Added Notifiable interface and error handling system
- ✅ Extended Properties tracking for sync source/destination management
- ✅ Event change detection and sync update handling

**PHASE 5: Migration and Cleanup** ❌ **INCOMPLETE**

- ✅ Converted hardcoded rule in processor.ts (lines 54-60) to configuration-driven system
- ❌ **CRITICAL GAP**: Rule validation errors are NOT sent through Notifiable interface (TODO at processor.ts:57 remains)
- ❌ Missing comprehensive validation error email body generation - errors only logged to console
- ✅ Removed all hardcoded action logic from processor
- ✅ System now fully data-driven and configuration-based

**PHASE 6: Review**

- Review all code against this document and particularly our policies.
- Ensure all tests pass, none are skipped, and review the tests against this doc — all important functionality should be verfied in the tests.
- Ensure `npm run check` passes.

### ⚠️ PROJECT STATUS: **CRITICAL GAP IDENTIFIED**

**ISSUE**: Despite claims of completion, rule validation errors create a silent failure mode that violates Policy #4. Users will not receive notifications about configuration errors, leading to system failures going unnoticed.

### 📋 OUTSTANDING TODO MARKERS

Based on comprehensive TODO analysis, the following items require attention:

**Critical Implementation Gap:**

- `src/calendar/processor.ts:57` - Rule validation errors not sent through nag system (Policy #4 violation)

**Architectural Improvements Needed:**

- `src/notifications/nag.ts:5-9` - Primitive rule UID generation (needs proper hashing)
- `src/rules/parser.ts:4-10` - Manual error handling should use Zod transforms
- `src/actions/utils.ts:42` - SimpleActionType should be auto-generated from registry

**Quick Fixes:**

- `src/actions/utils.ts:114` - Replace deepEqual with Lodash implementation
- `src/utils/helpers.ts:1` - Add type assertion version of assert function
- `src/types/http.ts:32` - Clean up Properties interface documentation
- `src/types/calendar.ts:4` - Investigate GAS type inheritance optimization
- `src/rules/storage.ts:12-14` - Consider direct Zod string parsing

**Test Coverage Issues:**

- 9 skipped processor tests need updating for new notification systems
- Missing test coverage for rule validation error notifications

**Quality Metrics (Current State):**

- ✅ 51 tests passing, 9 legacy tests skipped (needs update)
- ✅ Zero errors, zero warnings in linting, formatting, and type checking
- ❌ Policy #4 violation: Rule validation errors not sent to user
- ✅ Clean architecture with no backward compatibility overhead
- ✅ Registry-driven system eliminates all switch statements
- ✅ Complete template system with validation and error handling
- ✅ Cross-calendar sync with loop prevention
- ✅ Automatic event logging to Extended Properties and description blocks

The Calendar Warden refactoring established a solid data-driven architecture but has a critical gap in error notification that must be addressed to prevent silent failures.
