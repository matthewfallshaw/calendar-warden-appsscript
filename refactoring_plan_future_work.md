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
