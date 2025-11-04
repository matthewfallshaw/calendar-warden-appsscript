import { z } from 'zod';
import { ActionSchema } from '../actions/registry';
import { getCalendarWardenSignature } from '../actions/utils';
import type { Notifiable, RecursiveMatcher, Rule } from '../types/rules';

// Transform strings to RegExp objects with validation
const RegexSchema = z.string().transform((val, ctx) => {
  try {
    return new RegExp(val);
  } catch (e) {
    ctx.addIssue({
      code: 'custom',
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
const RecursiveMatcherSchema: z.ZodType<RecursiveMatcher> = z.lazy(() =>
  z.union([
    PrimitiveMatcherSchema,
    z.object({ and: z.array(RecursiveMatcherSchema) }),
    z.object({ or: z.array(RecursiveMatcherSchema) }),
    z.object({ not: RecursiveMatcherSchema }),
  ])
);

// Rule schema - ActionSchema transforms ActionInvocations → Actions
export const RuleSchema = z.object({
  calendarId: RegexSchema,
  name: z.string(),
  matcher: RecursiveMatcherSchema,
  actions: z.array(ActionSchema), // ActionSchema transforms ActionInvocations → Actions
  continue: z.boolean().optional(),
});

/**
 * Enhanced string-to-rules schema that handles JSON parsing and validation errors
 * by converting them to Notifiable objects for the nag system
 */
export const StringToRulesSchema = z
  .string()
  .transform((jsonString): { rules: Rule[]; notifiables: Notifiable[] } => {
    const notifiables: Notifiable[] = [];
    const rules: Rule[] = [];

    // Step 1: Handle JSON parsing
    let rulesData: unknown;
    try {
      rulesData = JSON.parse(jsonString);
    } catch (error) {
      // JSON parse error becomes a Notifiable
      const parseError = error instanceof Error ? error : new Error(String(error));
      notifiables.push({
        type: 'jsonParseError',
        // TODO: No, this will generate a new ID each time. Use a hash of the JSON string instead.
        id: `json-parse-error-${Date.now()}`,
        message: 'Rules configuration JSON parse error',
        emailBody:
          `<p><strong>CalendarWarden encountered a JSON parsing error in ` +
          `your rules configuration:</strong></p>` +
          `<p><code>${parseError.message}</code></p>` +
          `<p>Please check your Script Properties and ensure the 'rules' ` +
          `property contains valid JSON.</p>` +
          getCalendarWardenSignature(),
        timestamp: new Date(),
      });

      // Return early - can't continue without valid JSON
      return { rules, notifiables };
    }

    // Step 2: Ensure we have an array
    if (!Array.isArray(rulesData)) {
      notifiables.push({
        type: 'ruleValidationError',
        id: generateStableId(rulesData, 'rules-not-array'),
        message: 'Rules configuration must be an array',
        emailBody:
          `<p><strong>CalendarWarden rules configuration error:</strong></p>` +
          `<p>The rules configuration must be an array of rule objects, ` +
          `but received: ${typeof rulesData}</p>` +
          `<p>Please ensure your rules configuration follows the expected format.</p>` +
          getCalendarWardenSignature(),
        timestamp: new Date(),
      });

      return { rules, notifiables };
    }

    // Step 3: Validate each rule individually
    rulesData.forEach((ruleData, index) => {
      const result = RuleSchema.safeParse(ruleData);

      if (result.success) {
        rules.push(result.data);
      } else {
        // Rule validation error becomes a Notifiable
        const errorDetails = result.error.issues
          .map((issue) => `• <strong>${issue.path.join('.')}</strong>: ${issue.message}`)
          .join('<br>');

        notifiables.push({
          type: 'ruleValidationError',
          id: generateStableId({ index, rule: ruleData }, 'rule-validation-error'),
          message: `Rule ${index + 1} validation failed`,
          emailBody: `
          <p><strong>CalendarWarden found validation errors in rule ${index + 1}:</strong></p>
          <div>${errorDetails}</div>
          <p><strong>Rule content:</strong></p>
          <pre><code>${JSON.stringify(ruleData, null, 2)}</code></pre>
          <p>Please fix these validation errors in your Script Properties.</p>
          ${getCalendarWardenSignature()}
        `,
          timestamp: new Date(),
        });
      }
    });

    return { rules, notifiables };
  });
