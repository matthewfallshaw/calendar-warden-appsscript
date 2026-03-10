import { z } from 'zod';
import { ActionSchema } from '../actions/registry';
import stringify from 'json-stable-stringify';
import {
  NOTIFIABLE_KIND,
  TRANSPARENCY,
  type RecursiveMatcher,
  type Rule,
  type Notifiable,
} from '../types/rules';

/**
 * Generate a deterministic hash-based ID for consistent nag tracking
 */
function generateStableId(data: unknown, prefix: string): string {
  const dataString = stringify(data) || '';

  // Use SHA-256 in Google Apps Script environment, simple hash for tests
  if (typeof Utilities !== 'undefined') {
    const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, dataString);
    const hexHash = hash.map((byte) => (byte & 0xff).toString(16).padStart(2, '0')).join('');
    return `${prefix}-${hexHash.substring(0, 12)}`;
  } else {
    // Simple hash for testing environment
    let hash = 0;
    for (let i = 0; i < dataString.length; i++) {
      const char = dataString.charCodeAt(i);
      hash = (hash << 5) - hash + char;
      hash = hash & hash; // Convert to 32-bit integer
    }
    return `${prefix}-${Math.abs(hash).toString(16).substring(0, 8)}`;
  }
}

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

// Processed schema with RegExp objects - use discriminated union to require at least one field
const PrimitiveMatcherSchema = z.union([
  z.object({
    summaryRegex: RegexSchema,
    descriptionRegex: RegexSchema.optional(),
    transparency: z.enum([TRANSPARENCY.transparent, TRANSPARENCY.opaque]).optional(),
  }),
  z.object({
    summaryRegex: RegexSchema.optional(),
    descriptionRegex: RegexSchema,
    transparency: z.enum([TRANSPARENCY.transparent, TRANSPARENCY.opaque]).optional(),
  }),
  z.object({
    summaryRegex: RegexSchema.optional(),
    descriptionRegex: RegexSchema.optional(),
    transparency: z.enum([TRANSPARENCY.transparent, TRANSPARENCY.opaque]),
  }),
]);

// Recursive matcher schema
const RecursiveMatcherSchema: z.ZodType<RecursiveMatcher> = z.lazy(() =>
  z.union([
    PrimitiveMatcherSchema,
    z.object({ and: z.tuple([RecursiveMatcherSchema]).rest(RecursiveMatcherSchema) }),
    z.object({ or: z.tuple([RecursiveMatcherSchema]).rest(RecursiveMatcherSchema) }),
    z.object({ not: RecursiveMatcherSchema }),
  ])
);

// Rule schema - ActionSchema transforms ActionInvocations → Actions
const RuleSchema = z.object({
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
        kind: NOTIFIABLE_KIND.jsonParseError,
        id: generateStableId(jsonString, 'json-parse-error'),
        message: 'Rules configuration JSON parse error',
        details:
          `<p><strong>JSON parsing error in rules configuration:</strong></p>` +
          `<p><code>${parseError.message}</code></p>` +
          `<p>Please check your Script Properties and ensure the 'rules' ` +
          `property contains valid JSON.</p>`,
        timestamp: new Date(),
      });

      // Return early - can't continue without valid JSON
      return { rules, notifiables };
    }

    // Step 2: Ensure we have an array
    if (!Array.isArray(rulesData)) {
      notifiables.push({
        kind: NOTIFIABLE_KIND.ruleValidationError,
        id: generateStableId(rulesData, 'rules-not-array'),
        message: 'Rules configuration must be an array',
        details:
          `<p><strong>Rules configuration error:</strong></p>` +
          `<p>The rules configuration must be an array of rule objects, ` +
          `but received: ${typeof rulesData}</p>` +
          `<p>Please ensure your rules configuration follows the expected format.</p>`,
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
          kind: NOTIFIABLE_KIND.ruleValidationError,
          id: generateStableId({ index, rule: ruleData }, 'rule-validation-error'),
          message: `Rule ${index + 1} validation failed`,
          details: `
            <p><strong>Validation errors in rule ${index + 1}:</strong></p>
            <div>${errorDetails}</div>
            <p><strong>Rule content:</strong></p>
            <pre><code>${JSON.stringify(ruleData, null, 2)}</code></pre>
            <p>Please fix these validation errors in your Script Properties.</p>
          `,
          timestamp: new Date(),
        });
      }
    });

    return { rules, notifiables };
  });
