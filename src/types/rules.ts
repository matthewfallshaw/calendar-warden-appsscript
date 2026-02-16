// Transparency constants (P5 compliance - no magic strings)
export const TRANSPARENCY = {
  transparent: 'transparent',
  opaque: 'opaque',
} as const;

export type TransparencyValue = (typeof TRANSPARENCY)[keyof typeof TRANSPARENCY];

// Recursive matcher system
// Use type system to prevent empty matchers - require at least one condition
export type PrimitiveMatcher =
  | { summaryRegex: RegExp; descriptionRegex?: RegExp; transparency?: TransparencyValue }
  | { summaryRegex?: RegExp; descriptionRegex: RegExp; transparency?: TransparencyValue }
  | { summaryRegex?: RegExp; descriptionRegex?: RegExp; transparency: TransparencyValue };

export type RecursiveMatcher =
  | PrimitiveMatcher
  | { and: [RecursiveMatcher, ...RecursiveMatcher[]] } // At least one element
  | { or: [RecursiveMatcher, ...RecursiveMatcher[]] } // At least one element
  | { not: RecursiveMatcher };

// Rule structure
export interface Rule {
  calendarId: RegExp; // Regex pattern for matching calendar IDs
  name: string; // For notification grouping
  matcher: RecursiveMatcher; // Recursive boolean logic for event matching
  actions: import('../actions/Action').Action[]; // Array of baked Actions
  continue?: boolean; // If true, continue processing other rules after match
}

/**
 * Interface for notifications that can be sent through the nag system
 */
// TODO: Does this belong to notifications, rather than rules?
export interface Notifiable {
  /* TODO:
  Missing 'rules-not-array', and we're using different strings at
  src/notifications/schema.ts:StringToRulesSchema
  Please avoid using magic strings like this — use the type system!
  */

  type: 'jsonParseError' | 'ruleValidationError' | 'eventNotification';
  id: string; // Unique identifier for nag tracking
  message: string; // Short subject/summary line
  details?: string; // Optional richer content (HTML fragment) for this message
  timestamp: Date; // When the issue was detected
}
