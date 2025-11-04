// Recursive matcher system
export type PrimitiveMatcher = {
  summaryRegex?: RegExp;
  descriptionRegex?: RegExp;
  transparency?: 'transparent' | 'opaque';
  // add any required other basic tests that can be applied to EventWithCalendarIds
};

export type RecursiveMatcher =
  | PrimitiveMatcher
  | { and: RecursiveMatcher[] }
  | { or: RecursiveMatcher[] }
  | { not: RecursiveMatcher };

// Rule structure
export interface Rule {
  calendarId: RegExp; // Regex pattern for matching calendar IDs
  name: string; // For notification grouping
  matcher: RecursiveMatcher; // Recursive boolean logic for event matching
  actions: import('../actions/Action').Action[]; // Array of baked Actions
  continue?: boolean; // If true, continue processing other rules after match
}

export interface NagIssue {
  type: 'rule' | 'event';
  nagKey: string;
  item: { rule: unknown; error: Error } | import('./calendar').EventWithCalendarId;
}

export interface AllIssuesAnalysis {
  /* TODO:
  Can I check what you mean by each of these properties?
  Is `needsEmail` exactly equal to `issuesToNag.length > 0`? (if so, do we need this property?)
  Is `issuesSkipped` a list of Notifiables with a last nagged property less than `NAG_INTERVAL_MS` ago? (Determined after processing the IO to work that out?)
  Why is this interface still using the old "Issues" terminology, instead of the new "Notifiables"?
  */
  needsEmail: boolean;
  allIssues: NagIssue[];
  issuesToNag: NagIssue[];
  issuesSkipped: NagIssue[];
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
  message: string; // HTML message fragment for inclusion in email
  timestamp: Date; // When the issue was detected
}
