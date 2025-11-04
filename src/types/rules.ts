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
  needsEmail: boolean;
  allIssues: NagIssue[];
  issuesToNag: NagIssue[];
  issuesSkipped: NagIssue[];
}

/**
 * Interface for notifications that can be sent through the nag system
 */
export interface Notifiable {
  type: 'jsonParseError' | 'ruleValidationError' | 'eventNotification';
  id: string; // Unique identifier for nag tracking
  message: string; // HTML message fragment for inclusion in email
  timestamp: Date; // When the issue was detected
}
