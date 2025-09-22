export interface RawMatcher {
  calendarId: string;
  summaryRegex: string;
  descriptionRegex: string;
}

export interface Matcher {
  calendarId: string;
  summaryRegex: RegExp | undefined;
  descriptionRegex: RegExp | undefined;
}

export enum TransparencyAction {
  MakeFree = 'makeFree',
  MakeBusy = 'makeBusy',
}

export interface Actions {
  removeAlerts?: boolean;
  transparency?: TransparencyAction;
}

export interface RawRule {
  matcher: RawMatcher;
  actions: Actions;
}

export interface Rule {
  matcher: Matcher;
  actions: Actions;
}

export type ParsedRules = {
  validRules: Rule[];
  invalidRules: { rule: RawRule; error: Error }[];
};

export interface NagIssue {
  type: 'rule' | 'event';
  nagKey: string;
  item: { rule: RawRule; error: Error } | import('./calendar').EventWithCalendarId;
}

export interface AllIssuesAnalysis {
  needsEmail: boolean;
  allIssues: NagIssue[];
  issuesToNag: NagIssue[];
  issuesSkipped: NagIssue[];
}
