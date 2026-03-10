import { CALENDAR_RULES_PROPERTY } from '../config/constants';
import { NOTIFIABLE_KIND } from '../types/rules';
import type { Notifiable, Result, Rule } from '../types';
import { StringToRulesSchema } from './schema';

export function getRulesFromProperties(): Result<
  { rules: Rule[]; notifiables: Notifiable[] },
  Error
> {
  const rulesJson = PropertiesService.getScriptProperties().getProperty(CALENDAR_RULES_PROPERTY);
  if (!rulesJson) {
    // No rules configured - notify the user
    const notifiable: Notifiable = {
      kind: NOTIFIABLE_KIND.ruleValidationError,
      id: 'no-rules-configured',
      message: 'No rules configured',
      details:
        `<p><strong>No calendar rules found:</strong></p>` +
        `<p>CalendarWarden is running but no rules are configured in Script ` +
        `Properties.</p>` +
        `<p>Please add rules to the '${CALENDAR_RULES_PROPERTY}' property to ` +
        `enable calendar monitoring.</p>`,
      timestamp: new Date(),
    };
    return { ok: true, value: { rules: [], notifiables: [notifiable] } };
  }

  try {
    // Use the new StringToRulesSchema that handles JSON parsing and validation errors
    // by converting them to Notifiable objects for the nag system
    const result = StringToRulesSchema.parse(rulesJson);
    return { ok: true, value: result };
  } catch (e) {
    // This should rarely happen as StringToRulesSchema handles most error cases internally
    return { ok: false, error: e instanceof Error ? e : new Error(String(e)) };
  }
}
