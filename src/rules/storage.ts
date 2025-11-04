import { CALENDAR_RULES_PROPERTY } from '../config/constants';
import type { Result, Rule, Notifiable } from '../types';
import { StringToRulesSchema } from './schema';

export function getRulesFromProperties(): Result<
  { rules: Rule[]; notifiables: Notifiable[] },
  Error
> {
  const rulesJson = PropertiesService.getScriptProperties().getProperty(CALENDAR_RULES_PROPERTY);
  if (!rulesJson) {
    return { ok: true, value: { rules: [], notifiables: [] } };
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
