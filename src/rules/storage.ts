import { CALENDAR_RULES_PROPERTY } from '../config/constants';
import type { Notifiable, Result, Rule } from '../types';
import { StringToRulesSchema } from './schema';

export function getRulesFromProperties(): Result<
  { rules: Rule[]; notifiables: Notifiable[] },
  Error
> {
  const rulesJson = PropertiesService.getScriptProperties().getProperty(CALENDAR_RULES_PROPERTY);
  if (!rulesJson) {
    // TODO: What!? If no rules, then `ok: true`? Surely this is an error that needs to become a Notifiable!
    return { ok: true, value: { rules: [], notifiables: [] } };
  }

  // TODO: Zod `parse` in a try block seems worse than Zod `safeparse`!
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
