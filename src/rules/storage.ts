import type { Result, ParsedRules, RawRule } from '../types';
import { CALENDAR_RULES_PROPERTY } from '../config/constants';
import { parseRule } from './parser';

export function getRulesFromProperties(): Result<ParsedRules, Error> {
  const rulesJson = PropertiesService.getScriptProperties().getProperty(CALENDAR_RULES_PROPERTY);
  if (!rulesJson) return { ok: true, value: { validRules: [], invalidRules: [] } };

  try {
    const rawRules: RawRule[] = JSON.parse(rulesJson);
    if (!Array.isArray(rawRules)) {
      return { ok: false, error: new Error('Rules must be an array') };
    }

    const parsedRules = rawRules.reduce(
      (acc: ParsedRules, rawRule) => {
        const result = parseRule(rawRule);
        if (result.ok) {
          acc.validRules.push(result.value);
        } else {
          acc.invalidRules.push({ rule: rawRule, error: result.error });
        }
        return acc;
      },
      { validRules: [], invalidRules: [] }
    );

    return { ok: true, value: parsedRules };
  } catch (e) {
    return { ok: false, error: e instanceof Error ? e : new Error(String(e)) };
  }
}
