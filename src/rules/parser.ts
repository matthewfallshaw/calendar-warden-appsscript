import type { Actions, Matcher, RawMatcher, RawRule, Result, Rule } from '../types';
import { TransparencyAction } from '../types';

function parseMatcher(raw: RawMatcher): Result<Matcher, Error> {
  try {
    return {
      ok: true,
      value: {
        calendarId: raw.calendarId,
        summaryRegex: new RegExp(raw.summaryRegex),
        descriptionRegex: new RegExp(raw.descriptionRegex),
      },
    };
  } catch (e) {
    return {
      ok: false,
      error: new Error(`Invalid regex in matcher: ${e instanceof Error ? e.message : String(e)}`),
    };
  }
}

function parseActions(actions: unknown): Result<Actions, Error> {
  if (typeof actions !== 'object' || actions === null) {
    return { ok: false, error: new Error('Actions must be an object') };
  }

  const actionObj = actions as Record<string, unknown>;

  if ('removeAlerts' in actionObj && typeof actionObj.removeAlerts !== 'boolean') {
    return { ok: false, error: new Error('removeAlerts must be a boolean') };
  }

  if (
    'transparency' in actionObj &&
    !Object.values(TransparencyAction).includes(actionObj.transparency as TransparencyAction)
  ) {
    return {
      ok: false,
      error: new Error(
        `transparency must be either "${TransparencyAction.MakeFree}" ` +
          `or "${TransparencyAction.MakeBusy}"`
      ),
    };
  }

  return { ok: true, value: actionObj as Actions };
}

export function parseRule(raw: RawRule): Result<Rule, Error> {
  const matcherResult = parseMatcher(raw.matcher);
  if (!matcherResult.ok) {
    return matcherResult;
  }

  const actionsResult = parseActions(raw.actions);
  if (!actionsResult.ok) {
    return actionsResult;
  }

  return { ok: true, value: { matcher: matcherResult.value, actions: actionsResult.value } };
}

export function generateRuleUid(rule: RawRule): string {
  const str = JSON.stringify({
    c: rule.matcher.calendarId,
    s: rule.matcher.summaryRegex,
    d: rule.matcher.descriptionRegex,
    r: rule.actions.removeAlerts,
    t: rule.actions.transparency,
  });
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5,
    str,
    Utilities.Charset.UTF_8
  );
  return bytes.map((b) => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}
