import type { Rule } from '../types/rules';
import { getAvailableTemplateKeys } from './templates';
import { getProperty } from '../config/properties';

/**
 * Validation error for template strings
 */
export interface ValidationError {
  path: string;
  message: string;
  code: string;
}

/**
 * Validates all template strings in a rule's actions
 */
export function validateRuleTemplates(rule: Rule): ValidationError[] {
  const errors: ValidationError[] = [];
  const availableKeys = getAvailableTemplateKeys(rule);

  rule.actions.forEach((action, actionIndex) => {
    // Check if this is a notify action with templates
    if (action.type === 'notify') {
      const notifyAction = action as { template?: string; subject?: string };

      if (notifyAction.template) {
        const templateErrors = validateTemplateString(notifyAction.template, availableKeys);
        errors.push(
          ...templateErrors.map((error) => ({
            path: `actions[${actionIndex}].template`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }

      if (notifyAction.subject) {
        const subjectErrors = validateTemplateString(notifyAction.subject, availableKeys);
        errors.push(
          ...subjectErrors.map((error) => ({
            path: `actions[${actionIndex}].subject`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }
    }

    // Check if this is a sync action with templates
    if (action.type === 'sync') {
      const syncAction = action as unknown as {
        summaryTransform?: string;
        descriptionTransform?: string;
        eventLogTemplate?: string;
      };

      if (syncAction.summaryTransform) {
        const summaryErrors = validateTemplateString(syncAction.summaryTransform, availableKeys);
        errors.push(
          ...summaryErrors.map((error) => ({
            path: `actions[${actionIndex}].summaryTransform`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }

      if (syncAction.descriptionTransform) {
        const descErrors = validateTemplateString(syncAction.descriptionTransform, availableKeys);
        errors.push(
          ...descErrors.map((error) => ({
            path: `actions[${actionIndex}].descriptionTransform`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }

      if (syncAction.eventLogTemplate) {
        const logErrors = validateTemplateString(syncAction.eventLogTemplate, availableKeys);
        errors.push(
          ...logErrors.map((error) => ({
            path: `actions[${actionIndex}].eventLogTemplate`,
            message: error,
            code: 'invalid_template',
          }))
        );
      }
    }
  });

  return errors;
}

/**
 * Validates a template string against available context keys
 */
export function validateTemplateString(template: string, availableKeys: string[]): string[] {
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;
  const errors: string[] = [];
  let match;

  while ((match = regex.exec(template)) !== null) {
    const placeholder = match[1];
    if (!availableKeys.includes(placeholder)) {
      errors.push(`Unknown placeholder: ${placeholder}. Available: ${availableKeys.join(', ')}`);
    }
  }

  return errors;
}

/**
 * Rule validation result interface
 */
export interface RuleValidationResult {
  validRules: Rule[];
  invalidRules: { rule: unknown; errors: ValidationError[]; index: number }[];
  parseError?: string;
}

/**
 * Creates email body for validation errors
 */
export function createValidationErrorEmailBody(errors: ValidationError[]): string {
  return `
<p>CalendarWarden encountered validation errors in your rules configuration:</p>

<ul>
${errors.map((error) => `<li><strong>${error.path}</strong>: ${error.message}</li>`).join('\n')}
</ul>

<p>Please check your Script Properties and fix these issues.</p>

<hr>
<p><em>This message was sent by CalendarWarden</em></p>
<p><a href="${getProperty('selfLink')}">View CalendarWarden Script</a></p>
`;
}
