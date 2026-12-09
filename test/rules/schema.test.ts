import { describe, it, expect, vi } from 'vitest';
import { readFileSync } from 'fs';
import { join } from 'path';
import { StringToRulesSchema } from '../../src/rules/schema';

// Mock the getCalendarWardenSignature function
vi.mock('../../src/actions/utils', () => ({
  getCalendarWardenSignature: () => '<p><em>This message was sent by CalendarWarden</em></p>',
}));

describe('StringToRulesSchema', () => {
  describe('JSON parsing errors', () => {
    it('should convert JSON parse errors to notifiables', () => {
      const invalidJson = '{ invalid json }';

      const result = StringToRulesSchema.parse(invalidJson);

      expect(result.rules).toHaveLength(0);
      expect(result.notifiables).toHaveLength(1);
      expect(result.notifiables[0].kind).toBe('jsonParseError');
      expect(result.notifiables[0].message).toBe('Rules configuration JSON parse error');
      expect(result.notifiables[0].details).toContain('JSON parsing error');
    });

    it('should handle empty or malformed JSON', () => {
      const result = StringToRulesSchema.parse('');

      expect(result.rules).toHaveLength(0);
      expect(result.notifiables).toHaveLength(1);
      expect(result.notifiables[0].kind).toBe('jsonParseError');
    });
  });

  describe('array validation', () => {
    it('should convert non-array data to notifiables', () => {
      const nonArrayData = JSON.stringify({ not: 'an array' });

      const result = StringToRulesSchema.parse(nonArrayData);

      expect(result.rules).toHaveLength(0);
      expect(result.notifiables).toHaveLength(1);
      expect(result.notifiables[0].kind).toBe('ruleValidationError');
      expect(result.notifiables[0].message).toBe('Rules configuration must be an array');
      expect(result.notifiables[0].details).toContain('must be an array');
    });
  });

  describe('rule validation', () => {
    it('should successfully parse valid rules', () => {
      const validRules = JSON.stringify([
        {
          calendarId: 'test@example.com',
          name: 'Test Rule',
          matcher: { transparency: 'opaque' },
          actions: ['makeFree'],
        },
      ]);

      const result = StringToRulesSchema.parse(validRules);

      expect(result.rules).toHaveLength(1);
      expect(result.notifiables).toHaveLength(0);
      expect(result.rules[0].name).toBe('Test Rule');
      expect(result.rules[0].calendarId).toBeInstanceOf(RegExp);
    });

    it('should convert rule validation errors to notifiables', () => {
      const invalidRules = JSON.stringify([
        {
          // Missing required fields
          name: 'Incomplete Rule',
        },
        {
          calendarId: 'test@example.com',
          name: 'Valid Rule',
          matcher: { transparency: 'opaque' },
          actions: ['makeFree'],
        },
      ]);

      const result = StringToRulesSchema.parse(invalidRules);

      expect(result.rules).toHaveLength(1); // One valid rule
      expect(result.notifiables).toHaveLength(1); // One invalid rule
      expect(result.notifiables[0].kind).toBe('ruleValidationError');
      expect(result.notifiables[0].message).toBe('Rule 1 validation failed');
      expect(result.notifiables[0].details).toContain('Validation errors in rule 1');
    });

    it('should handle multiple rule validation errors', () => {
      const invalidRules = JSON.stringify([
        { name: 'Missing fields' },
        { calendarId: 'invalid(regex', name: 'Invalid regex' },
      ]);

      const result = StringToRulesSchema.parse(invalidRules);

      expect(result.rules).toHaveLength(0);
      expect(result.notifiables).toHaveLength(2);
      expect(result.notifiables[0].message).toBe('Rule 1 validation failed');
      expect(result.notifiables[1].message).toBe('Rule 2 validation failed');
    });
  });

  describe('mixed scenarios', () => {
    it('should handle partial success with some valid and some invalid rules', () => {
      const mixedRules = JSON.stringify([
        {
          calendarId: 'valid@example.com',
          name: 'Valid Rule',
          matcher: { transparency: 'opaque' },
          actions: ['makeFree'],
        },
        { name: 'Invalid Rule' }, // Missing required fields
      ]);

      const result = StringToRulesSchema.parse(mixedRules);

      expect(result.rules).toHaveLength(1);
      expect(result.notifiables).toHaveLength(1);
      expect(result.rules[0].name).toBe('Valid Rule');
      expect(result.notifiables[0].message).toBe('Rule 2 validation failed');
    });

    it('should handle empty array', () => {
      const emptyArray = JSON.stringify([]);

      const result = StringToRulesSchema.parse(emptyArray);

      expect(result.rules).toHaveLength(0);
      expect(result.notifiables).toHaveLength(0);
    });
  });

  describe('notifiable properties', () => {
    it('should generate unique IDs for different errors', () => {
      const invalidRules = JSON.stringify([{ name: 'Error 1' }, { name: 'Error 2' }]);

      const result = StringToRulesSchema.parse(invalidRules);

      expect(result.notifiables).toHaveLength(2);
      expect(result.notifiables[0].id).not.toBe(result.notifiables[1].id);
      expect(result.notifiables[0].id).toContain('rule-validation-error-');
      expect(result.notifiables[1].id).toContain('rule-validation-error-');
    });

    it('should include timestamp for all notifiables', () => {
      const invalidJson = '{ invalid }';

      const result = StringToRulesSchema.parse(invalidJson);

      expect(result.notifiables[0].timestamp).toBeInstanceOf(Date);
      expect(result.notifiables[0].timestamp.getTime()).toBeCloseTo(Date.now(), -2); // Within ~100ms
    });
  });
});

describe('target-rules.json', () => {
  it('is valid', () => {
    const json = readFileSync(join(__dirname, '../../target-rules.json'), 'utf8');

    const { rules, notifiables } = StringToRulesSchema.parse(json);

    expect(notifiables).toEqual([]);
    expect(rules).toHaveLength(JSON.parse(json).length);
  });
});
