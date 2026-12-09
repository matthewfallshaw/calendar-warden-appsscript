import { describe, it, expect } from 'vitest';
import { processTemplate } from '../../src/utils/templates';

describe('processTemplate', () => {
  describe('variable substitution', () => {
    it('replaces a single placeholder with the context value', () => {
      expect(processTemplate('Hello {{name}}', { name: 'World' })).toBe('Hello World');
    });

    it('replaces multiple different placeholders', () => {
      const template = '{{event.summary}} in {{calendar.name}}';
      const context = { 'event.summary': 'Meeting', 'calendar.name': 'Work' };
      expect(processTemplate(template, context)).toBe('Meeting in Work');
    });

    it('replaces the same placeholder appearing multiple times', () => {
      const template = '{{name}} meets {{name}}';
      expect(processTemplate(template, { name: 'Alice' })).toBe('Alice meets Alice');
    });

    it('handles dotted keys (event.summary style)', () => {
      const template = 'Event: {{event.summary}}, Status: {{event.status}}';
      const context = { 'event.summary': 'Standup', 'event.status': 'confirmed' };
      expect(processTemplate(template, context)).toBe('Event: Standup, Status: confirmed');
    });

    it('allows whitespace inside braces', () => {
      expect(processTemplate('{{ name }}', { name: 'padded' })).toBe('padded');
      expect(processTemplate('{{  name  }}', { name: 'extra' })).toBe('extra');
    });
  });

  describe('missing keys', () => {
    it('leaves placeholder intact when key is not in context', () => {
      expect(processTemplate('Hello {{unknown}}', {})).toBe('Hello {{unknown}}');
    });

    it('replaces known keys and leaves unknown keys intact', () => {
      const template = '{{known}} and {{unknown}}';
      expect(processTemplate(template, { known: 'yes' })).toBe('yes and {{unknown}}');
    });
  });

  describe('empty and edge cases', () => {
    it('returns template unchanged when no placeholders present', () => {
      expect(processTemplate('no placeholders here', { name: 'unused' })).toBe(
        'no placeholders here'
      );
    });

    it('returns empty string for empty template', () => {
      expect(processTemplate('', { name: 'unused' })).toBe('');
    });

    it('substitutes with empty string when context value is empty', () => {
      expect(processTemplate('Hello {{name}}!', { name: '' })).toBe('Hello !');
    });
  });

  describe('escaped newlines', () => {
    it('converts literal \\n sequences to actual newlines', () => {
      expect(processTemplate('line1\\nline2', {})).toBe('line1\nline2');
    });

    it('converts escaped newlines after placeholder substitution', () => {
      const template = '{{greeting}}\\nHow are you?';
      expect(processTemplate(template, { greeting: 'Hello' })).toBe('Hello\nHow are you?');
    });

    it('converts multiple escaped newlines', () => {
      expect(processTemplate('a\\nb\\nc', {})).toBe('a\nb\nc');
    });
  });
});
