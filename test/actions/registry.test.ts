import { describe, it, expect, beforeEach } from 'vitest';
import { ACTION_REGISTRY, ActionSchema, ACTION_KIND, type ActionKind } from '../../src/actions/registry';
import type { EventWithCalendarId } from '../../src/types';

describe('ACTION_REGISTRY', () => {
  let mockEvent: EventWithCalendarId;

  beforeEach(() => {
    mockEvent = {
      id: 'test-event',
      calendarId: 'test-calendar@example.com',
      summary: 'Test Event',
      description: 'Test description',
      transparency: 'opaque',
    };
  });

  describe('registry structure', () => {
    it('should contain all expected action types', () => {
      expect(ACTION_REGISTRY).toHaveProperty('makeFree');
      expect(ACTION_REGISTRY).toHaveProperty('makeBusy');
      expect(ACTION_REGISTRY).toHaveProperty('removeAlerts');
    });

    it('should export ACTION_KIND constants', () => {
      expect(ACTION_KIND.makeFree).toBe('makeFree');
      expect(ACTION_KIND.makeBusy).toBe('makeBusy');
      expect(ACTION_KIND.removeAlerts).toBe('removeAlerts');
    });

    it('should have consistent ActionKind union', () => {
      const actionTypes: ActionKind[] = ['makeFree', 'makeBusy', 'removeAlerts', 'notify', 'sync'];
      const registryKeys = Object.keys(ACTION_REGISTRY);
      
      expect(registryKeys.sort()).toEqual(actionTypes.sort());
    });
  });

  describe('schema parsing', () => {
    it('should parse makeFree schema correctly', () => {
      const result = ACTION_REGISTRY.makeFree.parse('makeFree');
      
      expect(result).toHaveProperty('kind', 'makeFree');
      expect(result).toHaveProperty('transform');
      expect(result).toHaveProperty('eventLogTemplate');
      expect(result).toHaveProperty('templateGenerators');
      expect(typeof result.transform).toBe('function');
      expect(typeof result.eventLogTemplate).toBe('function');
      expect(typeof result.templateGenerators).toBe('function');
    });

    it('should parse makeBusy schema correctly', () => {
      const result = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      
      expect(result).toHaveProperty('kind', 'makeBusy');
      expect(result).toHaveProperty('transform');
      expect(result).toHaveProperty('eventLogTemplate');
      expect(result).toHaveProperty('templateGenerators');
    });

    it('should parse removeAlerts schema correctly', () => {
      const result = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');
      
      expect(result).toHaveProperty('kind', 'removeAlerts');
      expect(result).toHaveProperty('transform');
      expect(result).toHaveProperty('eventLogTemplate');
      expect(result.templateGenerators).toBeUndefined();
    });

    it('should fail parsing invalid action types', () => {
      expect(() => ACTION_REGISTRY.makeFree.parse('invalid')).toThrow();
      expect(() => ACTION_REGISTRY.makeBusy.parse('makeFree')).toThrow();
    });
  });

  describe('ActionSchema union', () => {
    it('should parse all valid action types', () => {
      const makeFreeResult = ActionSchema.parse('makeFree');
      const makeBusyResult = ActionSchema.parse('makeBusy'); 
      const removeAlertsResult = ActionSchema.parse('removeAlerts');

      expect(makeFreeResult.kind).toBe('makeFree');
      expect(makeBusyResult.kind).toBe('makeBusy');
      expect(removeAlertsResult.kind).toBe('removeAlerts');
    });

    it('should reject invalid action types', () => {
      expect(() => ActionSchema.parse('invalidAction')).toThrow();
      expect(() => ActionSchema.parse('')).toThrow();
      expect(() => ActionSchema.parse(123)).toThrow();
    });
  });

  describe('action transform functions', () => {
    it('should transform events with makeFree action', () => {
      const action = ACTION_REGISTRY.makeFree.parse('makeFree');
      mockEvent.transparency = 'opaque';
      mockEvent.description = 'Test description\n[busy]';

      const result = action.transform(mockEvent);

      expect(result.transparency).toBe('transparent');
      expect(result.description).toBe('Test description');
    });

    it('should transform events with makeBusy action', () => {
      const action = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      mockEvent.transparency = 'transparent';
      mockEvent.description = 'Test description';

      const result = action.transform(mockEvent);

      expect(result.transparency).toBe('opaque');
      expect(result.description).toBe('Test description\n[busy]');
    });

    it('should transform events with removeAlerts action', () => {
      const action = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');
      mockEvent.reminders = { useDefault: true };

      const result = action.transform(mockEvent);

      expect(result.reminders?.useDefault).toBe(false);
    });
  });

  describe('event log templates', () => {
    it('should generate correct log messages', () => {
      const makeFreeAction = ACTION_REGISTRY.makeFree.parse('makeFree');
      const makeBusyAction = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      const removeAlertsAction = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');

      expect(makeFreeAction.eventLogTemplate(mockEvent)).toBe('made free');
      expect(makeBusyAction.eventLogTemplate(mockEvent)).toBe('made busy');
      expect(removeAlertsAction.eventLogTemplate(mockEvent)).toBe('alerts removed');
    });
  });

  describe('template generators', () => {
    it('should generate template context for makeFree', () => {
      const action = ACTION_REGISTRY.makeFree.parse('makeFree');
      const templates = action.templateGenerators!(mockEvent);

      expect(templates).toHaveProperty('action.makeFree.link');
      expect(templates).toHaveProperty('action.makeFree.url');
      expect(templates['action.makeFree.url']).toContain('action=makeFree');
      expect(templates['action.makeFree.link']).toContain('make <em>Free</em>');
    });

    it('should generate template context for makeBusy', () => {
      const action = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      const templates = action.templateGenerators!(mockEvent);

      expect(templates).toHaveProperty('action.makeBusy.link');
      expect(templates).toHaveProperty('action.makeBusy.url');
      expect(templates['action.makeBusy.url']).toContain('action=makeBusy');
      expect(templates['action.makeBusy.link']).toContain('make <em>Busy</em>');
    });
  });
});