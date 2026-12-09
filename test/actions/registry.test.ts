import { describe, it, expect, beforeEach, vi } from 'vitest';
import {
  ACTION_REGISTRY,
  ActionSchema,
  ACTION_KIND,
  type ActionKind,
} from '../../src/actions/registry';
import type { EventWithCalendarId } from '../../src/types';

vi.mock('../../src/config/properties', () => ({
  getProperty: vi.fn((key) => {
    if (key === 'selfLink') return 'https://script.google.com/test';
    return undefined;
  }),
}));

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
      expect(ACTION_REGISTRY).toHaveProperty('notify');
      expect(ACTION_REGISTRY).toHaveProperty('sync');
    });

    it('should export ACTION_KIND constants', () => {
      expect(ACTION_KIND.makeFree).toBe('makeFree');
      expect(ACTION_KIND.makeBusy).toBe('makeBusy');
      expect(ACTION_KIND.removeAlerts).toBe('removeAlerts');
      expect(ACTION_KIND.notify).toBe('notify');
      expect(ACTION_KIND.sync).toBe('sync');
    });

    it('should have consistent ActionKind union', () => {
      const actionTypes: ActionKind[] = ['makeFree', 'makeBusy', 'removeAlerts', 'notify', 'sync'];
      const registryKeys = Object.keys(ACTION_REGISTRY);

      expect(registryKeys.sort()).toEqual(actionTypes.sort());
    });
  });

  describe('schema parsing', () => {
    it('should parse simple action schemas into functions', () => {
      const makeFree = ACTION_REGISTRY.makeFree.parse('makeFree');
      const makeBusy = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      const removeAlerts = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');

      expect(typeof makeFree).toBe('function');
      expect(typeof makeBusy).toBe('function');
      expect(typeof removeAlerts).toBe('function');
    });

    it('should parse object action schemas into functions', () => {
      const notify = ACTION_REGISTRY.notify.parse({
        kind: 'notify',
        template: 'Test: {{event.summary}}',
      });
      const sync = ACTION_REGISTRY.sync.parse({
        kind: 'sync',
        targetCalendarId: 'target@example.com',
      });

      expect(typeof notify).toBe('function');
      expect(typeof sync).toBe('function');
    });

    it('should fail parsing invalid action types', () => {
      expect(() => ACTION_REGISTRY.makeFree.parse('invalid')).toThrow();
      expect(() => ACTION_REGISTRY.makeBusy.parse('makeFree')).toThrow();
    });
  });

  describe('ActionSchema union', () => {
    it('should parse all simple action types', () => {
      const makeFree = ActionSchema.parse('makeFree');
      const makeBusy = ActionSchema.parse('makeBusy');
      const removeAlerts = ActionSchema.parse('removeAlerts');

      expect(typeof makeFree).toBe('function');
      expect(typeof makeBusy).toBe('function');
      expect(typeof removeAlerts).toBe('function');
    });

    it('should reject invalid action types', () => {
      expect(() => ActionSchema.parse('invalidAction')).toThrow();
      expect(() => ActionSchema.parse('')).toThrow();
      expect(() => ActionSchema.parse(123)).toThrow();
    });
  });

  describe('action behavior', () => {
    it('makeFree: should make opaque event transparent', () => {
      const action = ACTION_REGISTRY.makeFree.parse('makeFree');
      mockEvent.transparency = 'opaque';
      mockEvent.description = 'Test description\n[busy]';

      const result = action(mockEvent);

      expect(result.dirty).toBe(true);
      expect(result.updatedEvent.transparency).toBe('transparent');
      expect(result.updatedEvent.description).not.toContain('[busy]');
      expect(result.jobs).toEqual([]);
    });

    it('makeFree: should be a no-op when already free', () => {
      const action = ACTION_REGISTRY.makeFree.parse('makeFree');
      mockEvent.transparency = 'transparent';

      const result = action(mockEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent).toBe(mockEvent);
    });

    it('makeBusy: should make transparent event opaque', () => {
      const action = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      mockEvent.transparency = 'transparent';
      mockEvent.description = 'Test description';

      const result = action(mockEvent);

      expect(result.dirty).toBe(true);
      expect(result.updatedEvent.transparency).toBe('opaque');
      expect(result.updatedEvent.description).toContain('[busy]');
      expect(result.jobs).toEqual([]);
    });

    it('makeBusy: should be a no-op when already busy with tag', () => {
      const action = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      mockEvent.transparency = 'opaque';
      mockEvent.description = 'Test\n[busy]';

      const result = action(mockEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent).toBe(mockEvent);
    });

    it('makeBusy: treats omitted transparency as already busy', () => {
      const action = ACTION_REGISTRY.makeBusy.parse('makeBusy');
      mockEvent.transparency = undefined;
      mockEvent.description = 'Test\n[busy]';

      expect(action(mockEvent).dirty).toBe(false);
    });

    it('removeAlerts: clears override reminders (a patch merges objects but replaces arrays)', () => {
      const action = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');
      mockEvent.reminders = { useDefault: false, overrides: [{ method: 'popup', minutes: 10 }] };

      const result = action(mockEvent);

      expect(result.dirty).toBe(true);
      expect(result.updatedEvent.reminders).toEqual({ useDefault: false, overrides: [] });
    });

    it('removeAlerts: is a no-op once overrides are empty', () => {
      const action = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');
      mockEvent.reminders = { useDefault: false, overrides: [] };

      expect(action(mockEvent).dirty).toBe(false);
    });

    it('removeAlerts: should disable reminders', () => {
      const action = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');
      mockEvent.reminders = { useDefault: true };

      const result = action(mockEvent);

      expect(result.dirty).toBe(true);
      expect(result.updatedEvent.reminders).toEqual({ useDefault: false, overrides: [] });
      expect(result.jobs).toEqual([]);
    });

    it('removeAlerts: should be a no-op when reminders already disabled', () => {
      const action = ACTION_REGISTRY.removeAlerts.parse('removeAlerts');
      mockEvent.reminders = { useDefault: false };

      const result = action(mockEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent).toBe(mockEvent);
    });

    it('notify: should not modify event but produce a job', () => {
      const action = ACTION_REGISTRY.notify.parse({
        kind: 'notify',
        template: 'Alert: {{event.summary}}',
      });

      const result = action(mockEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent).toBe(mockEvent);
      expect(result.jobs).toHaveLength(1);
      expect(result.jobs[0].label).toBe('notify');
    });

    it('sync: should not modify source event but produce a job', () => {
      const action = ACTION_REGISTRY.sync.parse({
        kind: 'sync',
        targetCalendarId: 'target@example.com',
      });

      const result = action(mockEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent).toBe(mockEvent);
      expect(result.jobs).toHaveLength(1);
      expect(result.jobs[0].label).toBe('sync');
    });
  });

  describe('event logging', () => {
    it('dirty actions should include log entries', () => {
      const action = ACTION_REGISTRY.makeFree.parse('makeFree');
      mockEvent.transparency = 'opaque';

      const result = action(mockEvent);

      expect(result.dirty).toBe(true);
      expect(result.updatedEvent.extendedProperties?.private?.['calendarWarden.log']).toBeDefined();
      expect(result.updatedEvent.description).toContain('[[ Calendar Warden actions:');
      expect(result.updatedEvent.description).toContain('made free');
    });

    it('non-dirty actions should not include log entries', () => {
      const action = ACTION_REGISTRY.makeFree.parse('makeFree');
      mockEvent.transparency = 'transparent';

      const result = action(mockEvent);

      expect(result.dirty).toBe(false);
      expect(result.updatedEvent.extendedProperties).toBeUndefined();
    });
  });
});
