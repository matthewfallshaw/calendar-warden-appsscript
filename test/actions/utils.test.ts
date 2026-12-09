import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { Action, ActionResult, Job } from '../../src/actions/Action';
import { applyAction, createSimpleAction } from '../../src/actions/utils';
import type { EventWithCalendarId } from '../../src/types';
import { createMockCapabilities } from '../helpers/mock-capabilities';

vi.mock('../../src/config/properties', () => ({
  getProperty: vi.fn((key) => {
    if (key === 'selfLink') return 'https://script.google.com/test';
    return undefined;
  }),
}));

describe('action utils', () => {
  let mockEvent: EventWithCalendarId;
  const caps = createMockCapabilities();

  beforeEach(() => {
    mockEvent = {
      id: 'test-event',
      calendarId: 'test-calendar@example.com',
      summary: 'Test Event',
      description: 'Test description',
      transparency: 'opaque',
    };

    vi.clearAllMocks();
    caps.calendar.patch = vi.fn((event: EventWithCalendarId) => event);
  });

  describe('applyAction', () => {
    it('should call the action and return its result', () => {
      const action: Action = vi.fn((event) => ({
        updatedEvent: { ...event, transparency: 'transparent' },
        dirty: true,
        jobs: [],
      }));

      const result = applyAction(action, mockEvent, caps);

      expect(action).toHaveBeenCalledWith(mockEvent);
      expect(result.updatedEvent.transparency).toBe('transparent');
      expect(result.dirty).toBe(true);
    });

    it('should patch event when dirty is true', () => {
      const action: Action = () => ({
        updatedEvent: { ...mockEvent, transparency: 'transparent' },
        dirty: true,
        jobs: [],
      });

      applyAction(action, mockEvent, caps);

      expect(caps.calendar.patch).toHaveBeenCalled();
    });

    it('should not patch event when dirty is false', () => {
      const action: Action = () => ({
        updatedEvent: mockEvent,
        dirty: false,
        jobs: [],
      });

      applyAction(action, mockEvent, caps);

      expect(caps.calendar.patch).not.toHaveBeenCalled();
    });

    it('should execute jobs with capabilities', () => {
      const jobRun = vi.fn();
      const testJob: Job = { label: 'test-job', run: jobRun };
      const action: Action = () => ({
        updatedEvent: mockEvent,
        dirty: false,
        jobs: [testJob],
      });

      applyAction(action, mockEvent, caps);

      expect(jobRun).toHaveBeenCalledWith(caps);
    });

    it('should catch and log job errors without throwing', () => {
      const action: Action = () => ({
        updatedEvent: mockEvent,
        dirty: false,
        jobs: [
          {
            label: 'failing-job',
            run: () => {
              throw new Error('job failed');
            },
          },
        ],
      });

      expect(() => applyAction(action, mockEvent, caps)).not.toThrow();
      expect(console.error).toHaveBeenCalledWith('Job failing-job failed:', expect.any(Error));
    });

    it('should execute multiple jobs in order', () => {
      const order: string[] = [];
      const action: Action = () => ({
        updatedEvent: mockEvent,
        dirty: false,
        jobs: [
          { label: 'first', run: () => order.push('first') },
          { label: 'second', run: () => order.push('second') },
        ],
      });

      applyAction(action, mockEvent, caps);

      expect(order).toEqual(['first', 'second']);
    });
  });

  describe('createSimpleAction', () => {
    it('should create a function for makeFree', () => {
      const action = createSimpleAction('makeFree');
      expect(typeof action).toBe('function');
    });

    it('should create a function for makeBusy', () => {
      const action = createSimpleAction('makeBusy');
      expect(typeof action).toBe('function');
    });

    it('should create a function for removeAlerts', () => {
      const action = createSimpleAction('removeAlerts');
      expect(typeof action).toBe('function');
    });

    it('should throw for unsupported action types', () => {
      expect(() => createSimpleAction('notify')).toThrow(/Unsupported simple action/);
      expect(() => createSimpleAction('sync')).toThrow(/Unsupported simple action/);
      expect(() => createSimpleAction('invalid')).toThrow(/Unsupported simple action/);
    });
  });
});
