import { describe, it, expect } from 'vitest';
import { addEventLog } from '../../src/actions/event-log';
import { createMockEvent } from '../helpers/factories';

const BLOCK_START = '[[ Calendar Warden actions:';

function count(text: string, fragment: string): number {
  return text.split(fragment).length - 1;
}

describe('addEventLog', () => {
  it('keeps one description log block, adding each entry to it', () => {
    const once = addEventLog(createMockEvent({ description: 'Notes' }), 'alerts removed');
    const twice = addEventLog(once, 'made free');
    const description = twice.description ?? '';

    expect(description.startsWith('Notes\n\n' + BLOCK_START)).toBe(true);
    expect(count(description, BLOCK_START)).toBe(1);
    expect(count(description, '<link to GAS script:')).toBe(1);
    expect(description.indexOf('alerts removed')).toBeLessThan(description.indexOf('made free'));
    expect(description.trimEnd().endsWith(']]')).toBe(true);
  });

  it('records every entry in the extended property', () => {
    const twice = addEventLog(addEventLog(createMockEvent(), 'a'), 'b');
    const log = JSON.parse(twice.extendedProperties!.private!['calendarWarden.log']);

    expect(log).toHaveLength(2);
  });
});

describe('addEventLog extendedProperties', () => {
  it('keeps other properties and leaves the caller’s event untouched', () => {
    const event = createMockEvent({
      extendedProperties: Object.freeze({ shared: Object.freeze({ x: '1' }) }),
    });

    const logged = addEventLog(Object.freeze(event), 'made free');

    expect(logged.extendedProperties?.shared).toEqual({ x: '1' });
    expect(JSON.parse(logged.extendedProperties!.private!['calendarWarden.log'])).toHaveLength(1);
    expect(event.extendedProperties).toEqual({ shared: { x: '1' } });
  });

  it('starts a fresh log when the stored one is not a JSON array', () => {
    const event = createMockEvent({
      extendedProperties: { private: { 'calendarWarden.log': '["truncated' } },
    });

    const log = JSON.parse(
      addEventLog(event, 'a').extendedProperties!.private!['calendarWarden.log']
    );

    expect(log).toHaveLength(1);
  });
});
