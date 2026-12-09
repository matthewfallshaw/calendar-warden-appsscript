import { describe, it, expect } from 'vitest';
import { addEventLog } from '../../src/actions/event-log';
import { createMockEvent } from '../helpers/factories';

const BLOCK_START = '[[ Calendar Warden actions:';
const PROJECT_URL = 'https://script.google.com/d/SCRIPT_ID/edit';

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
    expect(count(description, PROJECT_URL)).toBe(1);
    expect(description.indexOf('alerts removed')).toBeLessThan(description.indexOf('made free'));
    expect(description.trimEnd().endsWith(']]')).toBe(true);
  });

  it('writes no angle brackets, which Calendar may take for HTML', () => {
    const description = addEventLog(
      createMockEvent({ description: 'Notes' }),
      'made free'
    ).description;

    expect(description).not.toMatch(/[<>]/);
  });

  it('replaces a block the Calendar UI re-serialised as HTML', () => {
    const once = addEventLog(createMockEvent({ description: 'Notes' }), 'alerts removed');
    const asHtml = { ...once, description: once.description!.replace(/\n/g, '<br>') };

    const description = addEventLog(asHtml, 'made free').description ?? '';

    expect(count(description, BLOCK_START)).toBe(1);
    expect(description).toContain('alerts removed');
    expect(description).toContain('made free');
  });

  it('replaces a block in the earlier format, with its <link …> line', () => {
    const old =
      'Notes\n\n[[ Calendar Warden actions:\n  - 2026-01-01T00:00:00.000Z: made busy\n\n' +
      '  <link to GAS script: https://script.google.com/macros/s/APP/exec>\n]]';

    const description = addEventLog(createMockEvent({ description: old }), 'made free').description;

    expect(count(description ?? '', BLOCK_START)).toBe(1);
    expect(description).not.toContain('<link');
    expect(description?.startsWith('Notes\n\n')).toBe(true);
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

describe('addEventLog size', () => {
  // https://developers.google.com/workspace/calendar/api/guides/extended-properties: values over
  // 1024 characters are silently truncated, which would leave unparseable JSON.
  it('keeps the logged property well under Google’s 1024-character value limit', () => {
    const longMessage = `synced from ${'A very long calendar name '.repeat(4)}`;
    let event = createMockEvent();
    for (let i = 0; i < 40; i++) event = addEventLog(event, longMessage);

    const stored = event.extendedProperties!.private!['calendarWarden.log'];
    const log = JSON.parse(stored);

    expect(stored.length).toBeLessThan(1024);
    expect(log.at(-1)).toContain(longMessage);
  });

  it('drops the oldest entries first', () => {
    let event = createMockEvent();
    for (let i = 0; i < 40; i++) event = addEventLog(event, `entry ${i}`);

    const log: string[] = JSON.parse(event.extendedProperties!.private!['calendarWarden.log']);

    expect(log.at(-1)).toMatch(/entry 39$/);
    expect(log.some((entry) => entry.endsWith('entry 0'))).toBe(false);
    expect(event.description).not.toMatch(/entry 0$/m);
  });
});
