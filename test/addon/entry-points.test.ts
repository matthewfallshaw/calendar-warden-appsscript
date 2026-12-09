import { describe, it, expect } from 'vitest';
import * as entryPoints from '../../src/entry-points';
import manifest from '../../appsscript.json';

describe('add-on entry points', () => {
  it('export the contextual trigger the manifest names', () => {
    for (const trigger of manifest.addOns.gmail.contextualTriggers) {
      expect(typeof (entryPoints as Record<string, unknown>)[trigger.onTriggerFunction]).toBe(
        'function'
      );
    }
  });
});
